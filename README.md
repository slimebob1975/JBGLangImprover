# JBG Language Improvement System

A web service for **klarspråksgranskning av Word-dokument (`.docx`)** with OpenAI models. It reads the document's text and structure, asks a language model for policy-driven improvements, checks every proposal against the text, and returns a new Word file with the proposals as tracked changes (or simple colour markup). Optionally, it also reviews the document as a whole, computes readability (LIX) and adds a section describing the review.

The service is built for Swedish plain-language review of formal public-sector texts, especially reports. The original file is never changed; the user always gets a new file back.

---

## How a run works

1. **Extraction.** The document is read into a structure of elements: body paragraphs, headings (with level), table cells, text boxes, headers, footers and footnotes, each with a stable `element_id` and its place in the reading order. The text is read the way Word shows it with markup: other authors' pending insertions are included, pending deletions are not.
   Not reviewed: paragraphs whose text is entirely hidden (e.g. template notes), and automatically generated content (tables of contents, lists of figures, indexes, bibliographies), which is replaced by a placeholder. A previously added "Om klarspråkningen" section is also skipped.
2. **Local review.** The text is sent to the model in parts (at most about 8,000 tokens per call), up to four calls at a time. The model returns proposals (`old` → `new` with a motivation) for single elements.
3. **Global review** *(optional)*. At the same time, the model reads the whole document once and reports document-level findings, such as unnecessary repetitions or conclusions that need support. These become Word comments; the text is never changed by them.
4. **Checks.** Every proposal and finding is checked against the actual text before it is used (see [Checks](#checks)).
5. **Readability** *(optional)*. LIX before and after is computed without any model call.
6. **Rendering.** Accepted proposals are written into the actual parts of the Word file (body, tables, text boxes, headers, footers, footnotes) as tracked changes or simple markup. Comments, the "Om klarspråkningen" section and the LIX comment are added last.

A failure in an optional step (global review, LIX, the section) never stops the run; the locally improved document is still delivered.

---

## Using the service

The form includes the following options:

| Panel | Options | Default |
|---|---|---|
| **Ladda upp din text** | the `.docx` file | – |
| **Inställningar för språkmodellen** | API key, model, the editable part of the local prompt ("Anpassa den lokala promptinstruktionen") | – |
| **Bearbetningsnivå** | Local review intensity, integer 1–100 | 70 (Noggrann) |
| **Dokumentinställningar** | "Granska dokumentets struktur och upplägg" (global review), "Beräkna LIX-värde före och efter språkgranskning" | both off |
| **Hur ska resultatet se ut?** | "Enkel färgmarkering" (deleted text struck through in red, new text in green, no comments) or "Spåra ändringar och infogade kommentarer" (tracked changes with a comment motivating each proposal) | tracked changes |
| **Övrigt** | "Lägg till ”Om klarspråkningen” sist" | off |

The editable prompt only affects the local review; the global review has its own fixed policy. When the service runs behind Azure App Service authentication, the page shows "Inloggad som: …" (otherwise "okänd användare"); the name is for display only and is never used for authorization.

### API key and model check before a job

On **Ladda upp**, the server validates the selected settings, editable
prompt markers and a safe DOCX filename and package directory (required
nonempty Word parts, without extracting document content). Temperature
must be finite and in the GUI's 0–1 range; markup mode must be supported.
It then makes one metadata-only request for the chosen OpenAI model using
the submitted key, with no inference, no document or prompt text sent
to OpenAI, no SDK retries and a 10-second total request deadline. The
preflight runs only at web upload, not in offline replay or the rendering
and review engines.

A rejected preflight creates no service upload, result, job or run log
and does not run cleanup. Multipart parsing may already have used
framework-managed temporary storage. The UI shows an application-owned
Swedish error and restores the previous enabled/disabled controls, so
the user can correct the settings and retry. A successful or uncertain
job keeps the existing form lock; reload the page (Ctrl-Shift-R) to
start a new run.

A successful metadata check is not proof of permission to run inference,
remaining quota, model suitability or later request success. A restricted
key with no permission to read model metadata can be rejected even
when inference would be allowed. The application does not send arbitrary
upstream exception text or submitted inputs in preflight errors; response
details use stable application-owned codes and messages.

### Model failures during a review (patch 10B)

The same application-owned catalogue is used during local and optional
global model calls. Authentication, model access, quota exhaustion,
temporary rate limits, connection/timeout, service errors, other rejected
requests and invalid model responses are distinguished without returning
the upstream error body, raw exception text or custom prompt in the
application's error logs or status. A failed job returns HTTP 500 from
`/status/{job_id}`, with `done: true`, a fixed Swedish `status` and
`error` message, and a stable `error_code`. A known failed job cannot
serve a result via the download endpoint. A file that cannot be saved or
published is a failed job, not a successful review.

The diagnostic run summary records `error_code`, structured `failure`
and `local_failures` (phase, stage, part and code/message), as well as
`global_findings.failures` for the optional global review. The previous
`error` and global `errors` keys remain safe message strings. Token usage
counts logical model calls including failed calls; a received but
invalid response may still incur usage. A valid JSON empty proposal list
is not an error, whereas a missing, refused, truncated or invalid response
is a failure. The success of individual proposals and the document-integrity
guards are unchanged.

### Review completion and scheduling (patch 10C)

Each review has its own shared stop signal. Authentication, model-access
or exhausted-quota errors stop further attempts in both local and
optional global review. Local chunks use a rolling window up to the
configured parallel limit; the optional global phase may run alongside
it. Requests admitted before a stop are allowed to finish and valid
responses are preserved. No new request or retry is admitted after the
stop. The SDK's automatic retries are disabled. The application allows
up to four retries after the first attempt for transient connection,
timeout, rate-limit, conflict and server errors. Backoff is interruptible;
valid positive server Retry-After delays up to 120 seconds are honored
and longer delays suppress retries. Permanent errors are never retried.

The summary has a `review_outcome` (complete, partial or failed),
`local_review` and global `coverage` with planned, completed, failed,
skipped, pending and attempts counts. Only parts containing reviewable
text count toward local coverage. Valid empty proposal lists count as
completed, not as errors. Token usage describes logical calls; attempts
include retries. `stopped_by` records the first permanent failure, if any.
Coverage measures review responses, not whether every individual
proposal or comment passed the existing document-integrity checks.
The legacy `succeeded` flag remains true when a result is delivered,
including an explicitly partial review.

An entirely failed nonempty local review yields no downloadable file,
even if the global phase succeeded. After at least one valid local
response, independent results are preserved when other required parts
or the optional global phase fail. The status endpoint and download
header `X-JBG-Review-Outcome` distinguish complete and partial results.
Partial files are published under a distinct result suffix so a service
restart cannot turn them into complete results. The GUI marks the
download as partial; Word includes a mandatory partial-review notice
even when the optional About section was unchecked. Failure to insert
that notice or to publish the file fails the job. A successful response
with no proposals still yields a complete result when all required
parts completed. Detailed reason and coverage presentation in the GUI
is implemented in 10D.

### Visible review outcomes (patch 10D)

Once a job is terminal, status responses and the opt-in run summary
include a shared `review_details` object (or null when unavailable).
It contains the overall outcome, independent local/global phase states
(complete, partial, failed, skipped, no_text, not_requested or unknown),
validated coverage counts, deduplicated safe error codes/messages and
the first permanent stop. A successful response with no proposals is
different from a document with no reviewable text. These counts refer to
model review parts, not the percentage of words, the quality of the
document or the number of proposals that were applied. A result-write
failure remains a failed job even if both model reviews completed.

The GUI shows only its normal green completion message after a fully
successful download. For partial or failed reviews and failed downloads,
a modal dialog shows the available coverage and safe reasons; dismiss
with Stäng or Escape. Failed uploads or unknown polling status continue
to use the existing inline messages. The partial warning and filename
remain unchanged. The same
coverage/reasons appear in the optional Word report and in the mandatory
minimal partial-result notice when the report option is off. The Word
report also distinguishes accepted global findings from rendered
comments. Existing tracked insertion, anchor and quality guards stay
unchanged.

A small `<job_id>.review.json` companion stored in the results directory
contains only validated counts, fixed phase states, error codes and
catalogue-owned messages. It is not the opt-in full run summary and
contains no filename, document text, prompt, key or upstream error.
It is written before the result is published, kept with the result for
24 hours from publication, and removed on publication failure. A normal
download never deletes the result or companion. If it is missing, invalid, or cannot be written,
the result filename still governs complete/partial outcome; the GUI
states that detailed information is unavailable. A failed job is not
persisted as a downloadable result; loss of that job's in-memory status
still leaves the existing unknown-job polling behavior. No metadata can
authorize publication or downgrade a partial result to complete.
The optional dependency-free GUI regression check is
`node tests/test_review_outcome_gui.cjs` (when Node.js is installed).

Diagnostic retention remains opt-in for
the uploaded document and content-bearing JSON files; the failure contract
never includes raw upstream payloads even in debug mode. Third-party SDK
debug logging, if explicitly enabled outside the application, is not
covered by this application-owned logging contract.

---

## Local review

### Bearbetningsnivå (local review intensity)

| Level | Profile | Intended scope |
|---|---|---|
| 1–20 | Mycket varsam | Clear errors and serious obstacles to understanding |
| 21–40 | Varsam | Also substantial improvements in comprehensibility |
| 41–60 | Balanserad | Also simpler words and clearer sentences |
| 61–80 | Noggrann | Also smaller improvements in precision, flow and concision |
| 81–100 | Mycket noggrann | Also useful small punctuation and word-choice improvements |

The GUI defaults to 70. The profile and the exact value (for example,
`Önskad ingreppsnivå: 73/100`) are appended to the local prompt. Higher values
ask the model to consider smaller useful improvements, not to meet a quota.
The model is stochastic: nearby values need not give visibly different results,
and separate runs need not be monotonic or nested. The global prompt, model
settings and safety checks do not change with this value. Clear errors and
mandatory terminology rules remain in scope at all levels, subject to safety.

`GET /config` exposes the ranges and descriptions. `POST /upload/` accepts an
optional integer form field `edit_level` from 1 through 100; an omitted field
preserves the legacy prompt, rather than selecting the GUI default. Invalid
values are rejected. The summary records `edit_level`, `edit_profile` and
`edit_level_applied`; the last indicates successful local use of the instruction,
not proof of a particular degree of editing.

### Prompt strategy

The prompt is designed for Swedish **klarspråk**: language that is clear, simple, correct and appropriate for the intended audience. It gives priority to **klarspråksnytta** over strict edit locality: larger rewrites are allowed when they clearly improve comprehension, but unnecessary rewrites of clear and correct text should be avoided.

The prompt tells the model to:

- adapt the text to the intended reader and structure information logically
- simplify sentence structure and word choice, prefer active voice and verbs over nominalizations
- follow Swedish writing rules and public-sector conventions
- explain specialist terms and write out abbreviations when useful
- use clear, meaningful headings without a final full stop
- keep the tone professional, clear and accessible

Changes should only be suggested when they clearly improve comprehensibility, clarity or correctness. Larger rewrites must preserve the information, add no new information or interpretations, and not add unnecessary paragraph breaks.

Terminology rules currently include: prefer `a-kassor`/`a-kassorna` over `arbetslöshetskassor`/`arbetslöshetskassorna`, and never rewrite `arbetslöshetsförsäkringen`.

### The prompt policy file

`policy/prompt_policy.md` is split by comment markers into locked and editable parts:

```markdown
<!-- START_LOCKED -->
Stable role.
<!-- END_LOCKED -->

<!-- START_EDITABLE -->
Editorial klarspråk preferences (aim, style, tone and perspective).
<!-- END_EDITABLE -->

<!-- START_LOCKED -->
Common protections, IAF terminology, threshold and local scope,
format/anchor requirements, input/output and JSON contract.
<!-- END_LOCKED -->
```

The server composes the canonical locked sections around the editable text.
Only the editable section is shown in the prompt editor; protected names,
references, templates, mandatory terminology and other common rules cannot
be removed by editing this field. The selected edit-level profile and
model assessment instructions are added as before; common edit-level
guardrails also apply when no level is supplied. These are instructions
to the model, not guarantees: deterministic checks and rendering
safeguards remain authoritative. Global review is unaffected.

### Local prompt catalog (14B)

`policy/review_prompts.json` is the server-owned catalog (schema 1).
The default `iaf_standard` (**IAF-standard**, version 1.0) is the
editable section of the same canonical policy, unchanged from 14A.
`kommunikator_klarsprak` (**Kommunikatör standard**,
version 1.0) uses `policy/prompt_kommunikator_klarsprak.md`, the pilot
adapted from the communicator's language prompt to anchored local
suggestions. The format document already informs the common policy.
The shared instruction contract has independent policy version 1.0.
When maintaining the catalog, increment the applicable variant version
for changed editorial wording and the policy version for changed common
instructions or contract; do not reuse stable ids for different templates.

GET `/review_prompts` returns `schema_version`, `policy_version`,
`default_id`, `max_prompt_chars` and a list of `variants` (id, label,
description, version, editable_prompt). It never returns locked text or
source filenames. GET `/get_editable_prompt/` retains the old response
shape, returning the same default editable text. Both are non-cacheable.
The 14C GUI uses the catalog endpoint; the legacy endpoint remains available for old clients.

POST `/upload/` accepts these multipart form fields in addition to the
existing settings:

| prompt_id | editable_prompt | Effective local editorial instruction |
| --- | --- | --- |
| omitted | omitted, empty or whitespace-only | IAF-standard |
| omitted | non-empty | IAF-standard-based override (legacy client) |
| valid built-in id | omitted, empty or whitespace-only | Selected server default |
| valid built-in id | non-empty | Override based on selected variant |
| explicit unknown or empty id | any | Safe rejection before model preflight |

The omitted/blank override behavior deliberately changes from 14A:
empty text now resolves to the built-in rather than dropping editorial
instructions. All overrides must be at most 12,000 Unicode code points
before trimming and line-ending normalization, with no disallowed
control characters or policy section markers. Internal whitespace changes
count as customization; leading/trailing whitespace and CRLF/LF variants
do not. The system prompt including common, level and assessment
instructions may use at most 24,000 characters, reserving approximately
8,000 document characters within the existing 8,000-token chunk heuristic
(4 characters/token). This is not a tokenizer guarantee and does not
change the existing treatment of a single very large document element.
No truncation; invalid selection, overrides or malformed catalogs fail
closed with safe errors before preflight or job creation.

The resolved text and server metadata are captured once before preflight.
Run summary and optional "Om klarspråkningen" record the known label/id,
variant version, common policy version, app version and customized
status relative to the selected built-in. Ordinary logs include only
known id/version and status for the prompt, not custom text or name.
The 14C GUI also sends both `expected_prompt_version` and
`expected_prompt_policy_version`, as returned by the catalog. If either
is supplied, both must match the resolved server versions; otherwise
the upload is rejected before preflight with `upload_prompt_stale`
and a reload instruction. Older clients may omit both. This prevents
silently switching editorial/common versions on an already-open page.

### Choosing and editing local instructions (14C–D)

The compact dropdown starts each fresh page at IAF-standard. Select
**IAF-standard** or **Kommunikatör standard** and use **Redigera
promptinstruktioner** to open the native modal editor. The main form
shows Standardtext, Anpassad instruktion for an unnamed customization,
or Anpassad: [name] for an applied named personal instruction.
If the applied text differs from that saved version, append (ändrad).
The editor identifies the built-in and its version. The 12,000-code-point limit and
validation come from the server catalog; invalid or blank drafts
cannot be applied.

- **Klar** applies the editor's draft to this page, not the server catalog.
- **Avbryt**, Escape or a genuine backdrop click abandons the current
  draft and retains the previously applied text and choice.
- **Återgå till standardtexten** resets the draft to the selected
  variant's standard, without applying it until Klar.
- Switching away from an applied customization requires confirmation;
  the main selector is unavailable while a draft is open.
- A missing or malformed catalog blocks Starta. The selected instruction
  is captured at submission and cannot be changed during/after a review.
  Confirmed pre-job errors restore the selection and text; repeated
  downloads never start another review.

#### Personal instructions (14D)

Expand **Personliga instruktioner** in the editor. Editing or applying
ordinary drafts does not save them automatically; each fresh page still
starts at IAF-standard.

- Use the library list, **Läs in**, **Ta bort**, **Importera** and
  **Exportera** in the expandable section. Loading an entry puts it in
  the draft; confirm before discarding unsaved changes.
- Below the text, the name of the loaded/saved instruction is shown
  (or Ej sparad). **Spara** opens a name popup for a new personal
  instruction. It is enabled only for valid modified text, compared
  with its saved text or its built-in standard if not linked.
- **Uppdatera** is enabled only for modified text linked to a saved
  instruction, including an entry previously loaded from the library.
  It updates that instruction, not a different highlighted entry,
  keeping its name; confirmation is required. **Ta bort** requires
  confirmation and removes the saved entry without changing the
  open draft.
- Only **Klar** applies the draft to the current review; cancelling the
  editor does not undo a deliberately confirmed library operation.
  Reset restores the draft's originating variant's current standard;
  it does not change any saved instruction.
- **Exportera** downloads a versioned Klarspråkshjälpen JSON file.
  **Importera** validates the entire file and asks for confirmation;
  it adds entries only, never overwrites or applies them. All entries
  are rejected if any entry is invalid, conflicts by name or id, or
  exceeds the limits. For a known base with a differing version, the
  saved text/version are retained and displayed; current catalog
  versions and locked policy always apply to reviews.

The personal library is stored in this browser profile and service
origin, not in an account or on the server. It is not encrypted;
other users of the same browser profile may read it. Do not save
document text, confidential case data, or keys. Export files are
plaintext. At most 20 instructions, 60 Unicode code points per name
and 12,000 per text are allowed (text limit from catalog); the JSON
file and serialized library are limited to 1 MiB UTF-8. Names are
unique ignoring case and Unicode normalization. Unavailable or corrupt
storage does not disable ordinary unsaved editing; no automatic recovery
overwrites the stored data. Export a backup before clearing site data.
If the library changes in another tab, close and reopen the editor
before changing it. The level slider and separate global review remain
unchanged.

Both local CLI entry points use the same canonical locked policy. A
supplied plain Markdown file provides editorial text; a well-formed
three-section policy file provides only its editable section. An optional
additional file is inserted before the final locked section. Malformed
section markers are rejected. `policy/prompt_policy_template.md` is an
editable-only example. These CLI file semantics remain unchanged
in 14B; the new web selection, metadata and limits apply to HTTP
requests. The pilot Markdown may also be used as a plain CLI instruction
file with the existing command-line arguments.

### Input and output

For each element the model receives only `type`, `element_id` and `text`, plus `footnote_id` for footnotes and `heading_level` for headings. Empty elements are not sent. The model returns a JSON array:

```json
[
  {
    "type": "paragraph",
    "element_id": "paragraph_8",
    "old": "gammal text",
    "new": "ny text",
    "motivation": "Motivering till förändringen."
  },
  {
    "type": "footnote",
    "element_id": "footnote_3",
    "footnote_id": "4",
    "old": "Gammal text i fotnoten.",
    "new": "Ny text i fotnoten.",
    "motivation": "Anledning till ändrad text."
  }
]
```

`old` must match text in the element; `new` is the proposed replacement.

---

## Global review

Enabled by "Granska dokumentets struktur och upplägg". The model reads a compact outline of the whole document (headings with level, element ids and text, in reading order) and returns findings in six categories. Each finding becomes one Word comment, by the separate author "JBG Klarspråkningstjänst (global granskning)", so the comments can be shown or hidden on their own in Word.

| Category | Comment starts with | Places | At most |
|---|---|---|---|
| `repetition` | Onödig upprepning. | 2 or more | 10 |
| `inconsistency` | Inkonsekvent påstående. | 2 or more, both quoted | 10 |
| `error` | Troligt fel. | 1 or more | 10 |
| `disposition` | Förslag om disposition. | 1 or more, on a section heading | 5 |
| `heading` | Förslag om rubrik. | 1 or more, on a heading | 5 |
| `conclusion` | Slutsats som behöver stöd. | 1 or more | 5 |

The policy is in `policy/global_prompt_policy.md` (locked output format, editable rules per category). Only the policy shapes what the model looks for; the rules below are enforced in code, whatever the model returns:

- Every element id must exist, and every quote must be found in the text (quotes with "…" are matched part by part). For inconsistencies, the conflicting statement must also be quoted and found.
- Comments on headings must sit on a real heading; disposition findings must sit on a section heading in the body text.
- **Template conventions:** nothing in the cover area (everything before the first section heading) gets a comment, and disposition is only suggested within a chapter, never as a reordering of top-level chapters.
- Placeholders for generated content (e.g. a table of contents) can never be part of a finding.

Rejected findings are saved with a reason in `<file>_global_findings.json`. A finding is anchored as a comment around the whole paragraph; findings in text boxes are anchored at the paragraph holding the text box, and footnotes are never used as anchors. Very long documents (over about 60,000 tokens) are reviewed in parts split at top-level headings.

---

## Checks

Before a local proposal is used, the service:

- requires a unique source span (exact or whitespace-normalized); rejects ambiguous or partial-word matches rather than selecting the first occurrence
- minimizes only if the resulting span stays at the original position and produces identical full-element text; otherwise retains the original anchor
- rejects spans that start or end inside a word in the actual text, new text glued onto a neighbouring word, and obviously garbled text (valid forms such as "IAF:s", "t.ex." and web addresses are recognized)
- rejects any change to a legal reference ("6 c §", "1 kap. 6 §", SFS numbers such as "1997:238")
- rejects replacements too different from the original (`low_similarity`), with an exception for pure comma and semicolon edits
- ignores changes that only add whitespace

Rejected proposals are logged with their reason. Accepted proposals then pass a quality filter that mainly adds warnings to `<file>_suggestion_filter_report.json`:

| Code | Meaning |
|---|---|
| `weak_locality` | The `old` span is long, which suggests a broad rewrite. |
| `multi_sentence_rewrite` | The proposal rewrites several sentences. |
| `oversized_rewrite` | The new text is much longer than the original. |
| `stylistic_rewrite` | A stylistic word swap rather than a correction. |
| `functional_shift` | The proposal seems to change what the text says or does, not just its language. |
| `internal_note_rewrite` | The proposal rewrites an internal note or TODO marker. |
| `quote_style_shift` | Typographic quotation marks replaced by straight ones. |
| `sensitive_element_growth` | The text grows noticeably in a sensitive element (header, footer, footnote, table cell, text box). |

Warnings do not mean a proposal is wrong; they help when tuning the prompt and the checks.
Active deterministic guards also reject selected meaning risks (modality, negation,
quantifiers, alternatives, terminology, attribution, ownership, analytical scope
and protected source/system text). A valid model assessment of medium or high
meaning risk is rejected. Missing or invalid assessments are diagnostic, not a
substitute for the deterministic checks. Priority and other assessment fields
are not numerical acceptance thresholds. A narrow independent-correction
mechanism can retain an unambiguous grammatical correction from certain
composite proposals; it is not a general rewrite splitter.

Planning and rendering recheck text coordinates; no fallback may relocate a
failed change to another paragraph. Protected Word structures may prevent
insertion even after a proposal passes the checks. Unchanged hard hyphens are
preserved where the renderer can safely split around them. The user must still
review proposed edits; the checks do not prove linguistic or semantic correctness.

---

## Readability (LIX)

LIX before and after is computed deterministically from the structure JSON and the suggestions JSON:

```bash
python -m app.src.JBGReadabilityMetrics <file>_structure.json [<file>_suggestions.json]
```

LIX = words/sentences + 100 × long words (more than six letters)/words. Body paragraphs, table cells and text boxes are counted; headings, headers, footers, footnotes, hidden text and generated content are not. The value is reported for the whole document and per top-level chapter. The "after" value is a simulation from accepted proposals that can be applied in memory within the LIX scope, before Word rendering. It can include proposals that cannot be inserted into the result file. It is not a measurement of the finished Word document. LIX is an indicator, not a quality score: a clearer rewrite can raise LIX when short words disappear.

---

## "Om klarspråkningen"

When enabled, a section is added last in the document, on a new page:

- run facts: date, model, result mode, whether the prompt was customized, selected local review level and whether it was used
- tables: model calls and tokens per phase (including tokens re-used from cache), local proposals, global findings per category, and LIX for the whole document and each chapter

The section follows the same rules in every document: it is placed after all existing content, has an unnumbered heading in a heading style taken from the document (numbering is switched off if the style is numbered; bold text if the document has no heading styles), and in tracked mode it is one tracked insertion, so rejecting it restores the original document exactly. A hidden bookmark marks it, so a new run skips and replaces it instead of adding a second one.

When the section is off but LIX is on, LIX is added as a comment on the document's title instead (the first paragraph in the Title style, otherwise the first body paragraph with text). A partial result still includes the mandatory minimal warning described above, even when the optional full section is off.

---

## Output files

Each run writes, next to the uploaded file (see [Data handling and retention](#data-handling-and-retention) for how long they are kept):

| File | Content |
|---|---|
| `<file>_structure.json` | the extracted elements, plus `excluded` (hidden and generated paragraphs) |
| `<file>_suggestions.json` | the accepted local proposals |
| `<file>_suggestion_filter_report.json` | post-validation proposals, acceptance decisions and quality warnings/errors (not the raw API response) |
| `<file>_global_findings.json` | global findings, accepted and rejected (with reasons) |
| `<file>_run_summary.json` | settings, level and profile, token usage per phase, proposal counts, assessments, quality guards, independent corrections, per-proposal planning/rendering outcomes, Word diagnostics, LIX, section and comment results |
| `logs/<job_id>.log` | the session log, including every rejected proposal and its reason |

---

### Per-proposal planning and rendering diagnostics

The run summary's `proposal_outcomes` array has one entry for each accepted
local proposal, in the same order as `_suggestions.json`. Use the one-based
`proposal_index` to distinguish several proposals targeting the same
`element_id`; it identifies a proposal within this run, not across model runs.
Each entry records the resolved source element (including `footnote_id` for
a footnote), planning and rendering status, and machine-readable reasons.
Unknown targets have no resolved element ID. For example:

```json
{
  "proposal_index": 12,
  "element_id": "footnote_3",
  "element_type": "footnote",
  "footnote_id": "7",
  "planning_status": "planned",
  "planning_reason": null,
  "rendering_status": "skipped",
  "rendering_reason": "footnote_anchor_not_editable"
}
```

Typical reasons include `planning_anchor_unresolved`, `unknown_element_id`,
`overlapping_change_conflict`, `anchor_prefix_mismatch`,
`footnotes_part_missing`, `footnote_not_found`, `footnote_anchor_not_editable`
(an anchor could not map to editable nodes in a single footnote paragraph)
and `unsafe_span_run_content` (the row lists the affected OOXML tag names
in `unsafe_span_elements`). Unexpected errors have a generic code rather
than their potentially sensitive exception message. A successful tracked change
also records its word-level status and fallback reason when available.

For a completed run, `accepted = planned + planning_skipped` and
`planned = applied + failed`; the existing `failed` count still means
rendering failures only. Planning skips have `rendering_status: not_attempted`.
If the pipeline aborts, an unfinished stage remains `not_completed`;
`proposal_outcomes` is null if planning was never reached. Applied means
the proposal was reported applied by the renderer; delivery of the DOCX
still requires the run itself to succeed. Motivation comments are counted
separately as before.

The diagnostics do not change any selection, ordering, safety check or Word
rendering rule and contain no old/new text or motivation. A skipped proposal
is also logged with its index, resolved element ID, stage and reason, including
the tag names for an unsafe span. Raw exception messages are not emitted by
these per-proposal log entries. The summary follows the existing debug-data
retention rules; no new output file or model call is needed.

Footnote anchors use the same untrimmed source-text projection at extraction
and rendering: descendant `w:t` text and hard hyphens, in XML order. Whitespace
is only stripped for the blank-note exclusion test. The exact prefix and
editable-paragraph checks still apply; opaque runs remain protected (including
simple markup in footnotes). Re-extract the original DOCX when replaying saved
accepted proposals rather than reusing an old trimmed structure.

When motivation comments are enabled in tracked mode, an applied footnote
change's comment is anchored in the main document at the unique stable
footnote reference (Word ignores comment references within footnote text).
The comment explicitly identifies the footnote change and contains the
proposal's before/after text and motivation. If the reference shares a
run with ordinary text, the service can use the referencing paragraph
when it contains exactly one reference and has no unsupported content.
An unresolved, revised, ambiguous or protected reference skips only the
motivation comment; the successfully applied tracked change remains.
No reference run is split, moved, renumbered or rewritten. Other comment
hosts and simple markup are unchanged. Renderer success reports XML
attachment, not a guarantee of how every Word version displays comments.

---

## Data handling and retention

### Download contract (13A)

Only a full HTTP 200 response with the exact DOCX media type, a known
complete/partial outcome and the application byte count (`X-JBG-Result-Size`)
is a result download. The server validates the published ZIP (unique member
names, required nonempty Word parts, CRC of every member) without extraction
or document XML parsing; this is package integrity, not a complete Word schema
validation. The frontend compares the decoded blob size with the declared byte
count before initiating the browser download. It cannot confirm saving to disk.
Range requests are rejected (400) before accessing files, including requests
with If-Range. `Cache-Control: no-store` and `Accept-Ranges: none` apply to
all download responses. Pending results return 202; unavailable, malformed-ID
or ambiguous/mismatched results return 404; invalid packages return 500 with
a fixed delivery error. Known failed jobs retain their safe review error.
Only canonical UUID4 IDs are resolved to result paths. Unknown-job status
polling remains unchanged. Partial *review* results still use full HTTP 200
DOCX transfers and retain their distinct outcome and filename; they are not
HTTP 206 byte transfers. Rejected requests do not delete any result.

### Fixed result retention and repeated downloads (13B)

A complete or partial result is available for repeated full GETs for 24
hours from publication. The staged DOCX's modification timestamp is set
immediately before its atomic rename to the final result name. All readers
use that timestamp, not job creation, the companion's timestamp or last
access. Status and download refuse expired results even if cleanup has not
yet removed the files; the download deadline is checked again after ZIP
validation. Expired or missing results return a fixed unavailable error
(HTTP 404 on downloads; status also returns 404 for a recognized expired or
unavailable completed job). A completely unknown status remains 202 for
cross-worker polling. Status responses now also use `Cache-Control: no-store`.

Repeated downloads read the same immutable bytes; they neither restart
the review nor renew the deadline. The sanitized companion follows the
DOCX's lifetime; pending and orphaned artifacts still have the one-hour
fallback. Clearing in-memory job state does not affect a valid publication.
Existing DOCX results created before 13B use their existing mtime, rather
than starting a new 24-hour window at deployment. This assumes the service
clock and filesystem preserve the timestamp. If the result storage is lost
during a restart or deployment, the result cannot be recovered; 24 hours
is a maximum access window, not a backup or availability guarantee.
Transfers already underway at expiry may complete or be interrupted by
cleanup. No application-level encryption, delivery acknowledgement or
persistent browser history is introduced. The GUI continues to start one automatic download.

### Repeat download in the GUI (13C)

After a completed or partial review the **Starta** button becomes
**Ladda ner igen** when delivery succeeds, or **Försök ladda ner igen**
if delivery fails temporarily. The manual button is a non-submit
button that makes only another GET for the same result. Form controls
remain locked; duplicate clicks, Enter and synthetic submit events
cannot start a second review. While a download is in progress the
button is disabled and marked busy. Reload the page to start a new review.

A complete result keeps the normal success status without a modal.
A partial result keeps its distinct filename and warning on every
successful download. Transient errors keep the retry button; an
authoritative HTTP 404 with `download_result_unavailable` disables it
and explains that the file may have expired or disappeared. A generic
proxy error is not proof of expiration. Job ID, filename, outcome and
sanitized details stay only in the current page's memory, not browser
history/storage or a cached copy of the DOCX. New access does not renew
the 24-hour server deadline. Reloading loses the repeat-download state.

| What | Kept |
|---|---|
| The uploaded Word file and its JSON files | deleted as soon as the run is finished, also after an error; 1-hour fallback |
| Published complete/partial DOCX and sanitized review-details companion | unavailable at 24 hours from publication; deleted by cleanup, including after repeat downloads |
| Pending result files, orphaned companions and other abandoned result artifacts | eligible for cleanup after 1 hour |
| Logs (`logs/<job_id>.log`) | 30 days; they contain no document text, only element ids, reasons and text lengths |
| Unpacked working copies of the Word file | deleted as soon as each step is done |
| A job's status in memory | existing 1-hour age limit for finished jobs (24 hours for unfinished jobs), measured from job creation; publication does not depend on memory |

The cleanup runs every 10 minutes while the service is running and at every
upload. Physical deletion may lag the access cutoff by the cleanup interval
or longer if the service is stopped or deletion fails; an expired result is
not served even when still present. The file name of the uploaded document
is written to the log.

For troubleshooting, set `JBG_KEEP_DEBUG_DATA=1`: the upload and its JSON files are then kept (until the 1-hour cleanup) and the logs show the text of rejected proposals. Use it in development environments only.

---

## Configuration

Settings in `.env` (see `.env_template`):

| Variable | Purpose |
|---|---|
| `FRAME_ANCESTORS` | Allowed parent pages when the service is embedded in an iframe |
| `APP_TITLE` | Title shown in the page |
| `JBG_MAX_PARALLEL_MODEL_CALLS` | Simultaneous local model calls (default 4; 1 = in sequence) |
| `JBG_KEEP_DEBUG_DATA` | `1` keeps uploads and JSON files after the run and shows document text in the logs (development only; default off) |

Model calls use the bounded application-owned transient retry policy and shared stop signal described above (at most four retries per logical call). The logged-in user name comes from the `X-MS-CLIENT-PRINCIPAL-NAME` header set by Azure App Service authentication.

### Version

The page shows the version under the title, e.g. "Version 1.0.0 · a1b2c3d (dev)", and the same information is saved in `<file>_run_summary.json` and in "Om klarspråkningen", so every result can be traced to the code that produced it.

- The version number is in the file `VERSION`; update it by hand for each release.
- Version 1.2.6 (release candidate, patch 14A–E) separates the common
  server-owned local review contract from editable editorial prompts;
  adds IAF-standard (default) and Kommunikatör standard, modal editing,
  optional named browser-local instructions and versioned import/export.
  The selected built-in, version, policy version and customization flag
  are recorded in the run summary and Om klarspråkningen; personal names
  and raw overrides are not logged or included in that metadata.
  The slider, global review, renderer, retention and deployment
  workflows are preserved. Dev and prod remain accepted 1.2.5 until
  separately verified/promoted. See
  [implementation notes](IMPLEMENTATION_NOTES.md#patch-14e--release-candidate-126).
- Version 1.2.5 hardens full DOCX delivery (exact HTTP 200, ZIP integrity,
  outcome and decoded size checks; no byte-range responses), keeps published
  complete/partial results and sanitized details for at most 24 hours from
  publication, and allows re-download/retry on the current page without a
  new review. Ordinary downloads do not delete results or renew expiry.
  Original/diagnostic and log cleanup, model calls, rendering, Azure
  authentication and workflows are unchanged. See
  [implementation notes](IMPLEMENTATION_NOTES.md#patch-13d--release-125).
- Version 1.2.4 adds Word-compatible footnote motivation comments in tracked
  mode. Prefer the unique stable footnote reference in the main document;
  use the safe single-reference paragraph fallback when necessary. Each
  comment contains the footnote motivation and the before/after text.
  Unsupported reference hosts omit only the comment, preserving the applied
  revision. Text-rendering guards, simple markup and model behaviour are
  unchanged. See [implementation notes](IMPLEMENTATION_NOTES.md#patch-11c--release-124).
- Version 1.2.3 adds a metadata-only model/key check at upload,
  safe runtime error classification, bounded per-call transient retries
  and a shared stop signal across local/global review on permanent errors.
  Explicit complete, partial and failed outcomes distinguish valid empty
  results from failed reviews. Partial Word results always include a
  warning; safe coverage and reasons are available in the diagnostic
  summary, optional Word report and failure-only GUI modal. Existing
  document-integrity and deployment gates are unchanged. See
  [implementation notes](IMPLEMENTATION_NOTES.md#patch-10e--release-123).
- Version 1.2.2 is a release-stability update: isolated regression tests,
  fail-closed local startup, mandatory CI tests, commit-based release ZIPs
  and verified artifact handoff, with selective GitHub Actions upgrades.
  The language-model, review and Word-rendering logic, retention policy
  and Azure authentication are unchanged from 1.2.1. See
  [implementation notes](IMPLEMENTATION_NOTES.md#patch-9e--release-122).
- Version 1.2.1 adds per-proposal planning/rendering diagnostics and fixes footnote text-anchor coordinates without weakening tracked-change safety. A frozen 55-proposal replay on one report improved from 46 to 50 applied changes, while the same five unsafe spans remained protected. See [implementation notes](IMPLEMENTATION_NOTES.md) for scope and verification details; this is not a linguistic-quality score.
- Commit, branch and environment come from `build_info.json`, generated by `scripts/write_build_info.py` via the release packager in both workflows (the deployed package does not contain `.git`). Locally, the commit is read from git; without git the line shows "(lokal)".

Endpoints: `/` (the page), `/config`, `/me`, `/review_prompts`, `/get_editable_prompt/`, `/upload/`, `/status/{job_id}`, `/download/{job_id}`, `/healthz`.

---

## Folder structure

```text
JBGLangImprover/
├── app/
│   ├── main.py                            web app and endpoints
│   └── src/
│       ├── JBGLanguageImprover.py         orchestrates a run
│       ├── JBGDocumentStructureExtractor.py
│       ├── JBGContentClassifier.py        hidden text and generated content
│       ├── JBGLangImprovSuggestorAI.py    local review and checks
│       ├── JBGGlobalAnalyzerAI.py         global review and its validation
│       ├── JBGModelClient.py              OpenAI client, retries, parallel limit
│       ├── JBGReviewOutcome.py            Sanitized terminal coverage and reasons
│       ├── JBGUsageTracker.py             token counting
│       ├── JBGChangePlanner.py, JBGTokenDiffEngine.py
│       ├── JBGTrackedChangesRenderer.py, JBGSimpleMarkupRenderer.py
│       ├── JBGCommentsRenderer.py, JBGGlobalFindingsRenderer.py
│       ├── JBGAboutSectionRenderer.py     "Om klarspråkningen"
│       ├── JBGReadabilityMetrics.py, JBGReadabilityCommentRenderer.py
│       ├── JBGRunSummary.py, JBGRevisionIds.py
│       └── JBGDocxPackage.py, JBGDocumentPartAdapter.py,
│           JBGHeaderFooterPartAdapter.py, JBGFootnotesPartAdapter.py
├── policy/
│   ├── prompt_policy.md                   local review
│   └── global_prompt_policy.md            global review
├── templates/index.html
├── static/ (styles, javascript)
├── tests/
├── BACKLOG.md
└── README.md
```

---

## Running locally

### Windows PowerShell (recommended)

The tracked `start_local_service_template.ps1` is the template for the
local, ignored `start_local_service.ps1`. On first use, copy the template
to that local filename and edit the CONFIG block. For an existing local
script, **do not overwrite it with the unconfigured template**: back up the
local script outside the repository, preserve its own `$TempDir`, `$DevRoot`, `$BasePython`,
`$VenvName` (or custom `$VenvDir`), and port, then create a configured copy of the new template and use it to
replace the local script. Keep `$Py` pointing to that venv's
`Scripts/python.exe`, `$VenvRequirements` pointing to the requirements
file and `$App = 'app.main:app'`. The old pip/Uvicorn/activate/deactivate
variables are no longer used. Keep any local configuration out of Git.

Run the configured local script as usual. It pulls the current branch with
`git pull --ff-only`, creates the configured venv if needed, installs
dependencies from `requirements.txt`, and runs the full isolated
`python -m pytest -q` suite. Only after every step succeeds does it start
Uvicorn with the same venv's Python, bound to 127.0.0.1 and the configured
port (8060 in the template). A failed command stops startup and restores
the caller's working directory; fix the reported error before retrying.
The script does not change the active shell venv, switch branches, force
a merge or independently upgrade Uvicorn.

For a manual start from an already updated checkout (Bash, with the
project venv activated), keep the same test gate:

```bash
python -m pip install -r requirements.txt &&
python -m pytest -q &&
python -m uvicorn app.main:app --reload --host 127.0.0.1 --port 8060
```

Then open `http://127.0.0.1:8060` (or your configured port), upload a
Word document, enter an OpenAI API key and choose a model.

## Tests

The test suite builds temporary Word documents and uses a simulated model, so no API key is needed. It covers extraction (including hidden text, generated content and other authors' tracked changes), the checks on local proposals, the global review and its validation rules, rendering in both modes (body, tables, text boxes, headers, footers, footnotes, comments), the "Om klarspråkningen" section across many document shapes (including a simulated "reject all"), LIX, parallel calls, the form's defaults and the `/me` endpoint. Run it from the repository root:

```bash
python -m pytest -q
```

Use the project's virtual environment with all dependencies in
`requirements.txt`. Pytest discovers both the unittest classes and the
standalone pytest functions/parameterized cases; the older
`unittest discover` command alone is not a full-suite check and does not
activate the pytest safety fixture.

Web-app tests use `tests.runtime_isolation.isolated_app()` (or the pytest
`main` fixture): each test imports/uses the app in a temporary working
directory with its own uploads, results, logs and jobs. Close TestClient
instances before the context exits. The actual retention and download logic
runs against those temporary files only. The full pytest suite disables
inherited diagnostic flags and .env loading, blocks unmocked synchronous and asynchronous OpenAI clients,
and restores environment overrides after each test. Tests may explicitly
enable diagnostics only in test-owned locations. Run serially within each
process; these app tests temporarily change process-global paths and cwd.

For release verification, use `python -m pytest -q -rs` to show skip
reasons. In a fully provisioned Windows environment the two Linux shell
execution tests are expected to skip; the native Windows PowerShell test
must pass. On the Linux deployment runner with the required shell tools,
the two workflow execution tests must pass and only the Windows-native
startup test is expected to skip. Investigate any other skips before
accepting a release. After 9D the maintainer reported 549 passed,
2 skipped (Linux shell tests) and 221 subtests passed on Windows.

Tests that need FastAPI are skipped automatically where it is not installed. The project depends on `bayoo-docx` (see `requirements.txt`), a fork of an older python-docx that installs itself as the `docx` module; tests and test fixtures must not rely on newer python-docx features such as `Document.add_comment`.

---

## Azure build and deployment

The dev and prod workflows use a clean checkout and Python 3.13. Each
build creates a fresh venv in a unique runner temporary directory; its
Python installs the requirements and runs the full isolated pytest suite.
Any test failure stops the build, so the dependent deployment job cannot
run.

After testing, `python -m scripts.package_release` verifies that tracked
files and the checked-out HEAD still match the workflow's `GITHUB_SHA`.
It creates a ZIP from that Git commit using `git archive`, adds fresh
`build_info.json` generated from the workflow environment, and validates
the member list, Git commit comment and archive integrity. Untracked data,
including a stale release, venv, logs, uploads and local configuration,
cannot enter the archive; known forbidden local paths are also rejected
if accidentally tracked. Configuration templates are allowed. This is
a path-based guard, not a general secret-content scanner. The file set is
deterministic; build metadata intentionally contains the current build time.

The build publishes the SHA-256 digest of its completed release ZIP as a
job output. The deploy job downloads the artifact to its own unique
temporary directory, requires a valid matching digest and verifies ZIP
integrity before Azure login. A missing, empty, corrupt or substituted ZIP
stops deployment. The verified ZIP is passed directly to Azure without
unpacking it into the runner's checkout. The existing Azure identity,
secret references, app and dev/prod slots are unchanged. Tests run during
the build, not in Azure's `startup.sh`.

Both workflows use checkout v5, setup-python v6, upload-artifact v6 and
download-artifact v7 (Node 24 actions; self-hosted runner 2.327.1 or later
required). Runner 2.338.2 was verified in the service's run logs; the same
host successfully ran these versions for the sister service. Patch 12
prepares Azure Login v3.1.0 (immutable upstream release using Node 24),
with the existing system-assigned managed identity (`auth-type: IDENTITY`).
The tenant/subscription inputs, permissions and deployment targets remain
unchanged; there is no OIDC or client-ID migration. Webapps-deploy remains
v3. No application Node.js toolchain is introduced. The upgraded login action passed in dev at `63cf3d6`: Azure Login resolved
v3.1.0, used system-assigned managed identity and deployed successfully
without the previous Node 20 deprecation warning.

Release regression tests parse the workflow YAML (PyYAML is an explicit
test dependency), check triggers, gates, artifact handoff and Azure
settings, and verify exact archive contents and build metadata. On Linux
with the runner shell tools, they also execute the actual Bash steps in
disposable checkouts with stubbed venv/pip/pytest and artifact transfer
but real Git, packaging, digest and ZIP checks. The executable fixture
uses a private child of RUNNER_TEMP when available; only PATH and
LD_LIBRARY_PATH are inherited from the toolchain. It supplies its own
Git configuration, environment, runner paths and command files, with no
inherited credentials or Python startup hooks. A missing command log
fails explicitly with the captured shell diagnostics. These two shell
execution tests are skipped on Windows; the native PowerShell startup
execution test runs there instead. The environment and temporary-directory
isolation tests run on both platforms. Neither test deploys, installs dependencies or
starts the actual service. Verify the real Actions/Azure run on dev
before promoting to prod.

### Dev release acceptance checklist (1.2.4 / patch 11C)

1. In the project's venv, run `python -m pytest -q -rs` on the release
   branch, review the results and skip reasons, and check `git diff --check`.
   Confirm `VERSION` is 1.2.4 and only the four intended documentation/
   version files were changed by 11C. Run the existing frozen word-level
   baseline comparison against `3a6643da779dabf97ff57f1b554b25d049ad97a2`
   (11A) in a new location outside the repository; all twelve cases should
   match. The application script runs this check. If Node.js is available,
   also run `node tests/test_review_outcome_gui.cjs`; this dependency-free
   simulated GUI check is not a new CI requirement. Verify the production
   footnote probes and representative local review as described in the
   implementation notes (reuse verified 11B observations). Record the Word
   version/build and check independent accept/reject and save/reopen.
   Commit and push the feature branch only if the local gates pass.
2. Update `dev` from its remote with a fast-forward-only pull. Merge the
   tested feature branch, review the resulting commit and push `dev`
   to trigger the dev workflow. Do not push or merge `prod`.
3. Open the Actions run for the exact pushed dev commit. Check successful
   dependency installation, full pytest execution (including the Linux
   shell execution tests; investigate unexpected skips), packaging and
   artifact upload. Check successful download, SHA-256/ZIP verification
   before Azure login, and deployment to the dev slot. If anything fails,
   investigate before retrying or promoting.
4. Open the deployed dev service. Check `GET /healthz` returns HTTP 200
   and `{"ok": true}`. In `GET /config`, verify the `version` object's
   `version`, `commit`, `branch` and `environment` match 1.2.4, the
   deployed Git SHA and dev. The version label below the GUI title must
   agree (version, short commit and dev). Reload the page if assets are cached.
5. With an authorized model/key, process a small non-sensitive DOCX
   (preferably with body text and a footnote), using tracked changes,
   motivations, global review and the optional About section. Check normal
   progress, successful download with the ordinary green status and no
   modal, readable Word output and intact footnote references/numbering.
   Confirm actual motivated footnote changes have visible comments at the
   correct body references (or safe referring paragraphs), with the correct
   old/new text. Check that existing comments are retained and explicitly
   test accept/reject on separate copies. If the model proposes no footnote
   edit, the smoke test does not demonstrate footnote motivation placement;
   use the previously verified synthetic probes as deterministic controls.
   Check the program version and review coverage in the Word report.
   With diagnostic retention explicitly enabled only in an authorized test
   environment, the summary should agree. This is a functional smoke test,
   not a new linguistic quality measurement or a full regression run.
6. Optionally preview the partial/failure-only modal via the browser console
   in an isolated test page using simulated details, for example
   `showReviewDetails(null, "failed", {message: "Simulerat fel – endast för test."})`.
   Confirm that it closes with Stäng/Escape. This exercises the presentation
   only; the automated mocked tests cover runtime failures and publication.
   Do not intentionally exhaust real quota or send confidential documents.
7. Record the dev commit, Actions run URL, test/skip results and smoke-test
   outcome. Only after these checks pass clean up the merged feature branch.
   Close the pending dev acceptance items in the next documentation update;
   do not trigger another deployment solely to tick those items.
   Production promotion requires a separate decision.

Patch 11C changed only release documentation and `VERSION`. The 1.2.4
technical dev release succeeded at `3bfa829` (619 passed, 1 skipped,
360 subtests passed), and the maintainer reported positive Azure dev tests.
The exact local counts, Word build and individual manual observations were
not supplied. The separate historical 1.2.3 practical smoke test was not
recorded. Patch 11C did not change dependencies or workflows.

### Node 24 deployment maintenance (patch 12)

Patch 12 updates only the Azure Login action reference in the two workflows,
the matching regression assertion and documentation. VERSION stays 1.2.4.
Local pytest and the workflow/packaging checks are required before merging to
dev. In the exact resulting dev Actions run, additionally verify:

- Azure Login v3.1.0 resolves and logs in using system-assigned managed identity;
  no Node 20 runtime deprecation warning remains.
- Fresh dependency installation, full pytest, archive creation, artifact
  download and digest/ZIP verification all succeed before deployment.
- OneDeploy succeeds for the dev slot. Check /healthz and /config plus the GUI
  version (1.2.4 with the new commit) and a non-sensitive review/download.

Do not change authentication, secrets or runner settings to suppress warnings.
The prod workflow definition is updated for a future separate promotion, but
patch 12 tests deploy only to dev. Do not push or dispatch a prod deployment.
Record the exact successful Actions run and practical outcome before deleting
the patch 12 feature branch.

### Dev release acceptance checklist (1.2.5 / patch 13D)

13D changes only BACKLOG.md, IMPLEMENTATION_NOTES.md, README.md and VERSION.
The 13A–C runtime changes are covered by isolated Python regression and
dependency-free JavaScript tests. Before merging and accepting dev:

1. On `feature/repeat-downloads`, in the project's activated venv, run
   `python -m pytest -q -rs` and review all skips (two Linux shell execution
   tests are expected skips on Windows). Run
   `node tests/test_review_outcome_gui.cjs` if Node is available. Verify
   `git diff --check`, the four intended paths, and VERSION 1.2.5.
2. Reuse verified practical results from 13A–C and complete any missing
   checks: use a small non-sensitive DOCX for one review, confirm the first
   automatic download opens in Word without repair and retains the expected
   tracked changes/comments, and click Ladda ner igen. Confirm identical
   downloaded bytes, no new POST /upload/ or model call, and locked settings.
   A full successful result has no modal; partial results retain their
   distinct filename and warning. Reload to reset the page. Optionally
   simulate a transient connection failure after completion with DevTools
   offline/online; the retry should fetch the same result. Do not induce real
   API failures or change the timestamps of actual service files. Isolated
   tests cover exact expiry, deletion failure, partial results and integrity
   errors. The 24-hour window is not a storage-durability guarantee.
3. Commit and push the verified release feature branch, fast-forward update
   dev, merge the feature branch and inspect/push the resulting dev commit.
   Keep the feature branch until dev acceptance. Do not touch prod.
4. In the exact resulting dev Actions run check successful fresh dependency
   installation, full pytest (including Linux shell execution; investigate
   unexpected skips), archive/metadata, artifact download, digest/ZIP
   verification, Azure Login v3.1.0 via system-assigned managed identity
   without Node 20 warning, and OneDeploy to the dev slot. No workflow
   changes are introduced by 13D.
5. On the deployed dev service confirm HTTP 200 and `{"ok": true}` from
   /healthz and version 1.2.5, expected full Git SHA, branch and environment
   dev from /config and the version label. Hard reload if assets are cached.
   Perform a non-sensitive GUI and Word review with automatic/repeat download.
   Confirm the same bytes and no new upload when repeating; verify the original
   failure-only modal still behaves as intended. No need to wait 24 hours
   or intentionally break the deployed service.
6. Record exact dev SHA, Actions run URL, test/skip counts, deployment and
   actual health/config/GUI/Word observations. Only delete the merged feature
   branch after these pass. Close dev acceptance in a later documentation
   update; no deployment solely to mark the checklist. Prod promotion is a
   separate decision.

**Recorded outcome (2026-12-17):** `1.2.5` merged to dev at
`fb6e593298074fd4617ac354db51eda4956e2a87`.
[Actions run 50072521538](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50072521538)
passed 636 tests, one skip (reason not printed), and 396 subtests.
Packaging, SHA-256/ZIP verification, managed-identity login and Azure dev
deployment succeeded without an observed Node 20 warning. The maintainer
confirmed the deployed version worked as expected. Separate exact local
13D test counts, health/config responses, Word build and individual
offline-retry/expiry observations were not supplied. Dev acceptance is
closed on the available evidence.

**Final dev and prod acceptance (2026-12-18):** Patch 13E simplified the
edit-level tooltip, without changing its level-specific descriptions or
review behavior. The final dev commit is
`8170d5d74fa0a430aa39391721ef84edf4b8519f`;
[dev Actions run 50251325615](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50251325615)
passed build/deployment and the maintainer approved practical dev use.
Prod was fast-forwarded from 1.1.1 to that exact commit (VERSION 1.2.5).
[Prod Actions run 50252187734](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50252187734)
passed 636 tests, one skip (individual reason not printed) and 398
subtests. Build archive (126 tracked files plus build_info.json),
digest/ZIP verification, managed-identity login and OneDeploy to prod
succeeded; no observed Node 20 warning. The maintainer confirmed prod
worked as expected. Separate health/config responses, Word build and
individual manual feature observations were not supplied. Version 1.2.5
is accepted in both environments.

### Dev release acceptance checklist (1.2.6 / patch 14E)

14A–D.2 have passed the maintainer's full pytest and practical GUI
checks. The 14E candidate changes VERSION, documentation, tests and a
voluntary comparison tool; it does not change the application logic,
prompt text, workflows or storage. **The deployed dev and prod releases
remain 1.2.5 until separately accepted.**

1. On `feature/prompt-variants`, with the normal venv active,
   run `python -m pytest -q -rs` and
   `node tests/test_review_outcome_gui.cjs` (if Node is available).
   The new frozen matrix tests 8 prompt paths × 16 level settings ×
   2 Word modes = 256 mocked full-pipeline cases. It includes a real
   global-review pipeline with a frozen response and verifies the
   1.2.5 global policy fingerprint. Review all skips (two Linux shell
   tests are expected skips on Windows), `git diff --check`, the
   intended changed paths, and VERSION 1.2.6.
2. Repeat a non-sensitive local GUI/Word smoke test with both defaults
   and a named personal variant, including modal apply/cancel/reset,
   selection changing the displayed name only after Klar, settings lock,
   storage persistence, save/update/import/export (including a conflicting
   import), actual Word changes and motivations, and Om klarspråkningen.
   Check both Word output modes, optionally global review, initial and
   repeated downloads and no new upload on repeat. Include an iframe
   smoke test if applicable. XML projections are not proof that Word's
   native UI opens and behaves correctly.
3. Complete the separate paired live quality comparison described below.
   Record observations, including any regression, rather than treating
   mock results or fewer/more suggestions as evidence of quality. Keep
   IAF-standard as the default. If a dev rollout is needed for additional
   evaluation, keep the acceptance gate open and record the pending checks.
4. Commit/push the verified candidate to the feature branch, fast-forward
   update dev, merge and inspect/push the resulting exact dev commit.
   Keep the feature branch until dev acceptance; do not touch prod.
5. For the expected dev SHA check the real Actions build: fresh
   requirements, full Linux pytest (investigate unexpected skips),
   tested-commit archive and metadata, artifact digest/ZIP verification,
   Azure Login v3.1.0 via managed identity, OneDeploy to dev. Check for
   warnings, in particular Node 20. No workflow changes in this patch.
6. On the deployed service verify /healthz HTTP 200 and `{"ok": true}`,
   /config version 1.2.6, expected full Git SHA, branch and environment
   dev and visible version label. Hard reload cached assets if needed.
   Verify the actual prompt catalog/labels/default and repeat a practical
   GUI/Word review, including named prompt, optional global review,
   metadata and automatic/repeat download. Regression tests cover the
   failure-only modal without intentionally causing live API errors.
7. Record exact dev SHA, Actions run URL, test/skip counts, deployment
   outcome, health/config, GUI/Word and quality observations. Only delete
   the merged feature branch when acceptance checks have passed. Do not
   deploy solely to write a checklist result. Prod promotion is separate.

### Paired live comparison of local prompt quality (optional tool, required evidence for quality acceptance)

Use 3–5 varied, approved **non-sensitive** DOCX files (e.g. report,
decision text, public information, a short technical/legal passage,
and/or tables/footnotes). Compare frozen IAF prompt from 1.2.5,
IAF-standard and Kommunikatör standard on identical model, exact edit
level, temperature and document/output settings. Repeat each variant on
each original at least twice; language-model outputs remain stochastic
even at temperature zero. The test tool isolates prompt differences by
running all three with the current pipeline; it is not an old-versus-new
deployment benchmark. For actual old deployment behavior, the existing
1.2.5 prod service can be tested separately using the same settings.

From the repo root and activated venv, substitute your actual documents
and a supported, identical model id:

```powershell
$comparisonArgs = @(
    '--document', 'C:\temp\public-report.docx',
    '--document', 'C:\temp\public-decision.docx',
    '--document', 'C:\temp\public-information.docx',
    '--model', 'YOUR_MODEL_ID',
    '--level', '70',
    '--temperature', '0',
    '--output-dir', 'C:\temp\prompt-comparison-14E'
)
python .\scripts\compare_prompt_variants.py @comparisonArgs
```

This dry run prints the plan without writing an output directory,
requesting a key or making network calls. To execute the approved
comparison explicitly, use the same arguments:

```powershell
python .\scripts\compare_prompt_variants.py @comparisonArgs --run --confirm-non-sensitive
```

The live command requires authorization to transmit each document to
the selected model and may incur costs: 18–30 reviews at the default
two repetitions, with potentially several model calls per review.
It uses a process-local OPENAI_API_KEY or a hidden terminal prompt,
never a key in the command line, and performs metadata preflight.
Mode defaults to tracked (use --mode simple for a separate experiment);
global review is off to isolate the local prompts, model calls are
sequential, motivations and Om klarspråkningen are enabled. Output
must be a new directory outside the repo. Original documents are
unchanged; temporary copies and intermediate structures are removed.
The local result DOCX files are plaintext and remain until you delete
them. No default live execution in pytest, the apply script or CI.
The tool stops on the first partial/failed review, retains completed
results and manifest, and makes no further comparisons automatically.
Do not score partial/failed rows as complete results.

`comparison.json` identifies input hashes (document numbers match input
order), settings, prompt hashes, app/head metadata, repeat number,
status, counts, coverage, tokens and wall-clock seconds for each row.
Per-run `result.docx` and `summary.json` sit under doc/repeat/variant.
Commit the candidate before benchmarking to associate the version
with an exact commit; a dirty local tree can otherwise report its
preceding HEAD. Use the same input hash and settings for paired reviews.
For a second level/mode, use a different new output directory.

Human review: for each matched document/repeat, compare meaning and
precision, protected terms/statistics/legal references, useful,
missed and incorrect changes, comments/motivations and source
formatting, actual Word acceptance/rejection, and coverage; record
counts and notable examples of both gains and regressions. Use
`usage`/coverage and elapsed seconds for relative workload, not
estimated billing or quality scores. Actual billed cost requires
provider billing data. Deterministic tests and the script cannot
establish human editorial quality or actual Word UI behavior.
Record the live findings and decision in IMPLEMENTATION_NOTES.md
without storing document contents, API keys or personal prompt names
in the repo. Manual paired GUI runs using the same settings are also
valid evidence.

---

## Tuning the prompts

Change one thing at a time and compare the output files of two runs on the same document: the suggestions JSON, the filter report, the global findings (including the rejected ones and their reasons), the log, and the Word document itself. Useful questions:

- Did the number or kind of proposals change? Did important improvements disappear?
- Did the model suggest broader rewrites or more stylistic changes?
- Did more proposals get rejected, and for which reasons?
- For the global review: are the findings useful, respectfully worded and in the right category?

Model output varies between runs of the same document, so judge a change over several runs rather than one.

---

## Known limitations and plans

Open issues and planned improvements are tracked in `BACKLOG.md`, for example text inside content controls (not yet read), proposals rejected as too different from the original (dates, synonyms), and a possible simplification of the result options.

### Experimentell torrkörning av uppdelade AI-förslag (avstängd som standard)

Med `JBG_SUGGESTION_SPLIT_DRY_RUN=1`, spårade ändringar och aktiverad
ordnivårendering jämför programmet varje säker uppdelningskandidat med sitt
ursprungliga förslag. Testerna körs **isolerat** mot tillfälliga kopior av
originalets DOCX-paket. Inga provändringar sparas och den ordinarie
Word-renderingen får fortfarande exakt de ursprungliga förslagen.

Om `save_intermediate_json` är aktiverat sparas
`<originalnamn>_suggestion_split_dry_run.json` vid originalfilen. Rapporten
redovisar `already_word_level`, `promoted_to_word_level`,
`still_span_fallback` och `unsafe_or_unrenderable` per **ursprungligt** förslag.
Torrkörningen kan vara långsammare eftersom varje kandidat provrenderas två
gånger. Den visar isolerad teknisk renderbarhet, inte att gruppkommentarer,
överlappande förslag eller en fullständig accept/reject-runda är verifierade.
Stäng av genom att ta bort miljövariabeln. För att avlägsna funktionen helt,
ta bort `app/src/JBGSuggestionSplitDryRun.py` och dess enda anrop i
`JBGLanguageImprover._build_change_plans`.
