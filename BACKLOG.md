# Backlog – JBGLangImprover

## Release status and next development cycles (priority order)

Version 1.2.5 is the latest accepted dev **and prod** release.
Version 1.2.6 is prepared on feature/prompt-variants in 14E; dev
release acceptance and subsequent prod promotion have not occurred.
The original 13D release was verified on 2026-12-17 at `fb6e593`
([dev Actions run 50072521538](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50072521538)).
After the 14-Plan documentation update and 13E compact edit-level tooltip,
dev and prod were aligned on 2026-12-18 at
`8170d5d74fa0a430aa39391721ef84edf4b8519f`.
[Dev run 50251325615](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50251325615)
and [prod run 50252187734](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50252187734)
both completed build and deployment successfully. The prod Linux gate
reported 636 passed, one skipped, and 398 subtests passed. The maintainer
confirmed practical success in both deployments. Patch 13 is closed;
see its history and IMPLEMENTATION_NOTES.md. No further prod change is
authorized by patch 14.

### Next cycles — revised scope and priority (2026-12-23)

The maintainer approved prioritizing selectable, editable local prompt
instructions after receiving two new klarspråk documents from the
organization's communicator. The earlier prompt-related portion of
patch 16 is brought forward as the new patch 14A–E. The unstarted
cross-layer duplicate-comment cycle (former 14A–D) becomes 15A–D,
the Word content-control cycle (former 15) becomes 16, and remaining GUI
usability (former 16) becomes 17. Historical 14-Plan records retain their
original numbering; the plan below supersedes them.

**14-Plan.1 was a documentation-only planning patch.** It was tested
(635 passed, 2 expected Windows skips, 385 subtests and 38 GUI cases),
committed and pushed. VERSION remained 1.2.5 through 14A–D.2. Work
on `feature/prompt-variants` from current dev; keep it separate from
production until the next dev release is approved. A dev push triggers deployment even for docs-only
changes; merge the plan separately only if the maintainer chooses to.

**Patch 14 — Selectable, editable local review instructions (candidate release 1.2.6).**

The user workflow follows Transkriberingshjälpen (JBGtranscription dev 1.3.0):
a dropdown of centrally maintained templates, a modal prompt editor,
reset to the selected standard, named browser-local instructions, and
explicit import/export. Reuse the interaction and validation principles,
not the audio/transcription pipeline or a shared storage namespace.
Relevant sister-service sources:
[policy/prompt_policy.json](https://github.com/slimebob1975/JBGtranscription/blob/dev/policy/prompt_policy.json),
[src/JBGPromptPolicy.py](https://github.com/slimebob1975/JBGtranscription/blob/dev/src/JBGPromptPolicy.py),
[main.py](https://github.com/slimebob1975/JBGtranscription/blob/dev/main.py),
[static/index.html](https://github.com/slimebob1975/JBGtranscription/blob/dev/static/index.html)
and [static/javascript/script.js](https://github.com/slimebob1975/JBGtranscription/blob/dev/static/javascript/script.js).

- [x] **14A – Isolate common non-editable policy and preserve the baseline (accepted).**
  Inventory the actual prompt assembly in `app/main.py`,
  `policy/prompt_policy.md`, `JBGEditLevel.py` and the model assessment
  suffix. The current policy has locked role/input/output sections, but
  protected names, titles, legal references and templates are still
  described in the editable default (and the current tests assert that
  layout). Move these invariants and meaning/precision requirements into
  server-owned common instructions, not merely a hidden/disabled browser
  field. Keep obligatory IAF terminology (including protected exceptions)
  common, preserve local scope, JSON/schema, exact anchors, motivations,
  no gratuitous rewrites, and the level/assessment contract. Adopt only
  the compatible format/delivery invariants below as common rules.
  Keep the current editable IAF wording as far as possible; do not
  duplicate moved rules unnecessarily. Record the old assembled prompt,
  the intentionally changed placement/wording, and frozen technical
  baselines; update tests that deliberately encoded the prior layout.
  All review paths (including old clients/no level, CLI where applicable)
  must retain existing deterministic validation, quality guards, planning,
  safe render/fallback and Word integrity. Locked instructions guide the
  model, but cannot guarantee semantic equivalence or prevent all prompt
  conflicts; code safeguards remain authoritative and unchanged. No
  weakening guards or adding a separate model call. No global prompt,
  category, or rendering change.
  Implementation details and deliberate assembly differences are recorded
  in IMPLEMENTATION_NOTES.md; the old combined prompt is a test fixture.
  In 14A legacy omitted/blank text still meant no editorial instructions;
  the mandatory contract remained. 14B changes default resolution.
  Maintainer confirmed full pytest and practical GUI result, and committed
  14A at `19bcf56b70e2456e30fafb234e14d480a3c409f0`. Exact test counts and
  individual Word observations were not reported.
- [x] **14B – Server-owned catalog and two built-in defaults (accepted).** Establish
  a single source of truth for stable ids, Swedish labels/descriptions,
  versions, exactly one default, and editable texts (e.g. a manifest with
  Markdown texts). `iaf_standard` (**IAF-standard**) is the default,
  based on today's editable text after moving common rules in 14A.
  A second built-in, provisionally `kommunikator_klarsprak` (**Klarspråk –
  kommunikatörens förslag**), is a pilot based on the 3-page source
  "Grundprompt för klarspråk" (187508). Adapt it to existing review
  semantics; the companion 1-page "Grundprompt för format och textleverans"
  (187510) informs shared delivery rules, not a third variant. Do not
  change IAF-standard's editorial inriktning to match the pilot.
  Expose only editable catalog texts/metadata through a server route such
  as GET /review_prompts (retain /get_editable_prompt/ for compatibility).
  At upload validate selected stable id and optional override, resolve
  the exact default or edited text on the server, assemble common locked
  policy and effective edit level before the existing metadata preflight
  and before job/runtime data creation. Unknown explicit ids, malformed
  catalog, forbidden markers, invalid/oversized overrides fail closed
  with safe messages; do not silently substitute a different variant or
  truncate text. Missing selection defaults to IAF-standard in the new
  contract; an omitted/empty override means the chosen server default,
  not an empty instruction. Preserve legacy non-empty `editable_prompt`
  requests as IAF-based overrides; explicitly test and document legacy
  missing/blank behavior and CLI compatibility rather than silently
  changing them. Agree and test bounded text lengths (e.g. 20,000
  characters like the sister service, with server-authoritative checks)
  and ensure a longer prompt fits the existing chunk/input budget.
  Record known built-in id/version, customized status relative to the
  selected default and policy/app version in run summary and "Om
  klarspråkningen"; never include raw custom prompt, an untrusted
  custom name, API key or document text in ordinary logs. Capture
  intended effective instruction at submission, not later browser edits.
  Implementation: `policy/review_prompts.json` schema 1, common policy
  and both variants version 1.0; GET /review_prompts; POST /upload/
  optional `prompt_id` and existing `editable_prompt`. Missing id
  selects IAF-standard; explicit invalid/empty id is rejected. Blank
  or omitted override selects the built-in even for old HTTP clients
  (intentional change from 14A). Limit 12,000 characters, with a second
  composed-system-prompt limit of 24,000 characters to reserve at least
  8,000 estimated document characters in the existing 8,000-token
  heuristic. No change to CLI semantics or chunk splitting. Carry the
  server's limit into 14C–D (not the sister service's 20,000). Catalog
  reads and selection/override validation fail closed before preflight.
  GUI still shows IAF-standard textarea; only safe error handling
  adjusted in 14B. Maintainer confirmed full pytest and GUI, committed
  and pushed 14B at `26199e23ee88bd0c62001a0e01ddd729d900b636`.
  Exact test counts and individual Word details were not reported.
- [x] **14C – Compact GUI and modal editor (accepted).** Replace the always-visible
  textarea with a labeled local-review dropdown and a "Redigera
  promptinstruktioner" link/button. Start each fresh page with IAF-standard
  selected (named saved instructions follow in 14D). Display the
  selected variant and distinguish unmodified standard from edited
  text; show what variant the draft is based on. Editing a draft does
  not modify the central policy. "Klar" applies, "Avbryt", Escape and
  backdrop dismissal retain the last applied selection/text. "Återgå
  till standardtexten" restores the selected built-in default within the
  draft, not a different variant; warn/confirm before discarding applied
  or unsaved edits when switching templates. Block upload until a valid
  catalog/selection is loaded; reject invalid/empty custom edits, show
  safe reload/recovery instructions instead of silently choosing a
  different default. Use accessible native dialog and focus/keyboard
  behavior including embedded iframe layout, existing styling, responsive
  long-text scrolling. Integrate with upload lock, safe preflight rejection
  restore, one-review-per-page, failure-only popup and repeat-download
  behavior; no changing applied prompts during/after a started review.
  Preserve the 1–100 slider and separate global-review control.
  Implementation: separate prompt-editor.js controller, native draft
  and switch-confirmation dialogs outside the upload form. Modal
  controls prevent variant changes with an open draft; Escape, Avbryt
  and genuine backdrop clicks discard only that draft. Reset is
  draft-only until Klar. New GUI submits stable id, optional edited
  text and the two expected catalog versions; stale versions are a safe
  pre-job rejection. Old clients remain compatible. The requested
  new pilot display name is Kommunikatör standard; its id and editorial
  version are unchanged. No prompt persistence until 14D. Remove the
  obsolete submit_old listener. Maintainer confirmed full pytest and
  practical GUI testing and committed/pushed 14C at
  `55ed71a85346199b69d1317ea8568b7839387f80`. Individual Word/iframe
  observations and test counts were not reported; release checks remain.
- [x] **14D – Named saved instructions and versioned import/export (accepted).** Permit
  explicit save-as, select, update with confirmation, delete and reset in
  the editor. Each personal saved instruction stores its validated text,
  display name and originating built-in id/version where relevant.
  Use a Klarspråkshjälpen-specific localStorage key; no server account store,
  sync, document/job data, API-key expansion or automatic persistence of
  case-specific drafts. Warn that saved instructions are visible to
  users of the same browser and exported files contain plaintext; don't
  store document or confidential case content. Limit count, name length,
  prompt length and import file size (sister-service precedent: 20
  instructions, 60-character names; use 14B's 12,000-character text
  limit for Klarspråkshjälpen). Keep
  server-owned presets/locked rules outside the exported file, with
  distinct service/format and schema version. Validate the whole import
  before writing, including ids/versions, names, duplicates, size,
  malformed or wrong-service files and conflict/capacity handling;
  never silently replace or apply imported text. Only an explicit "Klar"
  applies a chosen draft. Handle disabled/corrupt/quota-limited storage,
  asynchronous import cancellation and safely render names/text as data.
  Implementation: collapsible personal library in the modal, 720px
  maximum modal width with viewport margins. Separate localStorage key
  `klarsprakshjalpen.saved-prompts.v1`, strict service-specific JSON
  envelope version 1, 20 records, 60 code-point names, catalog text
  limit (12,000), 1 MiB UTF-8 limit including serialized library.
  Names are NFC/case-insensitively unique and may not duplicate built-in
  labels. Only known base ids are accepted; a valid differing version is
  retained and disclosed on load, and the current catalog versions
  govern submission. Imports are additive, all-or-nothing on validation
  or conflicts, and require confirmation. Explicit writes survive
  cancelling the editor; neither import nor saving applies a draft.
  Storage changes observed since opening are rejected without overwrite;
  unavailable/corrupt storage does not prevent one-off editing.
  Maintainer confirmed full pytest and successful practical GUI testing
  of 14D. Follow-up 14D.1 (accepted): simplify the expandable library
  to load/delete/import/export, show the linked name below the draft,
  place Spara/Uppdatera between reset and cancel, and prompt for the
  name in a separate modal when saving a new record. Save requires
  valid modified text; update additionally requires a linked saved
  record and preserves its name. Reverting disables both actions.
  Maintainer confirmed full pytest and practical GUI testing of
  14D/14D.1 and committed/pushed at `627a66c2bbc079108475226ce6be85a0bb73814f`.
  Follow-up 14D.2 (accepted): main form shows Anpassad: [name] for
  the applied named personal instruction; append (ändrad) when the
  applied text differs from the stored record at Klar. Do not send
  the name to the server or change applied state before Klar.
  Maintainer confirmed full pytest and practical GUI checks for 14D.2,
  committed/pushed at `569abf1380ef616579c8f9f7d9c6285fffaf682d`.
  Exact individual test counts and Word/iframe observations were not
  supplied. Version remained 1.2.5 through 14D.2.
- [x] **14E – Verification, documentation and release (candidate prepared).** Full local pytest,
  dependency-free GUI regressions (selection, editor apply/cancel/reset,
  save/delete, conflicting imports, failure recovery, locks and storage)
  and actual dev CI/deployment. Use frozen inputs and mock model responses
  to prove server composition, exact source guards, proposed/actual
  rendering, both Word output modes and unchanged global policy across
  built-in/custom/legacy requests and all five editing-level bands,
  including boundary/exact-value cases. Separately compare old IAF baseline,
  IAF-standard and pilot on 3–5 varied non-sensitive real documents
  (same model, levels, settings; repeat live model comparisons because
  output is stochastic). Review meaning/precision, protected terms,
  useful/missed/incorrect changes, output formatting and motivations,
  coverage, cost/latency/chunking; no quota or measured-quality claim
  from deterministic tests. Keep IAF-standard as default unless separately
  approved. Record exact observed results and limits; update README,
  IMPLEMENTATION_NOTES, BACKLOG and VERSION (candidate 1.2.6) only when
  accepted; verify health/config, version, GUI and actual Word documents
  in dev before closure. Prod promotion is a separate decision.
  Implementation: VERSION 1.2.6; added a frozen release matrix with
  eight prompt paths, 16 levels (including legacy None, all band
  boundaries and interior values) and both Word modes, 256 real
  mock-response pipeline cases with global review. Assert exact system
  prompts, unchanged 1.2.5 global policy digest/input, local accepted and
  rendered counts, protected/ambiguous source text, comments, both Word
  projections, and metadata. No runtime application, policy, workflow,
  or retention changes in 14E other than VERSION. The voluntary
  `scripts/compare_prompt_variants.py` defaults to an offline dry run;
  explicit confirmed live execution compares the frozen 1.2.5 prompt
  with the two current standards on the same current pipeline. It
  records hashes, run settings, results, counts, coverage, usage and
  elapsed time; it does not judge quality automatically. See README.
  Local full pytest and practical verification of the candidate,
  paired live quality comparison, exact dev CI/deployment and actual
  dev health/config/GUI/Word checks remain open release gates.
  Keep feature/prompt-variants until dev acceptance; do not promote
  prod without a separate decision.

**Adaptation decisions for the two communicator documents (approved direction,
final wording to be reviewed in 14A–B).**

- The language document emphasizes recipients' needs, natural varied sentence
  length, cohesion, active verbs, supported explanations of specialist
  terms/abbreviations, precise and consistent concepts, audience-adapted
  address and explicit quality review. This can differ from IAF-standard's
  general preference for avoiding direct address and using "vi", as well
  as its broad abbreviation expansion and other stylistic preferences.
  Do not invent meanings, facts or terminology; retain binding IAF and
  legal/semantic safeguards in the common layer.
- Both prompts were written for text generation; adapt to proposing precise
  anchored local corrections in an existing DOCX. Do not move/restructure
  paragraphs or sections, introduce unsupported explanations, force
  stylistic rewrites, or turn the response into a fresh continuous text.
  The slider controls the threshold/extent of useful local interventions,
  not the number of suggestions. Preserve "old"/"new"/"motivation",
  associated ids and JSON-only output (including assessment contract).
- Format document: preserve existing Word styles, headings, lists,
  emphasis, typography, line breaks and layout unless an already
  supported safe text correction requires the change; no automatic
  conversion of heading styles, new visual emphasis, decorative symbols,
  Markdown/formatted-text wrappers, arbitrary blank lines or structural
  reformatting. The request to omit introductory/concluding commentary
  applies to extraneous model prose, not required motivations or global
  findings. Do not remove existing emphasis, symbols or lists to enforce
  the format document.
- Document-level disposition, heading hierarchy and repetitions belong
  to global review. Leave `global_prompt_policy.md` and its comment-only
  categories, checkbox/default and failure contract unchanged in 14.
  Evaluate optional global policy variants later only with concrete
  need and separate approval.

**Patch 15 — Coordinate local corrections and global findings (G3.3b).**

- [ ] **15A – Investigate and reproduce.** Use frozen local proposals and
  global findings (test run bd418a41 if the matching artifacts are available,
  otherwise a representative synthetic DOCX). Trace validation, planning,
  actual render outcomes, comment anchoring and diagnostics in both result
  modes. Establish deterministic positive and negative baselines without
  model calls or production changes.
- [ ] **15B – Conservative cross-layer deduplication.** Suppress a global
  spelling/wording `error` only when the exact, uniquely resolved erroneous
  source span in the same element is demonstrably corrected in the actual
  rendered local result. An accepted or planned proposal, overlapping span,
  absent quote alone or approximate string match is not proof. Verify the
  actual relevant replacement and retain the global finding on ambiguity,
  failed/skipped or only partly successful rendering, or insufficient
  evidence. Keep independent and document-level findings; do not weaken
  anchors, quality guards, legal-reference protection or Word integrity.
  No additional model call or change to editing-level policy.
- [ ] **15C – Regression and practical review.** Cover successfully applied,
  rejected, planning-skipped, render-failed and ambiguous local changes;
  partial/independent changes, multiple equal quotes in one or different
  elements, both result modes, and genuine unrelated global findings. Check
  final comments, rendering outcomes and counts agree; record only proven
  suppression with stable reason `already_fixed_locally` in global findings
  diagnostics, without expanding ordinary logs. Confirm improvements and
  retained safety-net comments in Word with a non-sensitive test document.
- [ ] **15D – Release documentation and version.** Decide release scope
  based on 15A–C evidence, update documentation and VERSION (decide
  the next release number at that point), run full local tests and verify actual dev CI/deployment, health,
  version, GUI and Word before closing. Prod is a separate decision.
  If safe proof cannot be established, retain comments rather than guess.

**Patch 16 — Word content controls and template boundaries.**

- [ ] Inventory real template examples and synthetic body/nested content
  controls (`w:sdt`), distinguishing editable authored content from generated,
  locked, placeholder or protected content. Explicitly decide treatment of
  unfilled placeholders and protected ranges before changing extraction.
- [ ] Design stable element identifiers without shifting existing ids.
  Add only demonstrated safe extraction/rendering/comment-anchor support;
  align local/global review and LIX scope, both output modes and protection
  boundaries. Do not silently flatten or edit control wrappers, generated
  content, fields, locked content or template mechanisms. Unsupported or
  ambiguous cases remain untouched.
- [ ] Regress genuine editable text, tables, nested/locked/placeholder controls,
  protection, existing IDs, accept/reject restoration and Word compatibility;
  split implementation and release patches after the inventory. See Known
  issues and the template-elements item.

**Patch 17 — Remaining targeted GUI usability (after 14–16).**

- [ ] Remember explicitly chosen non-sensitive preferences, validating them
  against current configuration; preserve security defaults. No expansion
  of API-key or document persistence.
- [ ] Improve selected-document information and early empty/size/type checks;
  server validation remains authoritative.
- Review remaining GUI scope after 14D; named instructions and versioned
  import/export have moved to that earlier cycle.
- [ ] Add targeted GUI regressions and practical evaluation before release.
  Reassess scope after pilot feedback rather than porting sister-service
  functionality indiscriminately.

**Parallel pilot and future production decisions.** Use 3–5 varied, non-sensitive
real-world reports (including tables/footnotes where relevant). Record useful
and incorrect suggestions, preservation of meaning and document structure,
missed clear errors, redundant/global comments, user acceptance, runtime
and model cost. The 85–90% linguistic usefulness target remains aspirational,
not a measured quality score. Frozen replay isolates deterministic technical
changes; repeat live model comparisons because outputs vary. Version 1.2.5
is already accepted in both dev and prod; future versions are promoted
only after the maintainer explicitly approves.
Defer G3.4 direct global changes, map-reduce, new global categories,
multi-language support and speculative guard/calibration work until justified
by concrete pilot results.

The stability and failure-reporting cycles were informed by comparison with the
sister service JBGtranscription (Transkriberingshjälpen). Keep the two
codebases, application identities, deployment settings and document
pipelines separate. Develop and test each patch on a feature branch;
production promotion is a separate decision.

### Patch 9 – Regression testing and release stability

**Status:** implementation and local verification of 9A–D complete.
The maintainer's full Windows pytest run after 9D on 2026-12-16 passed
549 tests and 221 subtests; two Linux-only execution tests were skipped.
Both Linux shell tests also passed in the offline development environment.
The complete isolated suite is now the required local-start and CI gate;
`unittest discover` alone is not sufficient. See IMPLEMENTATION_NOTES.md
for evidence and limitations.

- [x] **9A – Isolate regression tests from real runtime data** (`e78f822`).
  Web-app tests, including actual retention/cleanup, use disposable
  uploads/results/logs, isolated jobs and scoped environment overrides.
  Unmocked model calls are blocked. Tests restore state and close file
  handles even on failure. The maintainer verified the full pytest suite.
- [x] **9B – Fail-closed local startup** (`28cdd7b`).
  The tracked PowerShell template retains the app, configured paths, port
  and venv. Fast-forward-only pull, venv creation, dependency installation,
  full pytest and Uvicorn use checked native exit codes. A failure prevents
  subsequent commands, and the caller's working directory is restored.
  Existing local scripts remain ignored and are migrated without
  overwriting personal configuration. Full pytest and actual local
  startup were verified by the maintainer.
- [x] **9C – Mandatory tests and commit-based Azure packaging** (`f5a92f2`).
  Both workflows require tests in a fresh Python 3.13 venv before a
  successful build can deploy. Archive exactly the tested Git commit plus
  fresh build metadata, excluding untracked and known forbidden local
  paths. Deploy from a separate isolated directory. Preserve identity,
  secret references and app/slot settings; do not run tests in Azure
  startup. Full pytest and offline archive/workflow tests passed.
- [x] **9D – Selective GitHub Actions upgrades and release regression tests**
  (`a799fae`). Verified runner compatibility (2.338.2 and successful
  sister-service runs); use checkout v5, setup-python v6, upload-artifact
  v6 and download-artifact v7. Keep Azure managed identity/login v2 and
  webapps-deploy v3; no application Node toolchain. Parsed workflow,
  Windows startup, archive and Linux shell regressions cover positive
  and negative paths. SHA-256 and ZIP checks stop a missing, invalid or
  substituted artifact before Azure login. The 9D Windows pytest and
  offline Linux results are recorded above; actual CI verification
  passed after the 9E.1 runner-harness correction below.
- [x] **9E – Release documentation and VERSION 1.2.2.**
  Update README, IMPLEMENTATION_NOTES and this status; prepare the
  version-only release with no application, test or workflow changes.
- [x] **9E.1 – Linux runner test-harness compatibility** (`82edddc`).
  The first dev run failed because the workflow test launcher did not
  produce its command log. The runner's Python toolchain sets
  LD_LIBRARY_PATH, which the fixture previously discarded; a local
  shared-library launcher reproduced all ten subtest failures. Preserve
  only the toolchain search paths, use a test-owned child of RUNNER_TEMP
  when available, and report the original launcher error on failure.
  Keep all build, regression, archive, hash and deployment gates intact.
  The corrected full suite passed on Windows and the actual runner.
- [x] **9E – Technical dev release acceptance.** The corrected deploy
  for commit `82edddc` ran 552 tests and 234 subtests successfully
  (one Windows-specific skip), packaged 113 tracked files plus fresh
  build metadata, passed the SHA-256/ZIP checks, authenticated with
  managed identity and deployed to the dev slot.
- Historical practical dev smoke-test details for 1.2.2 were not separately
  recorded. Superseded as the current release gate by later dev releases;
  do not infer missing observations. Production promotion is separate.

Sister-service references (do not copy application-specific changes verbatim):
- [Local start gate and test isolation (15 Dec)](https://github.com/slimebob1975/JBGtranscription/commit/71d0424344ee607c335331e6aa56d565a846c376).
- [Deployment test gate and Git-tracked release archive (15 Dec)](https://github.com/slimebob1975/JBGtranscription/commit/5b03570334c9ab3e4408364f29c26cda29519bcf).
- [Actions upgrades and release-automation tests (15 Dec)](https://github.com/slimebob1975/JBGtranscription/commit/1303f71385f2f89f9c97f1df6dcb8612a37d9bf0).

### Patch 10 – Safe model preflight and honest failure reporting

**Status:** implementation and maintainer verification of 10A–D/10D.1
complete. Release 1.2.3 was delivered by 10E and dependency fix 10E.1.
The cycle distinguishes model-access and runtime failures from genuinely
empty proposal lists and successful technical delivery, while preserving
the local/global document-integrity checks.

- [x] **10A – Safe upload preflight** (`4344324`, maintainer tested and pushed). Validate file/request settings and check the API key and selected model at upload before
  persisting the upload in the service runtime directories or creating a job. Use a short,
  bounded metadata-only check, no inference, no document or prompt text sent during preflight,
  and no retry loop. Explain that a successful metadata check does not guarantee inference
  permission, remaining quota or successful later calls (restricted keys may lack
  model-metadata access). Frozen offline replays must not acquire an API dependency.
- [x] **10B – Safe runtime failure contract** (`50fd33e`, maintainer tested in pytest and GUI, pushed). Classify failures using stable application-owned codes and safe Swedish messages:
  missing key (local validation), rejected key (401), model/access errors (403/404), exhausted
  quota versus temporary rate limit (429), connection/timeout, transient 5xx and other
  rejected or unexpected requests. Do not pass raw upstream exceptions, keys or sensitive
  request/document data to the browser or ordinary logs/diagnostics; apply the same safe error
  contract across status, upload, run summaries and reports. Retain safe technical context
  such as phase, error class/code and counts.
  Implemented in 10B: shared fixed-code catalogue (10A upload contract
  unchanged), structured local/global failures, sanitized progress, status,
  reports and error logs, and invalid/empty/refused/truncated response
  detection. The interim 10B rule blocked publication on a local failure;
  10C supersedes it with explicitly labelled partial results. A failed
  result write or publication remains a failed job. Maintainer pytest
  and GUI verification passed.
- [x] **10C – Honest review completion and scheduling** (`c10f117`, maintainer tested in pytest and GUI, pushed). Adapt permanent-error handling to the parallel local chunks and optional global review.
  Stop scheduling unnecessary work after authentication, model-access or quota failures and
  avoid repeatedly retrying permanent failures; explicitly handle already in-flight requests.
  Preserve appropriate bounded retries for transient errors rather than copying the sister
  service's retry policy blindly. Preserve successful independent results and distinguish
  complete success, explicitly reported partial review, and failed jobs; an entirely failed
  local review must not be reported as a successful review with zero proposals. The optional
  global review must still not discard a successful local result. No changes to quality guards
  or anchor safety.
  Implemented in 10C: per-job shared stop signal across local and global,
  bounded rolling local futures, application-owned transient retries and
  explicit completed/failed/skipped coverage. Successful partial review
  results are published only with an explicit partial outcome and mandatory
  Word notice; all-failed nonempty local reviews and publication failures
  yield no download. Detailed user-facing reasons and coverage remain for
  10D. Maintainer pytest and GUI verification passed.
- [x] **10D – Visible review outcomes and regression tests** (`2e6861b`, includes 10D.1). Show the safe reason and review completeness in the GUI, `_run_summary.json` and "Om
  klarspråkningen" when included. Preserve successful partial results only when their
  limitations are made explicit; a result-write failure is a failed job. Test
  missing/invalid/restricted keys, model access, quota, transient failures, parallel
  scheduling, partial results, all-failed versus genuine zero-proposal runs, failed
  downloads/status and absence of sensitive content using mocked clients. Reuse frozen
  proposals where relevant.
  Implemented in 10D: a shared sanitized review_details projection in the
  terminal status response, diagnostic summary and Word notice/report.
  Local/global coverage and deduplicated safe failure reasons are shown
  independently of proposal counts. An expiring result companion preserves
  the sanitized details across in-memory job loss; missing or corrupt
  metadata cannot change complete/partial outcome or enable downloads.
  Existing retention and rendering guards are preserved. Maintainer pytest
  and GUI verification passed for 10D. Follow-up 10D.1 replaces the
  always-visible details panel with a modal only for incomplete/failed
  reviews or failed downloads; normal success remains compact.
  The maintainer verified the follow-up and opened the modal using
  simulated details in the browser; 10D and 10D.1 were committed together
  and pushed as `2e6861b`.
- [x] **10E – Release documentation and VERSION 1.2.3 (prepared).**
  Update the version, release notes, verification record and dev acceptance
  checklist. No application, test, dependency, startup or workflow changes.
- [x] **10E – Local release gate.** Maintainer reported full pytest passing
  and committed/pushed the release, then merged to dev at `72b711d`.
- [x] **10E.1 – Declare the direct HTTPX test dependency (prepared).**
  [Dev run 50022727592](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50022727592)
  installed OpenAI 3.72.0 and its HTTPX2 dependency, but not HTTPX;
  three new test modules failed collection. CI correctly blocked packaging
  and deployment. Declare HTTPX explicitly; keep the full test gate,
  workflow/authentication and VERSION unchanged.
- [x] **10E.1 – Clean-environment gate.** Maintainer reported full pytest
  passing in a fresh Windows venv (the application script also completed
  dependency installation and pip check). Committed and pushed to dev at
  `f83131a`. Detailed local test/skip counts and fresh package versions
  were not provided.
- [x] **10E – Technical dev release acceptance.**
  [Dev run 50024962460](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50024962460)
  succeeded for `f83131a5be07677c93766ec4ed693cf0faa7d06c`:
  598 passed, 1 skipped (consistent with the Windows-only test; reason not
  printed), 330 subtests passed. The archive contained 121 tracked files
  plus build_info.json; artifact download, ZIP/SHA-256 check, Azure Login
  with system-assigned managed identity and OneDeploy to the dev slot
  succeeded. The earlier failed run never deployed 1.2.3.
- Historical practical dev smoke-test details for 1.2.3 were not separately
  recorded; technical dev acceptance passed after 10E.1. Later dev releases
  supersede this checklist as the current release gate.

Sister-service references: [model/key preflight (16 Dec)](https://github.com/slimebob1975/JBGtranscription/commit/3c9c23fa97f0de77f67e805f8f59da4822001968) and [safe error classification and partial results (16 Dec)](https://github.com/slimebob1975/JBGtranscription/commit/6c8dad501e81d431620b3879a0e0b3cc0ecde2c2).

### Patch 11 – Word display of footnote motivation comments

- [x] **11A – Investigate and prepare isolated Word compatibility probes.**
  Microsoft's [commentReference implementation note](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/84a35ef3-9c12-4b59-ab4c-4a88f520d06c)
  and [commentRangeStart implementation note](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/64b95366-980f-4c75-9519-b745345ded9a)
  document that Word ignores these markers in footnotes despite OOXML allowing them.
  The synthetic probe uses the production planner/track renderer, demonstrates complete
  XML anchors in the current output, and compares two experimental body anchors
  with identical text revisions. No production code or VERSION change.
- [x] **11A – Maintainer choice of Word compatibility candidate.** The maintainer
  reported the probes looked good, preferred the precise footnote-reference anchor,
  and accepted the referencing-paragraph fallback when needed. 11A was committed
  and pushed as `3a6643d`. Exact Word build and detailed save/reopen and independent
  accept/reject observations still belong in the 11C verification record.
- [x] **11B – Safe visible motivation placement (prepared).** Resolve the correct,
  unique stable note definition, applied revision endpoints and main-document
  reference in the edited package. Prefer an unchanged standalone reference run.
  Use whole-paragraph fallback only for an ordinary text/marker mixed run in an
  otherwise simple paragraph with exactly one footnote reference. Label each
  comment as a footnote motivation with the proposal's before/after text, not the
  internal ID as a displayed number. Ambiguous, unsupported, revised, hidden or
  protected reference hosts skip the comment while retaining the applied text edit.
  Preserve source runs, existing comments, note numbering and revision semantics.
  No planner, tracked-change or simple-markup changes and no VERSION increment.
- [x] **11B – Maintainer approval and commit.** After the local test and Word
  instructions, the maintainer reported that the result looked good and approved
  commit/push (`155fd3f`). Exact pytest counts/skip reasons, the Word build and
  individual manual observations were not reported; record them at the release
  gate rather than inferring them from the approval.
- [x] **11C – Frozen proposal comparison and VERSION 1.2.4 (prepared).**
  Identical 11A/11B inputs in both tracked modes: the four-proposal report replay,
  seven-proposal synthetic guard replay and two synthetic footnote probes (three
  and four proposals) retained every text-edit outcome. Five footnote motivations
  per mode moved to the main document in the two new probes. Twelve frozen
  word-level cases were also identical. No model calls, no weakened guards or
  scope expansion. The historical 55-proposal list was not replayed for 11C.
  See IMPLEMENTATION_NOTES for comparison scope and limitations. Only documentation
  and VERSION change in 11C.
- [x] **11C – Local release gate (maintainer approval).** The application
  script reported full pytest passing and VERSION 1.2.4; its frozen word-level
  comparison must also succeed before pytest. The maintainer previously approved
  the practical 11B Word results. Exact local test counts/skip reasons, Word
  build and individual manual observations (including independent accept/reject
  and save/reopen) were not supplied; do not infer those details.
- [x] **11C – Technical dev release acceptance.** `c18e50c` was merged into
  dev at `3bfa82924c4afeb7d53200c92b243162086b8568`. The successful
  [Actions run 50049849753](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50049849753)
  reported 619 passed, 1 skipped and 360 subtests passed. The archive contained
  125 tracked files plus build_info.json; download, digest/ZIP verification,
  managed-identity login and OneDeploy to the dev slot succeeded. The individual
  Linux skip reason was not printed. The Azure Login v2 Node warning remains.
- [x] **11C – Practical dev acceptance (maintainer report).** The maintainer
  explicitly reported positive tests of the Azure dev version on 2026-12-17.
  This is overall practical approval; detailed health/config, individual Word
  observations and the separate historical 1.2.3 smoke-test record were not
  provided. Keep this distinction in IMPLEMENTATION_NOTES. The feature branch
  can now be cleaned up; production promotion is separate.

### Patch 12 – Azure Login Node 24 maintenance

- [x] **12 – Workflow maintenance (prepared).** Upgrade both workflow
  definitions from `azure/login@v2` to the immutable release `azure/login@v3.1.0`
  (Node 24) and update the exact action assertion in the workflow regression
  test. Retain all other workflow values, including system-assigned managed
  identity (`auth-type: IDENTITY`), tenant/subscription references, permissions,
  build/test/archive gates and app/slot targets. VERSION remains 1.2.4. The
  prod workflow file is prepared on the feature branch/dev only; do not run
  or push the prod branch as part of this maintenance.
- [x] **12 – Local gate.** Maintainer reported full pytest passing, VERSION
  1.2.4 unchanged. Exact Windows counts/skip reasons were not provided.
- [x] **12 – Dev acceptance.** Merged at `63cf3d6`. Successful Actions run
  50055989779: 619 passed, 1 skipped, 360 subtests passed; archive contained
  125 tracked files plus build_info.json. Verified digest/ZIP, Azure Login
  v3.1.0 at the expected SHA, system-assigned managed identity, and OneDeploy
  to dev; the Node 20 warning was absent. Maintainer reported completion.
  Separate health/config details were not supplied. No prod deployment.

### Patch 13 – Full downloads and safe repeat downloads

- [x] **13 – Retention and GUI decision.** The maintainer approved keeping
  successful and partial result DOCX files and their sanitized review-details
  companion for 24 hours from publication, without immediate deletion after
  successful download. Never extend expiry on access; enforce the time limit
  at delivery even before periodic cleanup. Keep immediate original/diagnostic
  deletion and the one-hour fallback for abandoned originals/diagnostics;
  logs unchanged. No application-level encryption, delivery acknowledgement,
  persistent browser result/ID store or job history. Repeat download is from
  the current page/tab while the result is available, as in the sister service.
- [x] **13A – Full-download integrity (prepared).** Reproduced the 206 range
  bug on synthetic files: a partial byte response deleted the whole server
  file. Reject Range requests without touching result files, require canonical
  UUID4 job IDs before result path resolution, reject unavailable/pending/
  conflicting/failed results and validate the generated ZIP (required parts,
  unique entries, CRC). Only full HTTP 200 DOCX responses carry matching
  review outcome and expected byte count; the GUI checks exact status, type,
  outcome and decoded size before starting the download. Fixed safe errors,
  no-store, delayed object-URL release. Preserve the existing one-shot result
  deletion and one-hour cleanup in 13A. No renderer or model changes.
- [x] **13A – Local gate.** Maintainer reported full pytest passing and
  successful practical GUI testing; pushed at `0d31797` on
  `feature/repeat-downloads`. Exact Windows counts and separate manual
  partial-result test were not reported. The failure-only modal and one-shot
  retention remain in 13A. Merged together in 13D.
- [x] **13B – Result retention and repeat endpoint (prepared).** Stop deletion after
  successful delivery, retain only the result and sanitized companion for
  24 hours from publication (not last access), separate abandoned/pending
  files from completed results, reject expired results even before cleanup.
  Preserve atomic publication and failure cleanup; verify multiple downloads,
  cross-worker/restart behavior, no stale/failed result, no API calls and no
  access-based lifetime extension. Keep all other retention rules unchanged.
  Stamp the staged DOCX immediately before atomic publication; the unchanged
  mtime determines expiry even without in-memory job state. Enforce expiry
  on status and download, and keep pending/orphan artifacts on one-hour
  fallback. Companions follow the authoritative DOCX's deadline.
- [x] **13B – Local gate.** Maintainer reported all checks green after full
  pytest and the requested practical download/re-download check; pushed
  at `6dc390a` on `feature/repeat-downloads`. Exact Windows test counts
  were not provided. Merged together in 13D.
- [x] **13C – Manual download/retry GUI (prepared).** Replace Starta after a completed
  review with Ladda ner igen or Försök ladda ner igen; reuse the current job
  ID/outcome/filename in page memory only. Prevent concurrent attempts,
  preserve partial-result warnings, give an honest expiry/unavailable message;
  no new upload/model call. An authoritative unavailable 404 disables
  the retry button; a transient delivery failure permits retry.
- [x] **13C – Local gate.** Maintainer reported full pytest passing and
  subsequently confirmed successful practical GUI testing. Pushed at
  `792a7b1` on `feature/repeat-downloads`. The prepared offline regression
  included 38 dependency-free GUI cases; exact Windows counts and separate
  observations for the offline retry, partial/expiry cases and Word build
  were not provided. Merged together in 13D.
- [x] **13D – Documentation and VERSION 1.2.5 (prepared).** Close the local
  13A–C history, summarize the fixed-window contract and document the release
  checks. No application, test, dependency, prompt, or workflow changes.
- [x] **13D – Release merged.** Version 1.2.5 merged to dev at
  `fb6e593298074fd4617ac354db51eda4956e2a87`. Maintainer confirmed local
  13A–C tests/GUI before release; a separate 13D Windows pytest count was
  not supplied. The Linux release gate passed.
- [x] **13D – Dev technical and practical acceptance.** [The exact Actions
  run](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50072521538)
  passed 636 tests (one skip, reason not printed) and 396 subtests; 126
  tracked files plus fresh build metadata, SHA-256/ZIP verification, Azure
  Login v3.1.0 via managed identity and OneDeploy to dev passed. No Node 20
  warning observed. Maintainer confirmed the deployed version worked as
  expected. Individual health/config responses, exact Word build, and
  separate offline retry/expiry observations were not provided. Preserve
  these distinctions; do not invent checklist outcomes. Feature branch may
  be retired after maintainer review; prod was unchanged at this stage.
- [x] **13E – Compact edit-level tooltip.** Removed the two identical
  explanatory paragraphs from the tooltip for all five levels, updated
  aria-describedby and the GUI regression, kept the dynamic profile
  description, slider semantics and guards unchanged. Maintainer
  approved local pytest/GUI and deployed dev. Merged at `8170d5d`;
  [dev Actions run 50251325615](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50251325615)
  passed build and deployment.
- [x] **Production promotion and acceptance (2026-12-18).** Fast-forwarded
  prod from 1.1.1 (`7d5ab9e`) to the identical tested dev commit
  `8170d5d74fa0a430aa39391721ef84edf4b8519f` (VERSION 1.2.5).
  [Prod Actions run 50252187734](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50252187734):
  636 passed, one skipped (individual reason not printed), 398 subtests
  passed. Packaged 126 tracked files plus build_info.json, verified ZIP
  digest, Azure managed-identity login and OneDeploy to prod. No observed
  Node 20 deprecation warning. The maintainer reported build/deploy and
  practical prod success. Individual health/config responses, exact Word
  build and separate feature-specific practical observations were not
  reported; do not infer them. Release 1.2.5 closed in both environments.

### Remaining GUI candidates from the sister service (patch 17; scope provisional)

- [ ] Remember non-sensitive user preferences, e.g. model, edit level and output choices,
  validated against the current configuration; do not expand persistence of API keys or
  document contents. Keep security/privacy defaults explicit. Add client-side regression
  coverage where new behavior warrants it.
- Named saved prompt instructions and versioned import/export have moved
  forward to patch 14D; see that cycle for the agreed contract.
- [ ] Clearer selected-document information and early empty/size/type validation with
  server-side validation remaining authoritative. Consider small GUI regression tests specific
  to Klarspråkshjälpen (not the sister service's audio/presentation tests).

Continue the practical linguistic evaluation in parallel with the stability
work; the measured 8B insertion-rate improvement is not a linguistic-quality
score. Defer speculative changes to language-model calibration and rendering
coverage until there is concrete evidence from users. See the existing pilot
follow-up and global-review roadmap below.

## Known issues and evaluation

### Follow-up after edit-level pilot (patches 1–5b.1)

- [X] Fix the verified footnote anchor-coordinate mismatch (patch 8B). A frozen replay on the same document and 55 accepted proposals confirmed four recovered footnote changes: 46 -> 50 applied (83.6% -> 90.9%), no planning skips and exactly the same five unsafe paragraph spans still rejected. The other 51 per-proposal records were unchanged. No model calls, no weakened anchor or tracked-span checks. See IMPLEMENTATION_NOTES.md.
- [ ] Historical run U (commit `9068f50`, level 70): 94 accepted, 75 applied, 19 failed, including 13 unsafe Word spans. The causes of the remaining six failures are unverified; investigate only if the matching original accepted proposals and run artifacts become available. Do not equate this run with the verified 55-proposal replay or relax the safeguards to increase coverage.
- [X] Add structured per-proposal planning/rendering outcomes (stable element ID, reason, applied/skipped) so every failure can be accounted for, including non-XML-span failures. Keep sensitive text out of production logs.
  - Implemented in `_run_summary.json` as `proposal_outcomes`, indexed in accepted-suggestion order, with stable planning and rendering reason codes in both render modes. `planning_skipped` is separate from the existing rendering-only `failed` count. No guard or rendering rule changed by patch 8A; the diagnostics enabled the verified patch 8B investigation above.
- [ ] Evaluate linguistic usefulness and preservation of meaning on varied real documents in the organization. The working target is roughly 85–90% useful/correct suggestions, not a measured result or a guarantee; technical placement errors are not part of that tolerance. Include missed clear errors and actual user acceptance/rejection.
- [ ] Compare models and latency/token usage on a fixed set of documents if pilot feedback warrants it. Reuse frozen proposals for deterministic backend comparisons; avoid attributing stochastic run differences to code alone.
- [ ] Revisit exact-value calibration only if users find the current five profiles plus exact numeric prompt insufficient. Deferred: separate necessity/improvement-value assessments and deterministic thresholds (former 5c–5d). No quota and no per-proposal extra model call planned.
- [ ] Consider extending independent-correction recovery only for demonstrated recurring cases; keep safety conditions and avoid general speculative splitting.
- [ ] Check LIX simulation versus actual rendered text if users require a measured post-rendering value. Current report explicitly labels the simulation.


- [ ] `self_overlap_or_merge_risk` rejects common word swaps where the new word is the start of the old one, e.g. `detta` -> `det` (found while testing; pre-existing)
- [ ] Decide whether replacing a pronoun with what it refers to should pass the similarity check, e.g. `de` -> `Arbetsförmedlingen` in fact boxes (test run c7c86075). It is a common clarity fix, but the replacement is much longer than the original, so today it is rejected as `low_similarity`
- [ ] Global findings vary considerably between runs of the same document (e.g. a within-section repetition found in two runs and missing in the third); consider a lower temperature for the global call where the model allows it
- [ ] The extractor does not read text inside body-level content controls (`w:sdt`), because it only reads paragraphs and tables directly in the body, so such text is neither reviewed locally nor globally. Generated content in content controls (tables of contents) is already handled as a placeholder (G3.f). Before fixing: check whether the templates put real text (cover fields, standard text) in content controls. The fix needs new element ids (e.g. `sdt_2_p1`) so existing ids do not shift, and support in both renderers and the comment anchoring. Word template elements inside content controls are covered by the template-elements item

## Other planned improvements

### Data handling and retention

- [ ] Confirm deployed file storage (e.g. persistent `/home` on Azure App Service) and real cleanup/expiry behavior. Keep `JBG_KEEP_DEBUG_DATA` off by default; enable only for explicit, limited, authorized dev troubleshooting and restore the default afterward. Do not expand data retention or introduce application encryption in this cycle.

### GUI

- [X] Word-level tracked changes: addressed through token-diff planning and
  safe rendering, rather than a separate post-processing pass or Word Compare
  output mode. Retain lossless text/formatting and accept/reject invariants,
  other authors' changes, unique revision ids and motivation anchors;
  retain safe fallback where word-level rendering is not possible. The
  current GUI default is word-level; the old optional post-processing toggle
  is not a remaining implementation task. See the rendering diagnostics and
  frozen replay notes in this backlog and IMPLEMENTATION_NOTES.md.
- [X] Tracked changes ("Spåra ändringar och infogade kommentarer") is the default result mode in the form and in `/upload/`; the form defaults are pinned by `tests/test_gui_defaults.py`
- [ ] In the long run, possibly make "Spåra ändringar och infogade kommentarer" the only result mode (it is the default since this patch). The GUI could then be simplified from the two radio buttons to two checkboxes: "Spåra ändringar" and "Infogade kommentarer" (the latter maps to the existing `include_motivations` option, today hidden and always on). Before removing simple markup: check whether anyone depends on it, and decide what the comments checkbox means without tracked changes (simple markup has no comments today)
- [X] Show "Inloggad som: …" at the top of the page, like the sister service: `/me` returns the name from Azure App Service authentication (header `X-MS-CLIENT-PRINCIPAL-NAME`, URL-decoded, max 200 characters) and `script.js` shows it under the subtitle. Without a login (e.g. locally) the line reads "Inloggad som: okänd användare", like the sister service; if the call fails, the line stays hidden. Display only: the name is never used for authorization

### Future: multi-language support

- [ ] Support more languages than Swedish through one language profile per language, chosen explicitly (not by translating on the fly). Three layers:
  - Interface: texts in `index.html`, `script.js` and server status messages move to translation files per language, with a language selector
  - Output in the document: comment labels, comment authors, "Om klarspråkningen" and the LIX comment use the same translation files
  - Analysis: policy files per language (`policy/sv/`, `policy/en/`), written from that language's own plain-language guidance, not translated from the Swedish ones; Swedish-specific code rules move to a language-rules module per language (negation words, month names, abbreviations, placeholders such as "ÅÅÅÅ", legal references such as "§"/SFS, "Rubrik" in style names, readability metric: LIX for Swedish, e.g. Flesch reading ease for English)
  - Interface language and document language are separate choices; the document language can be suggested from Word's `w:lang`. For languages without a profile, an on-the-fly fallback ("generic plain-language review") could be offered, clearly marked as lower quality
  - Effort: strings to translation files about one session (and makes the code ready for more languages); language rules about one session; a good policy per language is domain work by someone who knows that language's plain-language practice
  - Start only when a second language is actually needed; English would be the natural first profile

### EPIC: Global (document-level) language improvement layer

Local proposals are single-element `old` -> `new` changes. The optional
global layer is implemented, off by default, and runs alongside local review.
Global findings are currently comment-only. Preserve usable local results
and honest partial/failure reporting under the patch 10 runtime contract.

#### Phase 0 - Foundations

- [X] G0.1 Capture token usage per API call (`prompt_tokens`, `completion_tokens`, reasoning tokens when present) and aggregate per phase (local/global) in a `UsageTracker`
- [X] G0.2 Extend `DocumentStructureExtractor` with `style_id`, `style_name`, `heading_level` (outline level) and `doc_order` (true body order incl. tables) without changing existing `element_id`s
- [X] G0.3 Add a `RunSummary` data object that collects model, usage, counts (raw/validated/accepted/applied/failed suggestions) and metrics, and save it as `<job>_run_summary.json`
- [X] G0.4 Regression tests: existing IDs unchanged, headings detected for both English (`Heading1`) and Swedish (`Rubrik1`) style IDs and for custom styles with `w:outlineLvl`

#### Phase 1 - LIX before/after (deterministic, no LLM)

- [X] G1.1 New module `JBGReadabilityMetrics.py`: LIX = words/sentences + 100 * long words (> 6 letters)/words, plus word, sentence and long-word counts
- [X] G1.2 Compute LIX "before" from the structure JSON only, and LIX "after" from structure JSON + accepted suggestions JSON by applying the anchored `old` -> `new` spans in memory (reuse `ChangePlanner` anchors, skip overlapping conflicts)
- [X] G1.3 Decide and document the text scope: body paragraphs, table cells and textboxes by default; headings, headers/footers and footnotes reported separately or excluded
  - Decision: headings, headers/footers and footnotes are excluded; "after" assumes all accepted suggestions are applied
- [X] G1.6 Reduce prompt tokens: the local review sends only `type`, `element_id` and `text`, plus `footnote_id` for footnotes and `heading_level` for headings (both described in the policy's locked input section); empty elements are not sent, and a part with only empty elements makes no call. The split into calls is unchanged (still measured on the full element data), so each call contains the same text as before. Measured on test run de5618be: document payload 176,603 -> 45,799 characters (-74%), whole local prompt -60%, estimated about 62,000 -> 25,000 prompt tokens per run. Fewer, larger calls could be tried later as a separate experiment
- [X] G1.4 Report LIX for the whole document and per top-level section (depends on G0.2), with the usual interpretation bands (very easy ... very difficult)
- [X] G1.5 Unit tests with hand-calculated Swedish reference texts

#### Phase 2 - GUI option and plumbing

- [X] G2.1 Add an optional checkbox "Granska även dokumentet som helhet (global granskning)" with an information label and tooltip explaining what it does and that it costs more time and tokens
  - Implemented as "Granska dokumentets struktur och upplägg" under the heading "Globala inställningar", unchecked by default; enabled in Phase 3 (first increment: repetitions)
- [X] G2.2 Add a checkbox "Lägg till avsnittet Om klarspråkningen" (default on) with tooltip
- [X] G2.3 Send `global_review` and `include_about_section` via `FormData`; add them as `Form(False)`/`Form(True)` in `main.py`, pass them to `JBGLanguageImprover`, log them, and include both ids in `lockUI()`
  - `global_review` runs the global analyzer (Phase 3)
- [X] G2.4 Show progress messages for the global phase in the status polling
- [X] G2.5 Make LIX optional: checkbox "Beräkna LIX-värde före och efter granskning" under "Övrigt" (default on), sent as `compute_lix`; when on, LIX is saved in the run summary even without the "Om klarspråkningen" section
  - Moved to "Globala inställningar" under the structure checkbox, unchecked by default. "Lägg till ”Om klarspråkningen” sist" is also unchecked by default (GUI and `main.py` defaults)
  - Without the section, LIX is added as a comment on the document title: the first paragraph in the Title style, otherwise the first body paragraph with text (fact boxes and text boxes are skipped)
- [X] G2.6 GUI layout: compact vertical spacing, left-aligned radio buttons and checkboxes, section headings "Globala inställningar" and "Övrigt", prompt label "Anpassa den lokala promptinstruktionen"
  - The form is split into five grey panels (`fieldset` + `legend`, class `settings-panel`, same look as the sister service): "Ladda upp din text", "Inställningar för språkmodellen", "Dokumentinställningar" (renamed from "Globala inställningar"), "Hur ska resultatet se ut?" and "Övrigt". The form's own white card is removed
  - Tooltips reviewed against the service: file (new file, original unchanged), model (used for both reviews), local prompt (includes text boxes, does not affect the document review), structure review (no "kommer senare", text is never changed), LIX ("after" assumes all proposals accepted), simple markup (struck through in red, no comments), tracked changes (with motivating comments), "Om klarspråkningen" (global findings, LIX only if computed)
  - The title, subtitle and "Inloggad som" line are aligned with the left edge of the panels (same width and centering as the form) at any screen width, with the same vertical spacing between them as the sister service (about 18, 16 and 14 px)
  - LIX checkbox label changed to "Beräkna LIX-värde före och efter språkgranskning" for clarity

#### Phase 3 - Global analyzer (LLM)

- [X] G3.1 New policy file `policy/global_prompt_policy.md` with locked/editable sections and a strict JSON output schema for findings: `category`, `severity`, `element_ids`, `quote`, `description`, `proposal`, optional `old`/`new`, optional `proposed_order`
- [X] G3.2 New module `JBGGlobalAnalyzerAI.py` that sends a compact outline (headings, element ids, text) to the model within a token budget
  - First version: one call for documents up to about 60 000 tokens; longer documents are split at top-level headings and analyzed part by part
- [ ] G3.2b Map-reduce for very long documents, so repetitions across parts are found (per-part digests, then a whole-document pass)
- [X] G3.3 Validate findings: all `element_ids` exist, `quote` matches the source text, categories are known; deduplication within the global layer. Cross-layer deduplication remains separate (G3.3b).
- [ ] G3.3b Cross-layer duplicate comments (patch 15). Test run bd418a41 had two "Troligt fel" spelling comments even though the same paragraphs received local corrections ("Störst", "omorganisation"). Preserve the safety-net comment unless the exact relevant local correction demonstrably rendered in the same element; acceptance/planning alone is insufficient. See patch 15A–D for scope, evidence, diagnostics and negative cases. Do not generalize to repetition or semantic/document-level findings without separate evidence and approval.
- [ ] G3.4 Findings that contain a safe single-element `old`/`new` are converted to `SuggestedChange` (tagged `origin=global`) and go through the existing filter/planner/renderer
- [X] G3.5 Save `<job>_global_findings.json` next to the other diagnostic files

Finding categories, to be implemented in this order:

- [X] G3.a Unnecessary repetitions across different parts of the document
  - Tuning 1 (test run 6ea91865): all 6 accepted findings were repetitions between levels of detail (summary, conclusions, chapter overview, detailed results), which is intentional in layered reports. The policy now flags only repetitions at the same level, in both directions. Quotes with "…" are matched fragment by fragment (3 genuine findings had been rejected)
  - Comments start with the category label as a sentence ("Onödig upprepning. …"; next category e.g. "Inkonsekvent påstående. …") and use their own author, "JBG Klarspråkningstjänst (global granskning)", so they can be shown or hidden separately in Word
  - Evaluation (test run b02ce006, with tuning 1 active): 9 findings, 7 of them between different chapters (e.g. summary vs conclusions), i.e. the model does not follow the "same level only" rule in the policy. The findings were judged useful as they are, so no filter is applied in code. If the noise becomes a problem, the deterministic option is to accept a repetition only when all its places are in the same top-level chapter (rejected findings would still be saved with a reason)
- [X] G3.b Inconsistencies (terminology, numbers, dates, names, abbreviations) and factual/logical errors inside the document
  - Category `inconsistency`, comment label "Inkonsekvent påstående. …", same global call as repetitions. The conflicting statement must be quoted in `related_quote` and is verified against the text; the comment shows it ("Jämför med: avsnittet ”X” (”…”)")
  - The policy excludes rounding of the same value, values for different periods/groups/methods, compatible intervals, stylistic variation, and chapter-number references (automatic numbering is not in the text)
  - Factual errors that need knowledge outside the document are not covered
  - Category `error`, comment label "Troligt fel. …": obvious errors in a single place (leftover draft text, placeholders, broken sentences, calculation errors within a paragraph). One place is enough (`MIN_LOCATIONS`); spelling, grammar and wording stay with the local review. Added after test run 7c5dfd4d, where leftover text in a text box ("ha diagranm%") was filed as an inconsistency
- [X] G3.c Section and heading order: logical flow from a whole-document perspective, including heading wording and level
  - Two categories, both comment-only and anchored on a heading (checked in code, `anchor_not_a_heading`): `disposition` ("Förslag om disposition. …": order, content under the wrong chapter, heading level vs content; optional `proposed_order`, verified against the document's real headings) and `heading` ("Förslag om rubrik. …": does the heading describe the section below it; optional example wording in the proposal)
  - Respectful tone and protected standard sections (förord, sammanfattning, inledning, källor, bilagor) are set in the policy; at most 5 findings per category, enforced in code (`MAX_PER_CATEGORY`)
  - A broken transition before a heading is only used as support for a disposition finding, never as a finding of its own
  - Disposition findings must sit on a body section heading (`anchor_not_a_section_heading`), and `proposed_order` may only name such headings. Test run b391e3ac proposed moving the template fact box "IAF:s tillsyn" (a table before the Förord); headings in fact boxes, tables and text boxes are not sections. Heading suggestions may still sit on fact-box headings
  - Whether a claim in a message heading is supported by the text belongs to G3.d
  - Template conventions, without relying on template files, numbering or style names (decided after test runs 2991c745 and cc61bb1e): (A) the cover area — everything before the first section heading in reading order (title, cover boxes, colophon) — never gets a global comment (`cover_material`), and cover elements are dropped from a finding's related places; (B) disposition is only suggested within a chapter: findings anchored on a top-level heading are rejected (`top_level_order`), and `proposed_order` is kept only if all its headings are subsections in the anchor's chapter. Both are in the policy too. Boilerplate in the body without Word markers (e.g. "Vi är IAF") cannot be recognized from a single document
  - Verified in Word (test run de5618be): a heading with two comments (a heading suggestion plus the paragraph below it with a repetition and a conclusion comment) is still easy to read, so no limit per paragraph is needed
- [X] G3.d Erroneous, irrelevant or unsupported (baseless) conclusions, with a reference to what is missing in the text
  - Category `conclusion`, comment label "Slutsats som behöver stöd. …": conclusions that claim more than the results show (sample to all, cause from co-variation, "visar" vs "tyder på"), conclusions without any result behind them, and conclusions that do not answer the stated purpose. A conclusion that contradicts a result stays an inconsistency
  - Comment on the conclusion itself (paragraph, fact box or message heading; one place is enough). The supporting result may be cited in `related_quote`, verified like other quotes ("Jämför med: …"); an unverifiable quote is dropped, not the finding
  - Only support within the document is judged; conclusions backed by a cited source, explicit assessments with stated reasoning, and recommendations are excluded. Respectful wording, at most 5 findings (`MAX_PER_CATEGORY`)
- [X] G3.f Do not comment on automatically generated content: tables of contents, lists of figures or tables, indexes and bibliographies are recognized in three forms (a content control of the gallery type "Table of Contents"/"Bibliographies", a `TOC`/`INDEX`/`BIBLIOGRAPHY` field spanning several paragraphs, or paragraphs in Word's `toc 1-9`/`table of figures`/`index` styles). Each block becomes one placeholder element of type `generated` (e.g. "[Innehållsförteckning, skapas automatiskt]") in its place in the reading order. The global review sees it, so the heading above is not seen as empty, but it can never be part of a finding (`generated_content`); the local review never sees it and LIX does not count it. The policy says not to comment on generated content or on headings that only introduce it. Does not depend on reading the text inside content controls
- [ ] G3.g Irrelevant text: a new global category `irrelevant` for text under a section or heading that is out of context, i.e. does not fit the section it is in and does not serve the document's purpose (e.g. a digression, a leftover passage from another report, details unrelated to the section's topic). Reported as "Irrelevanta textavsnitt" in the "Om klarspråkningen" table; the comment label could be "Irrelevant textavsnitt. …" (or a softer wording such as "Textavsnitt som kanske inte hör hit. …" — to decide). Design points:
  - Boundaries to existing categories: `heading` covers a heading that misdescribes its section as a whole; `disposition` covers content that belongs elsewhere in the document. `irrelevant` is for a passage that does not fit its section and has no better place in the document
  - Anchored on the passage itself (body paragraph, table cell or text box); one place is enough, and the section heading may be given as a related place
  - Same rules as the other categories: respectful wording, quote verified against the text, no comments on the cover area or on generated content, at most 5 findings (`MAX_PER_CATEGORY`)
  - Risk of false positives is high (background, definitions and examples can look off-topic), so the policy should only flag clear cases and the category should be evaluated on several reports before relying on it
- [ ] Ignore Word template elements: content created by Word's template mechanisms, rather than written by the authors, should get no local proposals and no global comments, and should not count in LIX. Recognized from Word markup in the uploaded document itself (no template files, numbering or style names):
  - content controls (`w:sdt`) that show placeholder text (`w:showingPlcHdr`), and locked content controls (`w:lock` with `sdtLocked` or `contentLocked`)
  - building blocks inserted from Word's galleries (`w:docPartObj`/`w:docPartGallery`, e.g. Cover Pages, Text Boxes, Quick Parts); tables of contents, lists of figures and bibliographies are already handled as generated content (G3.f)
  - classic template prompts in `MACROBUTTON` fields (e.g. "[Klicka här och skriv]") and legacy form fields (`w:ffData`)
  - in protected documents (`w:documentProtection`), text outside the editable ranges (`w:permStart`/`w:permEnd`)
  - hidden text is already skipped
  - Needs: reading text inside body-level content controls (see the content-control item under Known issues), with new element ids such as `sdt_2_p1` so existing ids do not shift
  - To decide: whether a content control still showing its placeholder text should be reported once as "Troligt fel" (it must be filled in before publication) or be ignored completely
- [ ] G3.e Further checks (e.g. missing summary, undefined abbreviations at first use, promised content that never appears)

#### Phase 4 - Rendering of global findings

- [X] G4.1 Extend `CommentsRenderer` with paragraph-level anchoring (`commentRangeStart/End` around a whole paragraph) so findings without a text change can be shown as Word comments
- [X] G4.2 Never anchor global comments inside footnotes (see known issue); anchor to the referencing body paragraph instead
  - Findings are anchored at body paragraphs and table cells; text boxes are anchored at their host paragraph; footnotes, headers and footers are not part of the global review

#### Phase 5 - "Om klarspråkningen" section

- [X] G5.1 Append a new section with heading "Om klarspråkningen" at the end of the main body (before the final `w:sectPr`), preceded by a page break, using the document's own heading style (resolve via `styles.xml`, fallback to bold)
- [X] G5.2 Content: date, markup mode, GPT model, number of API calls, tokens sent and received (local/global/total), LIX before and after (with the note that "after" assumes that all proposals are accepted), number of local proposals (validated/accepted/applied), number of global findings per category (only when global review was used), and whether the prompt was customized
- [X] G5.3 Exclude the section from extraction, LIX and review if the output document is processed again (marker via bookmark or custom style)
- [X] G5.4 Tests: section is added once, the document round-trips, tracked mode stays valid in Word
  - Decisions: placed last (after the back cover), inserted as one tracked insertion in tracked mode, unnumbered heading style resolved from the document (Källor/Bilaga heading first), hidden bookmark `_JBG_OmKlarsprakningen`, replaced on a new run
  - The same three rules apply to every document, regardless of template: (1) last in the body, on a new page; (2) one tracked insertion in tracked mode; (3) unnumbered heading, enforced with a direct `numId 0` override even when the style or `numbering.xml` numbers it
  - Regression matrix: IAF-like, plain, numbered heading via style, numbered heading via `numbering.xml`, English references, ends with table, ends with content control, ends with section break, empty document, last paragraph without formatting
  - The global findings line is added in Phase 3
- [X] G5.7 Numbers in tables: "Anrop och tokens" (one column per phase plus total), "Förslag", "Iakttagelser från den globala granskningen" (per category) and "Läsbarhet (LIX)" (whole document and each chapter: before, after, change). Run facts stay as short lines. Tables are tracked row by row, so rejecting the section still restores the original; the extractor skips the section's tables as well as its paragraphs on a rerun
  - Verified in Word (test run de5618be): rejecting the tracked section removes its tables along with the text
- [ ] G5.5 Verify in Word with a real IAF report: heading style, page break after the back cover, and header/footer/background of the new page
- [ ] G5.6 Known limitation: the section inherits the page layout of the document's last Word section (columns, orientation, headers/footers, background). If this is a problem in practice, insert a real section break with a clean single-column layout instead of a page break

#### Phase 6 - Documentation and evaluation

- [X] G6.1 Update README (options, new JSON files, output format, known limitations): rewritten to describe the service as it is now — the five form panels and defaults, the local and global review, the checks with the actual warning codes (the old table listed an `anchor_risk` code that does not exist), LIX, "Om klarspråkningen", output files, configuration, endpoints and tests
- [ ] G6.2 Evaluation set of 3-5 real reports: compare findings, false positives, cost and run time with and without the global layer

## Solved

- [X] Housekeeping for version 1.1.1: removed the unrouted `upload_file_old` from `app/main.py`; G4.4 is done (reordering is only proposed as comments, never applied); G4.3 is obsolete (global findings are comments in both modes)
- [X] Tables with merged cells (test run a969ba4d, table 10 in the first report: column headings spanning two columns, "Program" spanning two rows). The extractor used python-docx `row.cells`, which returns one cell per grid column, while the renderers count the actual XML cells (`w:tc`); every cell after a merged cell was numbered differently, so proposals failed ("No matching paragraph found in table cell") or, with identical texts, could land in the wrong cell. Merged text was also sent to the model, counted in LIX and seen by the global review several times. The extractor now numbers cells by the actual XML cells; a cell continuing a vertical merge is an empty element. In the first report only table 10 changes (42 -> 39 cell paragraphs, 5 duplicated words removed)
- [X] Rendering of local proposals, both modes (shared module `JBGRunEditing`): (1) data loss — when a run contained text, a line break and more text, a proposal in the later part deleted the earlier part and the line break without any tracked change; positions are now computed in the run's full visible text and unchanged parts are kept; (2) proposals reaching into a hyperlink failed ("Could not resolve changed run span", test run c7c86075); the change is now split per container and the link part is changed inside the link, so the new text stays linked; (3) simple markup failed when the old text ended at a manual line break ("Invalid last_local_end", test run b02ce006); (4) kept text with line breaks or tabs is rebuilt with real `w:br`/`w:tab` elements instead of characters in the text. Rejecting all tracked changes restores the original exactly in every case; outputs pass OOXML schema validation
- [X] Proposals may not change legal references: a change that touches "6 c §", "1 kap. 6 §", "6 a–c §§" or an SFS number such as "1997:238" is rejected (`legal_reference_changed`) unless the reference is unchanged afterwards, and so is any change that removes a "§". Checked before the similarity exceptions, so "c" -> "b" in "6 c §" is not accepted as a short word swap
- [X] Version number and GitHub commit under the application title ("Version 1.0.0 · a1b2c3d (dev)", the commit linking to GitHub): the version is in `VERSION`; commit, branch, run number and build time are written to `build_info.json` by `scripts/write_build_info.py` in the build step of both workflows, because the deployed package does not contain `.git`; locally the commit is read from git. `/config` returns the information; it is also saved in the run summary (`app_version`, `app_commit`, `app_environment`) and shown as "Programversion" in "Om klarspråkningen"
- [X] Data handling and retention (previously files were only deleted at the next upload, and logs kept document excerpts for 30 days): the upload and its JSON files are deleted as soon as the run has finished, also after an error; the original one-hour result fallback and deletion on download were superseded by 13B (published result and sanitized companion available for a fixed 24 hours, regardless of repeat downloads); the cleanup runs every 10 minutes through the app's lifespan, not only at the next upload; finished jobs are pruned from memory after 1 hour (unfinished after 24 hours); the logs show text lengths instead of document text (`JBGDataRetention.loggable_text`) for rejected and unsafe proposals, malformed model output and rendering mismatches. `JBG_KEEP_DEBUG_DATA=1` keeps uploads, JSON files and text in the logs for troubleshooting. Documented in the README
- [X] Fixes after test run c7c86075 (the first report): (1) removing a final period or colon from a heading passes the similarity check, as the policy requires ("Rubriker får aldrig avslutas med punkt"), when the heading contains that mark only once — 5 proposals recovered; (2) heading detection finds "Rubrik N"/"Heading N" anywhere in a style name, so styles such as "IAF Rubrik 3 numrerad" without an outline level are recognized (10 headings in that report; the other test report is unaffected); (3) unfilled placeholders (XX, ÅÅÅÅ, DD, 20xx, [text in brackets], TODO, "Börja skriva här") may be reported as "Troligt fel" also in the cover area, since a placeholder is never a template convention — "Utgiven: Månad ÅÅÅÅ" and "Katrineholm den DD månad ÅÅÅÅ" are now reported; (4) a repetition whose places are all headings is rejected in code (`repetition_of_headings`), e.g. the same lead-in in several fact boxes
- [X] Legitimate rewrites rejected as `low_similarity` (test runs 93dbc428, 2991c745). The similarity rules compare characters, not meaning, so two narrow exceptions now apply to both of them (general and footnote/text box): (1) the same date in another form, e.g. `2024-09-24` -> `den 24 september 2024`, with nothing else changed; (2) short word swaps of 1–3 letter-only words with a reasonable length ratio, e.g. `rättslig grund` -> `lagstöd`, `skedde` -> `gjordes`, unless the swap adds or removes a negation (inte, ej, aldrig, ingen …). Re-validating all 30 `low_similarity` rejections from 12 test runs: 3 good proposals recovered (including a comma removal from the previous fix); the 8 still rejected are garbled minus signs, word deletions and colon edits
- [X] The garbled-text check rejected correct Swedish (test run 2991c745): new texts containing "IAF:s" were rejected as `corrupted_new_text` because of the letter–punctuation–letter pattern. Valid forms are now set aside before the check: genitive after an abbreviation (IAF:s, ST:s), dotted abbreviations followed by a space or punctuation (t.ex., bl.a., fr.o.m.), and web and e-mail addresses. The vowel guess (e.g. "skrift" flagged) is removed. Garbled text such as "kontrollernaVisar", "ut.Nästa" or "re,sultat" is still rejected
- [X] Removing a comma (`,` -> nothing) or changing it to a semicolon was rejected as `low_similarity`; pure punctuation edits on commas and semicolons now pass the similarity check. Other one-character replacements (e.g. a minus sign replaced by a space) are still rejected
- [X] Good local proposals were lost by span trimming and the truncation check (test runs ba144f3d and 2cfb505b). Trimming now never cuts inside a word on either the `old` or the `new` side (dots inside abbreviations count as part of the word), and a fragment is detected by where the span lies in the element text instead of by guessing from word length, vowels or punctuation. Now accepted: `bl.a.` -> `bland annat`, `t.ex.` -> `till exempel`, `ha diagranm%` -> `har diagram`, `IAF` -> `Inspektionen för arbetslöshetsförsäkringen (IAF)`, and comma insertions after short words such as `dock` -> `dock,` (all previously rejected). Proposals that only add whitespace are ignored. Real fragments (e.g. `.a.` or `ex.` inside an abbreviation, new text glued onto a neighbouring word) are still rejected
- [X] Model calls run in parallel: the local review sends at most 4 calls at a time (`JBG_MAX_PARALLEL_MODEL_CALLS`, default 4, 1 = in sequence), and the global review starts right after extraction and runs alongside them. Only the calls run in threads; answers are parsed and validated in chunk order, so proposals come out in the same order as before. Progress shows finished calls ("Klar med 3 av 7 anrop."). Originally a failing call did not stop the others; patch 10C superseded this with classified retry/stop scheduling for permanent/shared failures while preserving usable completed work. In test run 2cfb505b the 7 local calls took 4 min 31 s in sequence
- [X] Local proposals were lost in paragraphs with other authors' pending tracked insertions ("Anchor text mismatch"): body and table-cell paragraphs now use the same text model as the renderers (text in `w:ins` included, `w:del` excluded). Existing comments and tracked changes from other authors are kept in both modes
- [X] Fully hidden paragraphs (e.g. the template note "Ta ej bort denna avsnittsbrytning!!") are left out of the review and LIX; hidden is resolved as in Word (direct formatting, character style, paragraph style, document defaults). Ids of other paragraphs are unchanged; partly hidden paragraphs are kept as they are. Applies to body paragraphs, table cells and text boxes. Excluded ids are listed in the structure JSON under `excluded`
- [X] The local review ran twice when the model returned zero suggestions (`save_as_json` re-ran the whole review), doubling time and token cost
- [X] GUI: the form is unlocked when a run finishes or fails (later reverted, see below)
- [X] GUI: the form stays locked after a run finishes or fails; a new run requires reloading the page (consistent with the footer hint about Ctrl-Shift-R)
- [X] `TrackedChangesRenderer` numbers new revisions from the highest revision id already in the document (shared helper `JBGRevisionIds.max_revision_id`, also used by the "Om klarspråkningen" section), so they cannot collide with tracked changes in the original
- [X] No fixed 5 s pause between API calls: originally SDK retries replaced it, saving about 5 s per extra call. Patch 10C superseded SDK retries with application-owned bounded retry scheduling and classification; see the patch 10 runtime contract
- [X] `CommentsRenderer` can anchor a comment to a whole paragraph (`add_paragraph_comment`), not only to tracked revisions (G4.1)
- [X] "Om klarspråkningen": cached prompt tokens are shown ("varav N återanvända (lägre kostnad)") so the cost is not overestimated
- [X] LIX: manual line breaks inside a sentence are no longer counted as sentence boundaries
- [X] LIX: sections start only at body headings; headings in tables/textboxes, captions and empty chapters no longer create sections
- [X] LIX: `lix_delta` is computed from the rounded values so it matches the displayed before/after values
- [X] Capture token usage per API call (`UsageTracker`) and report it in `<job>_run_summary.json`
- [X] Add heading/style metadata and true document order (`doc_order`) to the structure JSON without changing `element_id`s
- [X] Resolve and render headers/footers through their real OOXML relationship targets
- [X] Add regression coverage for shared section stories, variants, fields, markup and tracked changes
