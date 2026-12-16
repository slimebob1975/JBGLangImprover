# Header/footer, table and safety-filter implementation notes

This change completes the first modernization step agreed for JBGLangImprover.

## What changed

- Header and footer parts are resolved through `word/_rels/document.xml.rels`.
- Each physical story part is extracted once, even when inherited/shared by several sections.
- Default, first-page and even-page references are tracked independently.
- Every extracted story paragraph receives its actual `part_name` and an exact `container_path`.
- `ChangeTarget` carries the container path into rendering.
- A dedicated `HeaderFooterPartAdapter` locates the target paragraph in any safe Word XML part and verifies its OOXML root type.
- Simple markup and tracked changes now render header/footer plans.
- Motivation comments can anchor to tracked changes in header/footer parts.
- Nested textbox paragraphs no longer leak their runs into an enclosing paragraph model.
- Each paragraph in a table cell is extracted as its own element, using the ID
  `table_T_cell_R_C_pP`, so a suggestion cannot span OOXML paragraph boundaries.
- Renderers locate the exact table-cell paragraph while retaining compatibility
  with the legacy `table_T_cell_R_C` ID for the first paragraph.
- `spelling_degradation` is limited to probable loss of one or two internal
  characters in a single word. Phrase rewrites, terminology changes and suffix
  changes are no longer rejected by this heuristic.
- Textboxes are indexed from their containing `w:drawing` elements rather than
  from every `w:txbxContent`, because Word may keep duplicate fallback copies.
- Each textbox paragraph uses `textbox_N_pP`; saved legacy `textbox_N` and
  `table_T_cell_R_C` suggestions resolve to the first paragraph.
- Multi-run tracked changes calculate offsets across all visible run children,
  including tabs and manual line breaks.
- Long-text similarity disables `SequenceMatcher`'s character-inappropriate
  `autojunk` heuristic.

## Regression coverage

Run from the repository root:

```bash
python -m unittest discover -s tests -v
```

The tests create temporary Word files and cover:

- a relationship target moved to `word/storyParts/customHeader.xml`
- inherited/shared stories across two sections
- default, first-page and even-page headers
- a paragraph inside a header table
- preservation of a PAGE field
- simple markup, tracked changes and comments in headers/footers
- reopening generated packages with `python-docx`
- extraction and rendering of the second paragraph in a table cell
- legacy table-cell ID compatibility
- accepted real-world plain-language rewrites and rejected typo-like deletions
- textbox drawing order, multiple textbox paragraphs and legacy IDs
- tracked changes ending at a manual line break
- long-text similarity without false `low_similarity` rejection

## Real-document verification

The supplied Testrapport fixture and its 77 saved suggestions were replayed
through extraction, planning and tracked-change rendering. All 77 plans were
applied, and the resulting package reopened successfully with `python-docx`.

## Remaining manual verification

The generated packages pass the automated structural and round-trip checks. Before production deployment, open representative output documents in the supported Microsoft Word versions and verify visual layout, tracked-change review and comment presentation. The test suite does not automate Microsoft Word itself.

## Local edit-level pilot (patches 1–6, November 2026)

- `JBGEditLevel` is the shared source of level boundaries, default 70 and profile descriptions. The GUI fetches the config; the API validates the optional integer. Exact level and cumulative profile criteria affect only the local prompt. Legacy omitted levels do not append the profile instruction.
- `JBGModelAssessment` validates advisory metadata; `JBGQualityGuards` rejects selected meaning changes and valid elevated model risk independently of level. Priority is diagnostic, not a deterministic threshold. `JBGIndependentCorrections` handles only narrow, tested cases with verified context; no inherited model assessment for a recovered child.
- Patch 4d preserves visible hard-hyphen positions; patch 5b.1 uses `JBGTextAnchors` for unique spans and coordinate checks across the pipeline. Minimized spans must preserve the original replacement result. Rendering refuses unsafe relocation. These are technical safeguards, not a proof that a model suggestion is correct.
- Pilot run summaries (same report, GPT-5.2, temperature 1.0, all review options enabled): R/10: 44 accepted, 43 applied; S/19: 39 accepted, 33 applied; T/70: 106 accepted, 93 applied; U/70 with anchor patch: 94 accepted, 75 applied. U reported 64 word-level changes, 11 span fallbacks and 13 unsafe spans out of 19 failed insertions. S reported two recovered independent corrections; T one; U none. The broad low/high distinction is supported by these observations; within-profile monotonicity and a linguistic accuracy percentage are not established. Runs are independent model samples, not a frozen-input causal comparison.
- Patch 6 changes only reporting text, documentation and tests. The LIX after-value is explicitly a simulation of eligible accepted suggestions, not a measurement of the rendered document. The Word report distinguishes acceptance by backend checks from successful insertion and explains variation between runs and the scope of the level. No new model call or change to selection/rendering algorithms.
- Before merging: run the full test suite in the project virtual environment and verify representative real Word output, including accept/reject, footnotes, and the report section. Pilot feedback should drive further linguistic calibration rather than adding speculative guards. See BACKLOG.md for deferred items.

## Proposal outcome diagnostics (follow-up to the edit-level pilot)

- The accepted-list index is assigned in `ChangePlanner.build_plans` and
  carried by each plan, so grouped/right-to-left rendering cannot misattribute
  results. Every accepted proposal gets an outcome, including planning skips.
- `ProposalFailure` subclasses the existing `ValueError` and preserves its
  message, with a stable reason code. Both renderers return the code, including
  conflict, anchor, footnote, container and unsafe-span failures. Unknown
  exceptions get a generic code; no raw exception message enters the new
  per-proposal diagnostics or skipped-proposal log entries.
- `RunSummary.proposal_outcomes` and `planning_skipped` are additive, without
  changing the existing counters, data retention, model calls, rendering
  order, or protection of anchors and opaque Word structures.
- Frozen synthetic tests cover different execution order on the same element,
  plan skips, overlapping proposals, stale anchors, cross-paragraph footnotes,
  unsafe footnote-reference runs, generic exceptions and zero proposals.
  Replay run U's saved suggestions and original DOCX in a dev-only diagnostic
  run if they are available; otherwise collect new outcomes on the same
  report and explicitly distinguish the new model sample from run U.

## Footnote anchor coordinates (patch 8B)

- A frozen 8A replay on the same report, distinct from historical run U,
  reported 55 accepted and planned, 46 applied and 9 rendering failures.
  Four footnotes (proposal indices 52–55) failed `anchor_prefix_mismatch`;
  the five paragraph failures were `unsafe_span_run_content`. Comparing the
  source DOCX against the reported digest confirmed the same original.
  Each of the four footnotes had one leading space stripped by extraction.
- Extraction and footnote anchoring now share the exact descendant `w:t`
  and `w:noBreakHyphen` projection in `JBGFootnoteText`. Leading/trailing
  whitespace stays in the source; blank-only notes still do not enter the
  structure and element IDs are unchanged. No synthesized paragraph
  separators, tabs or line breaks are added to the source coordinates.
- `verify_plan_prefix` is unchanged. No retry, relocation, relaxed matching,
  change to quality guards or change to tracked-span safety. The existing
  opaque-run inspection is shared with simple markup specifically for
  footnotes, preventing newly reachable edits from discarding special Word
  elements. It rejects the entire unsafe proposal before rewriting any run.
- Nine regression tests cover untrimmed source, stable IDs, special spacing,
  reference preservation, accept/reject text, right-to-left changes, stale
  or ambiguous anchors, cross-paragraph changes and opaque OOXML in all
  rendering modes. A separate four-proposal synthetic replay on the actual
  report reproduced four prefix failures before the fix and four successful
  insertions afterwards. Accept/reject text projections and special-node
  counts were verified for all footnotes. No model calls were made.
- Next: replay the same 55 accepted suggestions, with the original document,
  mode and comments unchanged. Expect the four footnote anchor failures to
  resolve or reveal another safety reason; keep all five unsafe paragraph
  failures protected. The four-proposal probe is not a replay of the actual
  55 accepted suggestions. Historical run U remains unverified. Manually
  inspect the resulting Word document, especially footnotes and comments.
