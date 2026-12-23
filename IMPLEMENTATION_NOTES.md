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
python -m pytest -q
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

## Release verification: 1.2.1 (patches 8A–8B)

The actual frozen-proposal replay was repeated locally with patch 8B applied
and compared with the patch 8A baseline (`36fafcc`). Both diagnostics have
identical SHA-256 digests for the source DOCX and the accepted suggestion
list, the same word-level tracked mode and motivations enabled, and zero
model calls. The committed 8B files were also checked against the tested
patch (commit `20ed6c7`). The replay ran before the version bump, so both
replay summaries identify version 1.2.0 and the then-current 8A commit.

| Metric | Patch 8A | Patch 8B |
| --- | ---: | ---: |
| Accepted / planned | 55 / 55 | 55 / 55 |
| Planning skips | 0 | 0 |
| Applied | 46 | 50 |
| Rendering failures | 9 | 5 |
| Word-level changes | 35 | 38 |
| Span fallback | 11 | 12 |
| Footnote anchor prefix mismatches | 4 | 0 |
| Unsafe paragraph spans skipped | 5 | 5 |
| Motivation comments reported applied | 46 | 50 |
| Applied share of accepted proposals | 83.6% | 90.9% |

- Only proposal indices 52–55 changed: `footnote_3` (XML id 4),
  `footnote_10` (11), `footnote_12` (13) and `footnote_18` (19) went from
  `anchor_prefix_mismatch` to applied. Three use word-level rendering and
  one uses the existing safe span fallback.
- All remaining 51 per-proposal records are identical, including the five
  `unsafe_span_run_content` rejections (indices 21, 27, 29, 33 and 39).
  The OOXML tag counts are identical: `footnoteReference` occurs in four
  rejected proposals and `lastRenderedPageBreak` in four (overlap possible).
  These are intentional safeguards, not failures to optimize away.
- The 7.3 percentage-point gain is a controlled technical insertion-rate
  result on one frozen proposal list, not a measure of linguistic quality
  or a general success-rate guarantee. Historical run U remains unverified.
- The known Word display issue for motivation comments in footnotes remains
  open. Comment counts describe renderer outcomes, not visual presentation
  in Word. Keep checking representative Word documents before deployment.
- Version 1.2.1 contains the diagnostic and footnote fixes plus documentation.
  No changes to model selection, prompts, quality guards or tracked-span
  safety are introduced by the release documentation/version update.


## Patch 9A – regression test isolation

- All web-app tests, including the default-prompt import, use a test-owned
  temporary working directory before importing or exercising `app.main`.
  Real static/template assets are copied; the service's upload, result and
  log paths and in-memory jobs are overridden only within the test.
- Pytest is the canonical full-suite runner, collecting unittest and pytest
  cases. Its per-test guard disables inherited debug/capture/split flags,
  prevents dotenv loading and unmocked OpenAI clients, and restores the
  environment. Model mocks and deliberate test-local overrides still work.
- Tests close their clients/lifespans and test-owned file loggers before
  deleting temporary directories, including on failure. Rendering test
  scratch directories are cleaned up as well.
- Regression tests exercise actual cleanup/retention, status/download and
  upload against old sentinel files/jobs in a separate disposable runtime;
  they check state restoration, failure teardown, closed log handles and
  collection without importing the app in the repository root.
- No application, retention policy, model, workflow, or version changes.
  The full suite must pass in the project virtual environment before 9B.
- Local verification of 9A: 317 unittest cases passed with the same per-test
  guard; 11 changed edit-level cases also passed when invoked directly.
  The sandbox lacks pytest and the installed project SDK/docx environment,
  so this is not a full-suite result. No runtime directories were created
  during collection or execution in the checkout. The apply script requires
  a successful full pytest run using the project's own virtual environment.

## Patch 9B – fail-closed local startup

- 9A was applied, tested successfully in the project virtual environment
  (reported by the maintainer) and pushed as commit e78f822 before 9B.
- The tracked PowerShell startup template now uses fast-forward-only Git
  pull and an explicit, checked native-command invocation for pull, venv
  creation, pip upgrade, requirements installation, full pytest and Uvicorn.
  Any failed step stops the subsequent steps. A finally block restores the
  caller's working directory; no shell activation or deactivation is needed.
- The same configured venv's Python runs pip, pytest and Uvicorn; there is
  no separate Uvicorn upgrade. The app target, configured port and local
  binding are preserved. No local configuration file is overwritten.
  README describes how to migrate an existing ignored local startup script.
- The release automation tests check command order, the native exit-code
  guard and preserved settings on all platforms. On Windows, an isolated
  local Git remote/checkout, test-only venv and stub Python modules exercise
  actual PowerShell success, fast-forward and divergent/missing-remote
  failures, venv/pip/test/Uvicorn failures and working-directory restoration.
  No real installation, model call, deployment or server start occurs.
- Local verification: 319 unittest cases passed; the Windows-native
  execution test was skipped because PowerShell is unavailable in the
  sandbox. The same offline dependency substitution as 9A was used. Full
  pytest and the new Windows execution test must be verified in the project
  virtual environment before 9C. VERSION remains 1.2.1; deployment and
  application code are unchanged.

## Patch 9C – required tests and commit-based Azure packaging

- The maintainer reported a successful 9B test run and local startup;
  9B was committed and pushed as commit 28cdd7b before this patch.
- Both dev and prod workflows retain their triggers, self-hosted runner,
  Python 3.13, Azure managed identity, secret references and deployment
  targets. The build creates a fresh venv in a unique RUNNER_TEMP directory
  and invokes that Python explicitly for installation, the full isolated
  pytest suite and release packaging. Deploy still depends on build success.
- The shared release packager requires HEAD to match GITHUB_SHA and the
  tracked tree to remain unchanged, creates the archive using git archive,
  adds fresh build_info.json, and checks its member set, commit comment and
  CRC integrity. Untracked data and stale output cannot enter the archive.
  Known local paths accidentally committed to Git cause a build failure;
  this is not a general secret-content scanner. The tracked file set is
  deterministic, not the timestamped metadata bytes.
- Build and deploy use separate unique temporary directories. The deploy
  job downloads and verifies the exact ZIP and passes its explicit path to
  the existing Azure action, rather than extracting into a stale checkout.
  No changes to startup.sh, application code or action versions.
- The archive regression tests cover dev/prod metadata, untracked data,
  dirty or mismatching commits, forbidden tracked paths and stale output.
  Both workflows are checked for test-gate order, separate paths and
  preserved Azure settings. The local offline run passed 328 unittest
  cases; one Windows-specific startup test was skipped. YAML and Bash
  syntax checks passed for both workflows. Full pytest and real GitHub
  Actions/Azure execution require the project environment and dev release.
  No Azure deployment is performed by these tests. VERSION remains 1.2.1.
- In a disposable checkout, the exact workflow shell commands were
  simulated with pip/pytest stubs and the actual packager. Both target
  environments produced all 112 tracked files plus fresh metadata with
  byte-for-byte Git contents; intentionally introduced unrelated local files
  stayed untouched. Simulated pip/pytest failures stopped packaging and
  corrupt download ZIPs failed the pre-deployment check. This was not an
  execution of the GitHub Actions runner or Azure deployment.

## Patch 9D – Actions upgrades and executable release regression tests

- The maintainer reported that the full pytest suite passed after 9C.
  Patch 9C was committed and pushed as f5a92f2 before this patch.
- The dev/prod workflows now use actions/checkout@v5,
  actions/setup-python@v6, actions/upload-artifact@v6 and
  actions/download-artifact@v7, the versions already used by the sister
  service. These Node 24 actions require runner 2.327.1 or later.
  Klarspråkshjälpen's [dev run](https://github.com/slimebob1975/JBGLangImprover/actions/runs/49802533003)
  on 16 Dec 2026 used runner 2.338.2. The sister service's successful
  [dev](https://github.com/slimebob1975/JBGtranscription/actions/runs/49787974624)
  and [prod](https://github.com/slimebob1975/JBGtranscription/actions/runs/49787974038)
  runs on that date used the same host, runner version and four upgraded
  actions. This verifies compatibility evidence, not execution of the
  adapted Klarspråkshjälpen workflows.
- Preserve azure/login@v2 and its IDENTITY authentication, secret
  references, azure/webapps-deploy@v3, triggers, runner label, Python
  version, permissions, environment and deployment targets. Azure Login's
  older Node runtime warning remains a separate compatibility decision;
  no OIDC conversion or application Node.js toolchain is introduced.
- To strengthen the 9C artifact handoff, the build outputs the SHA-256 of
  the completed ZIP. Deploy requires a nonempty ZIP, a valid matching
  build digest and successful unzip integrity verification before Azure
  login. A different but otherwise valid ZIP is rejected. This checks
  artifact identity/integrity; it is not an independent authenticity
  signature. The packager itself is unchanged.
- Replace text-only workflow checks with parsed YAML assertions (PyYAML
  is explicitly listed in requirements.txt). The tests protect the exact
  action versions, ordering, success-only gates, digest handoff and Azure
  settings. The existing PowerShell and archive regression tests remain.
  New Linux shell execution tests run the YAML's Bash steps in isolated
  temporary checkouts with stubbed venv, pip, pytest and artifact transfer
  but real Git, package generation, digest and ZIP verification. Both
  environments cover successful packaging/download, venv/pip/test
  failures, tracked changes during tests, missing/empty/corrupt ZIPs,
  missing/invalid digests and substituted valid ZIPs. No external actions,
  package installation, real service data, model calls or Azure access
  occur in these tests.
- Local offline verification: 330 unittest cases passed; the Windows
  PowerShell execution test was skipped. The same offline dependency
  substitution as 9C was used for the broader suite; the new release
  tests do not require that substitution. Both Linux shell cases passed.
  Full pytest must still pass in the project virtual environment, where
  the two Linux-specific shell tests are intentionally skipped on Windows.
  The adapted workflows must still succeed in GitHub Actions on dev before
  any production rollout. No application or startup changes; VERSION
  remains 1.2.1.


## Patch 9E – release 1.2.2

Prepared on 2026-12-16 after verification of the committed 9D baseline
(`a799fae1c23ae0bcda5860caabc59283eb2cc815`).
This patch changes only BACKLOG.md, README.md, IMPLEMENTATION_NOTES.md
and VERSION (1.2.1 -> 1.2.2). There are no changes to application code,
prompts, model settings, safety guards, rendering, retention, test code,
dependencies, startup or the workflows themselves.

### Verification record for 9A–D

| Patch | Commit | Verification before 9E |
| --- | --- | --- |
| 9A | `e78f822` | Maintainer reported full pytest success; isolated runtime and cleanup tests verified offline. |
| 9B | `28cdd7b` | Maintainer reported full pytest success and successful practical local startup using the adapted personal script. |
| 9C | `f5a92f2` | Maintainer reported full pytest success; offline archive and workflow checks passed. |
| 9D | `a799fae` | Maintainer's Windows pytest run: 549 passed, 2 skipped, 221 subtests passed in 95.32 s; no failures. |

The two 9D skips were exactly the Linux-specific workflow execution
tests (tests/test_workflow_execution.py, build/download verification and
failed-build handling). The Windows-native startup execution test was
not skipped in the reported suite. The offline Linux development run
passed 330 unittest cases, including both new shell tests; it skipped
the Windows-native execution test and used the dependency substitution
described in 9A–D. This is complementary evidence, not a complete Linux
pytest run or a real Actions/Azure deployment.

During application of 9D on Windows, Git flagged CRLF endings on the
two added requirements lines. The maintainer normalized requirements.txt
to LF, reran the full pytest suite and committed the resulting patch.
The committed requirements file matches the intended 9D contents;
PyYAML is an explicit test dependency.

### Release and deployment status

9A–D implementation and local verification are complete. The version
file is now 1.2.2 on the prepared release branch. The same offline
regression run after 9E passed 330 unittest cases, including the version
and both Linux shell tests, with one Windows-native skip. Full pytest
in the project's virtual environment and the merge/deployment to dev
have not yet been performed for 9E. Run the README dev release
acceptance checklist before closing patch 9.

Confirm that the dev workflow actually executes the required test suite,
passes the release ZIP/digest verification and deploys the expected
commit. Verify health, version/build metadata and a functional DOCX smoke
test using the deployed dev service. Record the actual run URL, deployed
SHA and outcome. The 2.338.2 runner evidence and sister-service runs
recorded in 9D support the action upgrades but do not establish that
Klarspråkshjälpen's adapted workflow has deployed successfully. Azure
Login v2's older runtime warning remains a separate compatibility
decision. No production deployment is part of 9E.


## Patch 9E.1 – Linux runner test-harness compatibility (1.2.2)

- The maintainer reported that the 9E Windows suite passed. Version 1.2.2
  was merged to dev as bc3c90e2b982f69df8f8b6ccb559d00ae956a2be.
  [Dev run 49826709717](https://github.com/slimebob1975/JBGLangImprover/actions/runs/49826709717)
  succeeded at checkout, Python setup, venv creation and dependency
  installation but failed the regression gate (550 passed, 1 skipped,
  217 subtests passed, 10 subtest failures). All ten failures came from
  the two Linux workflow execution tests reading a missing
  commands.jsonl fixture log. Packaging/upload were skipped and the
  deploy job was skipped. The previous deployed service was not replaced
  by this run.
- The observed runner environment included LD_LIBRARY_PATH pointing to
  setup-python's Python 3.13.8 library directory. The test harness created
  a deliberately restricted subprocess environment but omitted this
  toolchain path, which can prevent the Python launcher from starting.
  The original assertion hid the underlying shell error by immediately
  reading the nonexistent log. This is the strongly supported probable
  cause, not a directly captured linker error from the actual runner.
  A local executable linked against a private shared library and
  forwarding to Python reproduced all ten missing-log failures with
  the 9E fixture; both existing Linux execution tests passed after the
  correction with that same executable and library path.
- Preserve PATH and LD_LIBRARY_PATH only (no general environment copy,
  credentials, original Git configuration, LD_PRELOAD or PYTHONPATH).
  When RUNNER_TEMP is provided, create a unique test-owned child there
  for executable fixtures, avoiding potentially non-executable system
  temporary mounts. Delete only that child. On other Linux environments
  fall back to the normal temporary-directory mechanism.
- If the launcher never writes its log, report the failed step, exit code
  and captured shell output. Keep the existing fail-closed gate; negative
  tests now also check exact exit codes and the dirty-tree error. Two
  platform-independent regression tests cover environment allowlisting
  and parent-directory preservation; an additional Linux subtest covers
  the launcher-error diagnostic. The same two Linux-only execution
  tests are expected to skip on Windows.
- No changes to application, package_release.py, Azure workflows, startup,
  requirements or VERSION. Version 1.2.2 remains the pending release.
  Real GitHub Actions validation and the dev smoke test remain required.
- Local checks after 9E.1: both Linux execution tests passed with the
  shared-library launcher reproducer; 15 release automation/archive
  tests passed with system Python 3.13.5 (one Windows-native skip).
  The broader offline run passed 332 unittest cases with one Windows
  skip, using the same dependency substitution and scope as 9E. Full
  pytest on the maintainer's Windows machine and the real runner is
  still required.


## Patch 9 – actual dev release verification

After 9E.1, the maintainer reported full Windows pytest success.
[Actions run 49829050466](https://github.com/slimebob1975/JBGLangImprover/actions/runs/49829050466)
on 2026-12-16 successfully built and deployed dev commit
82edddc2fb01fa6ad25d468492a9354bbcca475a (version 1.2.2):
552 passed, 1 skipped (Windows-only startup), 234 subtests passed in
22.97 s. Both Linux workflow tests passed on runner 2.338.2, Python
3.13.8. Packaging included 113 tracked files plus build_info.json;
artifact download digest, the build-to-deploy SHA-256 check and ZIP
integrity passed. Managed identity login succeeded and Azure deploy
reported success with no build errors/warnings. GitHub warned about
azure/login@v2's older runtime; track the v3 upgrade separately while
preserving identity. The actual DOCX smoke-test outcome was not reported;
do not infer it from deployment success. No production promotion.

## Patch 10A – safe upload preflight

- Validate missing key/model, model identifier, finite 0–1 temperature
  (the GUI range), render mode, safe DOCX filename and shallow ZIP
  directory requirements at the web upload boundary. Move the existing
  prompt assembly and marker validation before the job and before the
  API call. No arbitrary file-size limit or full document parse is added;
  document integrity/rendering checks remain unchanged. Preserve optional
  edit-level behavior and the same assembled prompt on a successful run.
- A dedicated async SDK client makes one models.retrieve request with
  max_retries=0 and a 10-second total deadline. It is closed on success
  or failure. No inference, prompt, document text or real job data are
  needed. Metadata access is not a guarantee of inference access or
  quota; restricted keys lacking model-read permission are rejected
  explicitly rather than silently bypassing the check.
- Stable fixed Swedish errors for missing/rejected key, inaccessible
  model/metadata, quota versus temporary rate limit, connection/timeout,
  upstream service and other preflight failures. Request validation
  errors at /upload/ no longer echo submitted input. A rejected request
  does not create service runtime files, a job or per-job logger, call
  cleanup or schedule work. Framework-managed multipart temporary
  spooling may occur before the route. No changes to review-engine error
  handling, model calls after job start, retention policy or offline replay.
- The GUI displays only codes with their known HTTP statuses and fixed
  messages (not upstream response text), restores the previous disabled
  states solely for a confirmed before-job rejection, and permits retry
  with the same selections. Uncertain and started jobs stay locked.
- New regression tests exercise local validation, upstream failures,
  actual async client-call contract and deadline with SDK mocks, no
  runtime side effects, unchanged successful upload bytes/settings, GUI
  message parity and both sync/async network guards. Existing edit-level
  and data retention tests use a valid DOCX and mock metadata retrieval.
- Local verification: 340 unittest cases passed with one expected
  Windows-only skip; the nine changed/relevant edit-level HTTP cases
  also passed when invoked directly. The offline SDK substitute
  provides the mocked exception/client interfaces, not an actual
  OpenAI SDK integration test. The complete pytest suite and real
  project SDK remain to be verified in the maintainer's venv.
  Node syntax check and a local simulated-DOM exercise of known/unknown
  rejection and second submission passed; no Node dependency is added.
  VERSION remains 1.2.2 until the release patch; no workflow changes.


## Patch 10B – safe runtime failure contract

- Patch 10A was tested and pushed by the maintainer; HEAD of the feature
  branch is 4344324edba7ccc5904ee5a886c3ba761a03cc32. The 10B working
  baseline was verified against all 115 tracked blob hashes for this commit.
- JBGReviewFailures defines the application-owned Swedish message/code
  catalogue and a validated failure object: phase (local/global/job),
  stage (client/request/response/pipeline/result), 1-based part if known,
  code and fixed message. Only SDK exception type, HTTP status and
  insufficient_quota code are consulted. Keep 10A's upload status/code
  set and 10-second metadata-only request unchanged. Local missing
  credentials fail before client creation even outside the web upload.
- Both local call paths and the global analyzer sanitize client/request
  and response failures; never log raw exception text or custom prompt.
  Empty/refused/truncated or invalid model replies cannot masquerade as
  a valid empty JSON list. Preserve regular validation and filtering of
  individual proposals and existing diagnostic opt-in. A successful
  HTTP response with invalid model output can still incur token usage.
- The run summary adds structured local failures and terminal failure
  code/object; global summary keeps the errors list of fixed messages and
  adds structured failures. Terminal review errors propagate as a
  safe ReviewFailed exception, not the upstream exception. Job status
  retains its existing string error key and adds error_code; failed
  status/download use HTTP 500, regardless of upstream status. The
  response is reconstructed from the catalogue even for legacy in-memory
  errors. A failed local review cannot yield a normal result. Partial
  successes stay available in explicitly retained diagnostics but are
  not published until 10C defines an explicit partial outcome. Optional
  global failures still preserve a successful local result; 10D will
  ensure the user-visible completeness and reasons are explicit.
- Safe handling of upload persistence failures (no job created), DOCX
  save and publication failures, and known failed-job downloads. Remove
  partial output beside the upload under normal retention. A successful
  render followed by a failed move changes the run summary to failed.
  The existing storage and retry policy, job scheduling, Word text
  anchors, quality guards, ordinary successful render path and Azure
  workflows are otherwise unchanged. The application-owned contract
  does not control SDK debug logging configured outside the app.
- Tests use model mocks and the runtime isolation guards. Cover the
  full classifier, missing credentials/client construction, partial local
  results, zero vs malformed/refused/truncated responses, safe global
  failures, successful local result despite global error, HTTP failure
  after successful preflight, safe status/summary/logs, stale download,
  upload and result-persistence failures. Preserve existing replay and
  document integrity tests. VERSION remains 1.2.2.
- Local checks: 355 unittest cases passed with one expected
  Windows-only skip; all 220 existing pytest-style function cases in
  the six parameterized modules also passed when invoked directly
  with their test fixtures. The offline OpenAI substitute implements
  only the mocked client/exception interfaces. The real SDK, native
  PowerShell execution and the full pytest suite in the maintainer's
  environment still require verification. No real API call or
  deployment was performed.


## Patch 10C – honest review completion and scheduling

- Baseline is the maintainer-tested and pushed 10B feature-branch commit
  50fd33e5e946b89a585974d192f6a2e857452731. All 117 tracked blob hashes
  were verified. VERSION stays 1.2.2 through 10D; 10E owns the bump.
- ReviewControl serializes admission and permanent-stop publication with
  a job-local lock. Local rolling futures are limited by the existing
  configured worker count, with the global phase still optional and
  concurrent. Admitted calls may finish; further admission and retry
  backoff stop on rejected/missing credentials, missing/unavailable
  model or quota exhaustion. The SDK gets max_retries=0. Up to four
  application retries are allowed for temporary failures with bounded
  exponential backoff and jitter; respect retry-after-ms/Retry-After,
  including HTTP-date, and x-should-retry=false. If a valid positive
  requested delay exceeds 120s, do not retry rather than retry early.
  Retry attempts are counted independently of logical usage records.
- ReviewParts tracks required nonempty chunks, including a distinction
  between failed attempted parts and unattempted skipped parts.
  Parse/validation treatment and proposal order remain unchanged.
  Valid empty response lists count as completed. A missing/malformed
  response does not. Local and global coverage plus first permanent
  stop are available in the opt-in diagnostic JSON. Results from already
  admitted requests survive. An entirely failed nonempty local review
  is terminal even when optional global review returns normally.
- Terminal review_outcome complete/partial/failed is distinct from
  legacy succeeded (a delivered file). A partial result is only
  publishable with the mandatory Word warning in either render mode.
  If About is unchecked, insert only the minimal warning, using its
  existing renderer. Keep the LIX-comment option unchanged. A failure to
  insert the warning is terminal. Minimal GUI warning and partial
  filename are necessary already in 10C; detailed safe error reasons
  and coverage display remain for 10D. Counts describe model review
  coverage rather than accepted/rendered proposals or comments.
- Publish via a staged file and atomic rename in the results directory;
  a distinct partial result filename preserves the outcome if in-memory
  job state disappears. Known failed/running jobs cannot download
  stale/unpublished files. Existing expiry and retention apply.
- Added deterministic barrier-based in-flight/stop tests, cross-phase
  admission, retry exhaustion and server headers, blank parts versus
  valid zero proposals, all-local-failed despite global success, and
  warning-write failure. Existing frozen-replay, anchor, quality guard
  and file-persistence tests are preserved. No anchor, quality guard,
  model metadata preflight, dependency or Azure workflow change.
- Offline verification uses a substitute for the mocked SDK interfaces;
  the real SDK, native PowerShell and full maintainer pytest/GUI run are
  still required. No real API call or Azure deployment.


## Patch 10D – visible review outcomes and regression tests

- Maintainer tested 10C in pytest and GUI and pushed c10f117c3daeb4a5587b66b3d688c76559703bb8.
  Root files and all directory tree hashes matched the local baseline
  (118 tracked files). VERSION stays 1.2.2 pending 10E.
- Build a stable, payload-free review_details projection from RunSummary
  with independently derived local/global states, validated coverage
  counters, deduplicated code/phase reasons and catalogue-owned messages.
  Never expose provider error strings, document text, filename, model,
  prompt or key in this projection. Preserve existing diagnostic keys,
  including legacy succeeded and per-part failures. First permanent
  stop is captured before Word rendering as well as after thread shutdown.
- GUI renders terminal coverage and reasons using textContent. Counts
  explicitly describe model parts, not words or applied proposals. Keep
  distinct complete/partial/failed status styles and partial filename.
  No download for a failed job or mismatched outcome header. Document
  report and mandatory minimal partial notice use the same presentation
  data; distinguish accepted global findings from comments applied.
- A compact sanitized companion in RESULTS_DIR is staged and renamed
  before publishing the DOCX. It is not a full diagnostic artifact.
  Revalidate when serving, reconstruct messages from the catalogue,
  bound reads to 32 KiB, and never trust raw persisted text. Retain the
  authoritative complete/partial result filename and known failed-job
  protection. If companion persistence or parsing fails, report missing
  detail without changing outcome. Delete companion and pending file
  on failure or download; existing periodic cleanup covers leftovers.
  Failed-job status remains in memory only, as before.
- Tests extend safe errors, coverage, zero proposals/empty text,
  cross-phase stops, partial DOCX, restart fallback, missing/corrupt
  metadata, sidecar-write failure and atomic-publication failure,
  retention, GUI states and download mismatches. Optional dependency-
  free Node regression test exercises actual polling and download
  functions with mocked DOM/HTTP. Existing frozen-replay and XML
  integrity/protection tests are unchanged.
- No changes to upload metadata preflight, model retry or admission,
  quality guards, anchor resolution, dependencies, Azure workflows
  or version. Offline local checks use an OpenAI substitute only for
  mocked interfaces. Maintainer full pytest, real SDK and GUI checks
  are still required; no real API call or Azure deployment.


### Patch 10D.1 – show review details only when needed

- Maintainer verified 10D in pytest and the GUI. A normal complete download
  now displays only the existing green success message. Partial or failed
  reviews and failed downloads open the existing safe review details in a
  native modal dialog, with a specific title and Stäng/Escape dismissal.
  If download fails after a complete model review, the modal describes
  the download error without mislabelling completed model coverage.
- Upload rejection and unknown polling status keep their existing inline
  messages. Reset/close the dialog at the start of a new run; do not
  unlock the processing form or change the download flow.
- No changes to backend, Word report, diagnostic schema, retention,
  scheduling, version or quality/anchor guards. Node regression cases
  include complete success with and without metadata, partial/failure,
  missing detail and both outcome-header mismatch paths.


## Patch 10E – release 1.2.3

Prepared on 2026-12-17 against the push containing 10D and 10D.1
(`2e6861b84918348bfd11a50e455fed7419d9560e`). Root file and directory
tree hashes matched the local working baseline across all 121 tracked
files. This release patch changes only BACKLOG.md, README.md,
IMPLEMENTATION_NOTES.md and VERSION (1.2.2 -> 1.2.3). No runtime
code, prompt, quality guard, anchor, test, dependency, local-start,
Azure workflow or identity changes are introduced in 10E.

### Verification record for 10A–D and 10D.1

| Patch | Commit | Maintainer verification before 10E |
| --- | --- | --- |
| 10A | `4344324` | Full tests reported successful after correcting the PowerShell dependency-check quoting issue. Pushed. |
| 10B | `50fd33e` | Full pytest and normal GUI review reported successful. Pushed. |
| 10C | `c10f117` | Full pytest and GUI review reported successful. Pushed. |
| 10D / 10D.1 | `2e6861b` | Both test runs reported successful; practical GUI check including the failure-only modal with simulated details succeeded. Committed and pushed together. |

Counts for the maintainer's patch 10 test runs were not provided in the
conversation; the reported pass results are not a measured deployed
service run. Offline pre-release checks of 10D.1 passed 378 unittest
cases with one Windows-only skip; 220 existing parametrized/direct
function cases passed on the 10D baseline using the offline SDK
substitute. The seven independent mocked Node GUI cases passed after
10D.1. These checks complement but do not replace the maintainer's
full pytest suite with the real OpenAI SDK or the actual Actions runner.

### Release behavior and remaining limitations

- Preflight is a single metadata-only authorization/model check with a
  ten-second deadline; success is not a guarantee of inference access,
  remaining quota or model suitability. A restricted inference key that
  cannot read model metadata can be rejected. Local replay does not
  require preflight or inference.
- Permanent authentication/model-access/quota failures stop new admitted
  attempts and retries in both review phases. Already admitted attempts
  can finish. Up to four application retries are allowed for transient
  errors, with bounded backoff and applicable provider delay hints.
  The local parallel limit does not include the optional global phase.
  There is no new total job deadline or cancellation of in-flight calls.
- Complete/partial/failed refers to the requested model review and
  delivery, not proof of linguistic quality. Coverage counts reflect
  model parts, not word fractions or the proportion of accepted or
  rendered proposals. A valid empty proposal list is not a failure.
  An entirely failed nonempty required local review or failed publication
  yields no result. A partial result is always labelled and includes a
  mandatory Word warning, even when the full About section is off.
- The GUI displays a failure-only modal and keeps the ordinary green
  completion line alone on normal success. Rejected preflight and unknown
  polling status use existing inline messages. Safe detail metadata
  survives in-memory job loss when the result companion is available;
  missing/corrupt companion data cannot authorize publication or change
  the authoritative complete/partial outcome. Known failed-job status
  remains in memory; losing that status can leave an unknown job rather
  than a terminal error. Download is not a new retryable workflow:
  server-side removal after download remains in place.
- The public projection contains only safe fixed messages, codes, phases
  and validated counts. This does not claim that all diagnostics contain
  no document data: full diagnostic retention and text logging are opt-in
  development features, and normal service logs contain the upload filename.
  Result and companion use the existing cleanup threshold; diagnostic
  retention and authentication settings are unchanged beyond 10A–D.
  Do not enable provider debug logging or use sensitive documents solely
  to test error paths.
- Node GUI tests exercise the actual JavaScript functions against mocked
  DOM/HTTP, not a live browser or Azure. They are optional when Node is
  installed; the existing full Python pytest gate still applies on both
  environments. No new deployment-tool dependency was introduced.
  Footnote motivation-comment display (patch 11) and the existing
  Azure Login v2 Node runtime warning remain separate work items.

### Offline verification of the 10E candidate

After the documentation/version change, 378 unittest cases passed
(including both Linux shell workflow tests), with one Windows-native
skip. All 220 existing parametrized/direct function cases and seven
simulated Node GUI cases passed again. These checks use the offline
mocked SDK substitute and are not equivalent to the full maintainer
pytest suite. The version reader reports 1.2.3. No real API call or
Azure deployment was performed during preparation.

### Release and deployment status

1.2.3 is now the prepared release version on the feature branch. Final
maintainer pytest and version/diff checks, commit/push, and merge/dev
deployment are pending at preparation. The last technically confirmed
dev deployment in the record is 1.2.2 (82edddc); see the 9E.1 record.
Follow the current README dev release acceptance checklist. Record the
actual pushed dev SHA, Actions run URL, full test/skip result, successful
archive/digest/deployment checks, health/version and practical DOCX/GUI
smoke-test outcome. Do not claim the 1.2.3 dev release has passed before
these are verified; retain the feature branch pending acceptance.
Production promotion is separate.

## Patch 10E.1 – explicitly declare HTTPX for the regression suite

The maintainer's full pytest run passed in the existing Windows
environment; release 1.2.3 was then merged into dev at
`72b711d897a72622047497e5d03da3f956cf73ab`.
[Actions run 50022727592](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50022727592)
installed dependencies successfully in a new Python 3.13.8 venv,
including OpenAI 3.72.0 and HTTPX2 2.18.1 but not HTTPX.
The previous successful 1.2.2 run also resolved HTTPX2. Patch 10's
tests directly import HTTPX to construct request/response objects;
the missing distribution caused three collection errors
(test_openai_preflight, test_review_failures and test_review_scheduling).
The full regression gate failed before archive creation; deploy was
skipped. No new Azure release was published by the failed run.

Declare `httpx>=0.28,<1` in requirements.txt, independently of the
OpenAI SDK's HTTP transport dependency. This keeps the test fixtures
and their real exception checks intact; it does not switch the SDK's
transport, skip checks, modify the workflows or change VERSION.
Do not infer compatibility from successful dependency resolution
alone. A fresh Windows venv (install from the complete requirements,
pip check, full pytest with skip reasons, and record resolved versions)
and the actual Linux runner must both pass before accepting the dev
release. This targeted correction is not a full dependency lock:
SDK upgrades and transitive resolution can still change, and should
be separately tested before a new release. No production deployment
or authentication change is part of 10E.1. Continue patch 11 only from
the corrected dev base.

### Confirmed 10E.1 technical deployment

The maintainer reported the fresh Windows venv installation, pip check
and full pytest gate passed (exact fresh environment package versions
and test counts were not provided). For comparison, the existing
Windows environment used OpenAI 2.16.0, HTTPX 0.28.1, FastAPI 0.128.1
and Starlette 0.50.0.

[Dev run 50024962460](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50024962460)
completed successfully for commit `f83131a5be07677c93766ec4ed693cf0faa7d06c`.
The fresh Linux venv installed OpenAI 3.72.0, HTTPX 0.29.0, HTTPX2
2.18.1, FastAPI 0.168.1, Starlette 1.10.0 and bayoo-docx 0.2.20.
Pytest: 598 passed, 1 skipped, 330 subtests passed. The one skip is
consistent with the expected Windows-native test; the CI command did
not print the individual skip reason. The build packaged 121 tracked
files plus build_info.json; upload/download, digest and ZIP integrity
checks passed. Azure CLI logged in using system-assigned managed
identity; OneDeploy reported successful deployment to the dev slot.
The Node 20 runtime deprecation warning for azure/login@v2 persists
(the action ran on Node 24); the authentication/action upgrade remains
a separate maintenance task. The workflow did not itself perform a live
health/version or real Word GUI smoke check; keep practical dev acceptance
pending until the maintainer reports it. Do not equate mocked SDK tests
or a successful package deploy with an actual inference request.

## Patch 11A – Word footnote-comment compatibility probe

### Diagnosis

The current CommentsRenderer uses the applied revision ID and host part
to put a comment range start, end and reference in the footnote itself,
while the comment definition lives in word/comments.xml. A successful
CommentRenderResult is a statement about XML serialization, not Word UI
visibility. Patch 8B fixed source coordinates for tracked revisions; it
does not change Word's support for comments in different stories.

Microsoft documents that Word ignores commentReference and
commentRangeStart in footnotes, headers, footers, text boxes and endnotes
even though the OOXML standard permits them:

- [commentReference (MS-OI29500 §2.1.316)](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/84a35ef3-9c12-4b59-ab4c-4a88f520d06c)
- [commentRangeStart (MS-OI29500 §2.1.315)](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/64b95366-980f-4c75-9519-b745345ded9a)

This is strong evidence for an application compatibility limit rather
than missing XML anchors. Do not try to repair the problem by weakening
the original tracked-change guards or copying the reference into a new
run. The two candidate placements below are experiments only. Word
must confirm them before changing the production renderer.

### Reproduce offline and inspect in Word

Generate the four synthetic files from the repository root in the active
project environment (no API key or service startup needed):

```powershell
$ProbeDir = Join-Path $env:TEMP ("JBG-footnote-probe-" + (Get-Date -Format "yyyyMMdd-HHmmss"))
python -m scripts.footnote_comment_probe --output-dir $ProbeDir
Invoke-Item $ProbeDir
```

The target directory must not already exist. The script does not read
user documents or overwrite existing probes. All changes are fixed
proposals using the actual planner and word-level tracked renderer. The
first candidate runs the current motivation-comment renderer unchanged;
the two alternatives attach experiment-only comments in the document
part. All three have the same revisions, two uniquely referenced notes
in one paragraph (XML IDs 7 and 19; not their displayed note numbers),
one pre-existing body comment, one normal body motivation, and a
deliberate negative control on unchanged footnote text. The labels 00
through 04 identify comments, not displayed footnote numbers.

| File | Expected anchor in XML | Why |
| --- | --- | --- |
| 00-original.docx | Existing body comment 00 | Verify the source opens with two footnotes. |
| 01-current.docx | 00, 01 in body; 02, 03 beside footnote revisions; 04 on unchanged footnote text | Current behaviour and negative control independent of revisions. |
| 02-reference.docx | 00–03 in body (02 and 03 around their own standalone note-reference runs); 04 in footnote | Test precise reference-marker anchor without changing the marker. |
| 03-paragraph.docx | 00–03 in body (02 and 03 around the referring paragraph); 04 in footnote | Test broad body paragraph anchor, including multiple notes on one paragraph. |

The probe prints an XML inventory and verifies one start, end and
reference in the same part for each definition. The companion tests
also check package relationships/content types, exact before/after
revision views, unchanged marker offsets and XML IDs, existing comment
preservation, identical revision-bearing XML in the three results
apart from generated comment markup, and refusal to overwrite output.
This is not a full OOXML schema validator or Word layout engine.

Manual gate (desktop Word; report exact product/version/build from
File > Account > About Word; record if only one version is available):

1. Open 00-original. Confirm two numbered footnotes and the existing
   comment 00. Note any repair prompt; if the original does not open
   normally, stop and report that before comparing variants.
2. Open each result separately, set Review > All Markup, show both
   revisions and comments (including all reviewers), and open the
   Comments pane. Do not use Print Layout alone as evidence of a
   missing comment. Record which of 00–04 are visible, whether Word
   prompts to repair the file, and whether selecting 02/03 highlights
   the intended note reference or paragraph. In the current output
   the predicted visible comments are 00/01 only; in each alternative
   the predicted visible comments are 00–03. The deliberate negative
   control 04 is expected to remain invisible in all three outputs.
3. For each alternative, check that the existing 00 and ordinary 01
   still appear, both footnote changes remain visibly tracked, both
   notes still have their original displayed numbering, and the two
   motivations can be told apart by their explicit Before/After text.
4. Save separate copies of each result. Accept all changes in one
   copy and reject all in the other, without deleting comments.
   Check the two notes and their references before and after each
   operation, save/reopen, and check if comments (particularly 02/03
   in the candidates) remain usable. Never overwrite the original
   probe files or conflate accepting revisions with deleting comments.
   The text should be the original or revised wording below; compare
   the attachment points as well.
5. Report observations for every variant (a screenshot and, if useful,
   a saved/reopened synthetic copy can help). No real document data
   is needed. A Word repair prompt, lost notes or changed reference
   position disqualifies a candidate. If the narrower marker-run
   candidate is usable, prefer it; otherwise assess the broader
   clearly labelled paragraph anchor. If neither is usable, investigate
   further rather than deploying one.

| Location | Reject all | Accept all |
| --- | --- | --- |
| Body | Vi ska genomföra en omfattande granskning. | Vi ska göra en omfattande granskning. |
| First note | Vi erhöll informationen i går. | Vi fick informationen i går. |
| Second note | Beslutet delgavs därefter. | Därefter fick de beslutet. |

The last sentence in the second note remains unchanged. This gate
tests actual behaviour, not just XML. Neither candidate is wired
into production and VERSION remains 1.2.3. The next implementation
must be tested against missing, ambiguous or revision-wrapped
references and applicable existing structural guards; the fixture
script is intentionally not a general-purpose fallback. Other Word
stories mentioned in the Microsoft notes are out of scope here.

## Patch 11B – Reference-anchored footnote motivations

### User choice and implementation

The maintainer reported that the 11A probes looked good and selected
the reference-marker approach, with paragraph anchoring as a reserve.
11A is committed as `3a6643da779dabf97ff57f1b554b25d049ad97a2`.
The actual Word version/build and detailed independent accept/reject
and save/reopen observations were not reported; confirm these in the
production-path verification.

Only the tracked-mode motivation comment stage changes. The planner,
8B footnote source coordinates, tracked and simple renderers, safety
guards, model prompts, API calls and VERSION (1.2.3) do not change.
Global and readability comments, and motivations in other hosts,
retain their previous behaviour.

For an applied and motivated footnote result, the anchor resolver
checks the actual edited package: a single normal note definition,
matching unique first/last applied revision IDs in the correct note
and paragraph, the standard internal footnotes relationship, and
exactly one corresponding stable reference in word/document.xml.
Numerically equivalent duplicate IDs (including noncanonical forms)
are ambiguous. The reference must be a direct child of a run in an
ordinary main-body or normal table-cell paragraph. The resolver
rejects pending structural revisions (including paragraph marks and
table row/cell revisions), move ranges, unsupported ancestry,
custom note marks, hidden references/paragraphs, generated content
(including the About section), and field contexts. It intentionally
does not try to repair or interpret unknown anchors.

- If the reference is the run's only non-formatting item, enclose that
  unchanged run using the existing comment-range mechanism.
- If the same run also contains only ordinary text/line-break content,
  use the entire referencing paragraph only when there is exactly one
  footnote reference and the remaining paragraph consists of ordinary
  runs and simple existing comment/bookmark/proofing markers. Do not
  split the mixed run, guess an ordinal when several notes occur, or
  wrap arbitrary complex content or revision containers.
- If neither location is proven safe, skip only the motivation with
  a fixed reason such as footnote_comment_missing_or_ambiguous_reference;
  retain the applied text revision. There is deliberately no return
  to invisible footnote anchors. Multiple successful changes to the
  same note produce separate comments at the same stable reference.
  Each label states that it concerns a footnote, followed by the
  motivation and exact plan old/new text. XML IDs are never shown as
  a supposed printed footnote number.

The anchor selection is based on XML, not an installed Word version
or UI detection. The fallback is a conservative structural reserve,
not an automatic runtime detection of invisible comments. Unsupported
cases remain skipped; this is intentional protection, not failed
text rendering. CommentRenderResult records anchor_placement for
reference and paragraph placements; fixed skip reasons and placement
are logged without document text. The existing comments_applied count
continues to mean successfully serialized attachments, not the number
of visible Word comments. Existing comments are retained; new IDs
also avoid dangling anchors in the two involved parts. Only the
document and comments parts are written to attach a footnote comment;
the footnotes part remains byte-identical after tracked rendering.
If creating or writing the new comment fails, restore the original
two parts and in-memory comment state; if rollback itself fails,
abort rather than save an inconsistent package.

### Verify production output in desktop Word

Generate the probes again from the project root (new scratch directory):

```powershell
$ProbeDir = Join-Path $env:TEMP ("JBG-footnote-probe-" + (Get-Date -Format "yyyyMMdd-HHmmss"))
python -m scripts.footnote_comment_probe --output-dir $ProbeDir
Invoke-Item $ProbeDir
```

Files 00–03 retain the 11A experiment, with 01-current now explicitly
the legacy baseline. Only the diagnostic script reconstructs that
legacy direct anchor. New 04-production.docx uses the actual updated
CommentsRenderer with two notes in the same paragraph, no deliberately
invisible control comment. New 05-production-fallback-and-multiple-edits.docx
uses the actual renderer for a mixed text/marker run in its own
paragraph (fallback) and two independent changes to the second note
(on the same precise reference). The second note's additional sentence
changes from "Den här meningen är oförändrad." to "Den meningen är
oförändrad." All other before/after text follows the 11A protocol.
Open both in Word, show all reviewers and comments, click the comments
to check the correct note/reference or single referring paragraph,
check that all expected comments and numbering survive, and test
separate accept-all and reject-all copies with save/reopen. In the
05 file, check especially that both comments for the second note are
visible and separately navigable. A read/repair prompt, incorrect or
missing attachment, lost note, renumbering or broken accept/reject is
a blocker to release. Use the existing service with a non-sensitive
document as well; the synthetic probes use frozen suggestions and
do not call a model. Full Word and dev verification remain release gates.


## Patch 11C – release 1.2.4

### Scope and evidence available at preparation (2026-12-17)

11B was approved by the maintainer ("Ser bra ut. VI kan committa och
pusha.") and committed/pushed as `155fd3f44975f241c387f2e4332afa08721cfdf5`
on `feature/footnote-motivation-comments`. The prepared local source tree
matched the entire committed Git tree (`eeafa2d05229a99c334261ea0a159d507300acdd`,
125 tracked files). It follows 11A (`3a6643da779dabf97ff57f1b554b25d049ad97a2`),
whose runtime is unchanged from the corrected 1.2.3 base. The maintainer
approved the reference-first approach and its structural paragraph fallback.
The exact Windows pytest counts, Word version/build and detailed manual
accept/reject, save/reopen and service observations were not supplied.
Keep those verification details distinct from the maintainer's approval.

11C changes BACKLOG.md, IMPLEMENTATION_NOTES.md, README.md and VERSION only
(1.2.3 -> 1.2.4). No additional application, test, requirement, prompt,
configuration or workflow changes. No production deployment is authorized.

### Frozen comparison of 11A vs 11B

The existing offline accepted-proposal replay helper ran each of four
input pairs against both source trees, in word-level and span-level
tracked mode, with motivations enabled and no model calls. The source
DOCX and accepted-list SHA-256 digests matched within all eight comparisons.
The numbers below are **per mode** and identical for both revisions:

| Frozen input | Accepted | Planned | Planning skips | Applied | Rendering skips | New comments serialized |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Four synthetic footnote proposals on the earlier report | 4 | 4 | 0 | 4 | 0 | 0 |
| Seven-proposal synthetic guard fixture | 7 | 6 | 1 | 2 | 4 | 2 |
| Synthetic precise-reference probe | 3 | 3 | 0 | 3 | 0 | 3 |
| Synthetic paragraph fallback / repeated-note probe | 4 | 4 | 0 | 4 | 0 | 4 |

- All per-proposal planning/rendering diagnostic records (including rejection
  reasons), word-level metrics and count accounting matched. The first
  report replay deliberately uses the four earlier synthetic proposals
  without motivations; it does not repeat the historical 55-proposal
  accepted list or historical run U. The latter inputs were not available
  for this comparison. The document and proposal files are not included
  in the patch or release archive.
- For each successful precise-reference replay, the two newly generated
  footnote motivation comments moved from footnotes.xml to document.xml;
  for the fallback/repeated-note replay, all three moved. The existing
  user comment and the body motivation remained in the main story. Counts
  are of serialized new comments, not measurements of Word UI visibility.
- Canonicalized story XML (document, footnotes and any common header,
  footer or endnote parts) was identical in all eight comparisons after
  removing only the newly generated comment anchors and normalizing
  insertion/deletion timestamps. This compares the revision wrappers,
  IDs, content, other run/paragraph properties, note IDs and references;
  it is not raw whole-package byte equality. The 11B tests separately
  prove exact footnotes.xml byte preservation by comment attachment,
  the correct precise or fallback anchor and safe skips/rollback.
- The existing twelve frozen word-level cases also matched exactly
  (status, fallback reason, revision counts/character counts, reference
  locations and integrity invariants). This comparison can be repeated
  without any private report or model access:

```powershell
$Comparison = Join-Path $env:TEMP ("JBG-frozen-11C-" + [guid]::NewGuid().ToString("N") + ".json")
python -m scripts.frozen_wordlevel_compare --baseline-ref 3a6643da779dabf97ff57f1b554b25d049ad97a2 --output $Comparison
```

The release application script performs this comparison, checks that the
12 baseline/candidate records are equal, and runs full pytest. This is
additional to the normal mandatory CI suite, not a bypass of it. XML
and frozen-input results are not a linguistic-quality score or proof
of every Word version's behaviour. In particular unsupported or ambiguous
comment hosts still omit the motivation while retaining the applied text
edit; there is no fallback to invisible anchors, no change to safety
checks, and no new support for comments in headers/footers/text boxes.

### Release gates and outstanding verification

- Before merging: full Windows pytest with skip reasons (two Linux shell
  tests are expected skips there), optional Node GUI tests, the frozen
  comparison above and the 11B Word protocol (04 and 05). Reuse observations
  actually verified in 11B, and complete any missing ones: Word build,
  all comment attachments/navigation (including multiple on one note),
  existing comments, note numbering, no repair prompt, separate accept-all
  and reject-all copies with save/reopen, and a representative local
  service review with motivations enabled. Record observed results.
- On dev: follow README's 1.2.4 acceptance checklist; record the exact
  merged SHA, Actions run, test counts/skips, archive/digest checks, Azure
  dev-slot deployment, /healthz, /config and practical GUI/Word review.
  Since practical 1.2.3 dev acceptance was not separately recorded, verify
  those failure-reporting and version checks too. If no footnote edit is
  proposed by the model, distinguish that smoke test from the deterministic
  probe results. Keep the feature branch until both technical and practical
  acceptance are confirmed; promote to prod only by a separate decision.
- The azure/login@v2 Node 20 runtime warning remains separate postponed
  maintenance. Do not alter managed-identity authentication to resolve it.


### Confirmed 11C dev release (2026-12-17)

The maintainer reported the 11C application script and full pytest passed,
with VERSION 1.2.4; its frozen comparison is an earlier mandatory step.
11C was committed as `c18e50c1ff737fb8c25df25f76eaf2b4a52a2453` and merged into
dev at `3bfa82924c4afeb7d53200c92b243162086b8568`.
[Actions run 50049849753](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50049849753)
completed successfully: fresh Linux dependency installation; 619 passed,
1 skipped and 360 subtests passed in 28.68 s; ZIP creation from 125 tracked
files plus build_info.json; upload/download, digest/ZIP checks; successful
Azure CLI login using system-assigned managed identity; successful OneDeploy
of the verified ZIP to the dev slot. The single skip is consistent with the
Windows-only test; its reason was not printed. The runner was 2.338.2.
The deploy log still reported Azure Login v2 using Node 24 rather than its
original Node 20 runtime.

The maintainer explicitly reported positive tests of the Azure dev version.
This closes the overall practical acceptance for 1.2.4, together with the
prior 11B approval. Exact Windows counts/skip reasons, Word version/build,
individual independent accept/reject and save/reopen observations and health/
config details were not supplied; do not record them as separately observed.
There was no distinct practical test report for the earlier 1.2.3 deployment.
No production deployment is implied by these approvals.

## Patch 12 – Azure Login Node 24 maintenance

### Scope and source verification

The preparation source tree matches dev commit
`3bfa82924c4afeb7d53200c92b243162086b8568` (tree
`c867e1eb094ac3eb2abfda9e5650752aabb4da6e`, 125 tracked files).
In the [upstream v3.1.0 release](https://github.com/Azure/login/releases/tag/v3.1.0)
(published 2026-09-10, marked immutable in the GitHub release API),
the tag resolves to commit `a641126d1b8aa4d1fa005f4f92df94a3a4c4c906`.
The [tagged action metadata](https://github.com/Azure/login/blob/v3.1.0/action.yml)
specifies `node24` and continues to accept IDENTITY, tenant-id and
subscription-id. The existing runner already executes Node 24 actions.
The sister service now uses azure/login@v3, but its explicit client-ID
configuration is different; do not copy it or migrate the authentication mode.
GitHub's [Node 20 deprecation notice](https://github.blog/changelog/2025-09-19-deprecation-of-node-20-on-github-actions-runners/)
explains the migration to Node 24.

Replace only the `uses: azure/login@v2` value with `azure/login@v3.1.0`
in the dev and prod workflow definitions and their exact expected action
in `tests/test_release_automation.py`. Use the explicit immutable release
rather than an unpinned moving v3 tag. Leave the login inputs, runner,
permissions, tenant/subscription secret references, Azure app, dev/prod
slot names, test gates, archive generation and artifact verification
unchanged. No OIDC, client-ID, credentials, Node workaround, dependency,
application/runtime or VERSION change. The static workflow regression
continues to require the exact authentication parameters, deployment targets
and build/deploy step sequence. Actual Azure login is not tested by the
mocked regression suite and must be confirmed on the real Linux runner.

The prod workflow edit is preparation only. A push to the feature branch
must not deploy either environment; merging/pushing dev triggers only dev.
Do not push/merge prod or dispatch its workflow during patch 12.

### Acceptance

Apply on a clean feature branch from the verified dev SHA. Run full pytest
with skip reasons (two Linux shell execution tests skip on Windows), and
review the exact six-file scope and unchanged VERSION. After the local gate,
merge/push to dev and verify the actual Actions run: fresh venv/test results,
package/digest, artifact transfer and ZIP verification, Azure Login action
resolution to v3.1.0 and successful system-assigned managed identity login,
OneDeploy to the dev slot, absence of the Node 20 warning, and deployed
health/config/version and practical non-sensitive GUI review/download.
If the login fails or a new warning appears, investigate rather than changing
credentials or disabling the test/integrity gates. Only after technical and
practical approval clean up the feature branch. Production promotion remains
separate. Subsequent work should investigate download retry and the privacy/
retention contract before implementing it; no change to retention here.


### Confirmed patch 12 dev maintenance

The maintainer reported full local pytest passing with VERSION 1.2.4, then
committed the six-file patch at `249d83e6e9d57c9c67e571303349d85b911ae170`
and merged dev at `63cf3d6f5ec1e05a2fda41f2a72141b5f373ca72`.
[Actions run 50055989779](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50055989779)
succeeded: 619 passed, 1 skipped (individual reason not printed), 360
subtests, 125 tracked files plus build_info.json; digest/ZIP verified,
Azure Login v3.1.0 resolved to a641126d1b8aa4d1fa005f4f92df94a3a4c4c906,
CLI used the existing system-assigned managed identity, OneDeploy succeeded
on the dev slot and the Node 20 deprecation warning was absent. Runner
2.338.2. The maintainer approved moving on; exact individual health/config
and GUI observations were not reported. No production deployment.

## Patch 13A – Harden the full-result download contract

### Investigation and approved direction (2026-12-17)

Preparation source matches the entire dev tree at `63cf3d6` (tree
`c84acf065b8ef26d6f2fc1aeec99098bc93d5225`, 125 tracked files).
The sister service at `8a6dba09fecf922991527c5f16329e791792a82c`
retains completed results and reuses a completed job in the open page.
Klarspråkshjälpen previously uses FileResponse with background deletion;
local isolated synthetic tests reproduced HTTP 200 for a complete file,
deleted after the response, and HTTP 206 for Range bytes=0-31 (32 bytes,
not a ZIP), which also deleted the whole file. A subsequent GET failed;
unknown jobs returned an ambiguous HTTP 200 JSON error. A server-side
response completion is not proof of receipt or saving by the browser.

The maintainer approved 24-hour result retention, no deletion on regular
download, no application-level encryption, and the sister service's manual
repeat-download concept. The revised plan keeps original/diagnostic immediate
deletion and one-hour abandoned-original fallback; only completed result
files and sanitized companions will use the 24-hour period from publication.
Access must not renew this period. No durable result/job browser storage,
job history, acknowledgement protocol or new modellanrop. 13A addresses
integrity first; 13B will change the retention contract and 13C the GUI.

### Implementation and regression gate

- Canonical UUID4 check before resolving result paths for status/download;
  arbitrary Windows/POSIX path components are not accepted. The existing
  unknown-job status polling contract (202) is unchanged.
- All Range requests (including malformed/If-Range) return fixed HTTP 400
  before file access; no 206 download or deletion is possible through this
  endpoint. Known failed jobs keep safe 500 review reasons, including failed
  outcome without an error string. Pending returns 202, unavailable/invalid
  ID/mismatched or conflicting publication 404, invalid/incomplete ZIP 500.
  Delivery failures use a fixed error catalogue and do not claim a new review
  failure. Rejected requests do not delete files; no paths or raw exceptions
  in the response. Both successful and error download responses have no-store
  and Accept-Ranges none.
- Check the published ZIP before transfer: a regular nonempty file, unique
  member names, nonempty [Content_Types].xml, _rels/.rels and word/document.xml,
  no encrypted required parts, per-member CRC and unchanged size/mtime/identity
  during validation. No extraction/XML parsing; not a full OOXML schema or
  Word-visibility check. CRC adds local read/decompression work. FileResponse
  still streams the validated path; a concurrent cleanup during sending may
  interrupt it, not a guarantee of filesystem stability through delivery.
- Only full HTTP 200, exact DOCX media type, matching complete/partial outcome,
  no Content-Range and matching positive integer X-JBG-Result-Size vs decoded
  blob.size trigger the browser download. This does not verify the ultimate
  OS save. Partial review still uses HTTP 200 and distinct suffix and warning.
  Do not display raw exceptions, response bodies or job URLs on download errors.
  Release object URLs after a short delay, not a persistent browser retry cache.
- 13A retains immediate deletion after successful full server response and all
  existing one-hour cleanup settings; it does not pretend a failed transfer
  can always be retried yet. No model, Word rendering, dependency, workflow
  or VERSION change (1.2.4).

New focused isolated tests exercise full complete and partial packages with
and without job memory, valid/malformed ranges, no-access guards, safe error
responses, conflicting/missing/pending/failed results, corrupted ZIP/CRC and
I/O failure, and unchanged immediate deletion. The Node mock-DOM tests exercise
HTTP status/media-type/outcome/size mismatch, interrupted body, correct full
results and object URL release. Run full pytest and Node GUI tests (where
available) before committing; use a local non-sensitive DOCX for practical
normal download if possible. No merge to dev until 13D; retain feature branch.


## Patch 13B – Fixed 24-hour retention of published results

Preparation is based on the pushed 13A commit
`0d317972fbba94aaf89db7ebbccba59d2bb74f26` on
`feature/repeat-downloads`. It is one commit ahead of the previously verified
dev tree; all nine changed blob hashes match the locally tested 13A patch.
The maintainer reported full pytest and practical GUI success before pushing.

- Publication still stages the renderer's DOCX in RESULTS_DIR, writes only
  the sanitized companion, and atomically renames the DOCX to its distinct
  complete/partial name. Set the staged DOCX mtime to the service clock
  immediately before final rename, even when shutil.move preserves an older
  renderer timestamp. Timestamp/rename failure is a publication failure and
  triggers existing failure cleanup. Failure to save the optional companion
  does not hide a valid result.
- The authoritative deadline is DOCX mtime + 86400 seconds, inclusive
  at expiry. No download/access/status operation writes or touches mtime.
  No new manifest, document content, API key, browser storage, user history,
  application-level encryption or model call. No workflow/dependency/renderer
  change. VERSION remains 1.2.4.
- Keep the 13A exact full HTTP 200 response, outcome and size headers,
  canonical UUID4, Range rejection, package verification and safe errors.
  Remove FileResponse's deletion callback entirely. Repeat and parallel
  requests read the same published file and leave it (and its companion)
  untouched. Status/download use the filesystem even after job memory is
  pruned or lost. Check expiry before ZIP validation and again afterward;
  reject a changed publication's identity, length or timestamp.
- Known failed/pending jobs keep their existing safe responses; status now
  also checks an explicit failed outcome. An expired or missing completed
  result uses the safe unavailable delivery error rather than a new model
  failure. Unknown status stays 202, e.g. for an unfinished job on another
  instance. No-store applies to status as well as download. After expiry
  no companion details are served, even if removal has not happened yet.
- Separate result cleanup from the one-hour upload/diagnostic and 30-day log
  cleanups. Only recognized published complete/partial paths and their
  sanitized companion use the 24-hour result deadline. Pending, orphaned
  companion and unrecognized files still use the one-hour fallback. The
  companion follows the result's expiration, independent of its own mtime.
  Conflicting complete/partial publications are never downloadable; if
  either expires, remove the newer first so failed cleanup cannot accidentally
  make a still-unexpired ambiguous sibling deliverable. A removed result does
  not become deliverable through metadata. Cleanup logs use fixed messages.
- The existing one-hour finished-job / 24-hour unfinished-job memory pruning
  measured from creation, original/diagnostic immediate deletion (debug
  opt-in), 10-minute cleanup timer and cleanup at upload remain. Expired files
  are unavailable even after a deletion error; physical cleanup retries on
  later runs. Files already published before 13B use existing mtime, rather
  than receiving a renewed lifetime. A result can disappear earlier if
  storage is lost; no new Azure persistence guarantee. An already-admitted
  transfer can cross the expiry boundary or be interrupted by cleanup.
- The current GUI still initiates the original automatic download; manual
  re-download/retry on the current page is intentionally deferred to 13C.

Regression coverage uses synthetic DOCX files and isolated mocked model
clients. Check repeated complete and partial bytes, expiry at the exact
boundary and after ZIP validation, memory loss/pruning, unchanged mtime,
companion expiry tied to publication, expired files with failed deletion,
concurrent downloads, conflict cleanup, one-hour abandoned artifacts,
publication timestamp/rename failures and existing runtime isolation.
For local acceptance, run full pytest; then review a non-sensitive test DOCX
in the GUI and verify a second GET of the same job returns the same bytes,
with no new model call or timestamp change. No merge to dev until 13D.


## Patch 13C – Repeat and retry the same result in the current GUI

Preparation uses the pushed 13B commit
`6dc390a27ed87c3920d310c4c0cdfaf350cee62a`
on `feature/repeat-downloads`. All seven changed blob hashes match the
locally prepared patch, one commit ahead of 13A. Maintainer reported
all local checks green before pushing.

- Initial form submission and polling remain asynchronous and perform the
  original automatic download when a complete/partial outcome is confirmed.
  Only these confirmed outcomes populate a single current-result record
  (job ID, original filename, outcome, sanitized details) in page memory.
  Do not persist result IDs, documents or new preferences. The existing
  API key behavior is unchanged.
- The existing button changes from submit to type=button; after success it
  reads Ladda ner igen, after transient delivery failure Försök ladda ner
  igen. Reuse the same 13A full HTTP 200 / MIME / body-size / outcome
  validation function; no upload, new model call, result regeneration,
  persistent byte cache, or extension of the 13B expiry.
- Disable the button and set aria-busy synchronously before every download
  to avoid duplicate attempts, including the first automatic transfer.
  Form settings stay locked. A separate submission guard prevents Enter,
  duplicate submit events and new review starts after any possible job
  start. Only an authoritative preflight rejection restores the original
  submission state. No new retry path for failed/uncertain reviews.
- Keep the failure-only modal design: full successful result no modal;
  partial result shows the warning and retains the partial filename on
  every download; retryable transfer failure shows a fixed prompt to
  retry. Distinguish an authoritative HTTP 404 with
  download_result_unavailable from arbitrary proxy/network errors. On the
  authoritative response clear the result reference, disable the button
  and explain that the result may have expired or disappeared. Polling
  recognizes the same fixed unavailable response. No raw proxy text is
  shown. Status requests now also explicitly request no-store.
- No server/retention/model/renderer/dependency/workflow/VERSION change
  (1.2.4). A reload resets page-local download state; no result history
  or resume protocol. The existing CSS, template layout and modal remain.

The dependency-free Node regression now executes the full frontend
script with a fake DOM and mocked HTTP routes. It exercises the real
submit and click handlers, one POST followed by repeated GETs for the
same result, filenames, popup, busy states, duplicate clicks/submits,
network/body/status/outcome errors, retry, authoritative vs arbitrary
404, unavailable status, known preflight rejection and uncertain/failed
review lock. The ordinary Python suite contains a static GUI contract
check for environments without Node. Real native browser/Word
behavior still needs a practical local check. Keep the feature branch
through the 13D release gate.


## Patch 13D – Release 1.2.5

### Accepted local development and scope

13D is prepared on the exact contents of the pushed 13C commit
`792a7b11502d0abcb975455d17e0e4dff6b713ff` on
`feature/repeat-downloads`. GitHub comparison shows it is one commit
ahead of 13B, with all six changed blob hashes matching the locally
prepared patch. The previous accepted dev base is `63cf3d6` (1.2.4).

- 13A (`0d317972fbba94aaf89db7ebbccba59d2bb74f26`): reject partial
  HTTP byte transfers and validate result ZIP, exact HTTP 200, review
  outcome and expected decoded byte length. Maintainer reported local
  full pytest and GUI success.
- 13B (`6dc390a27ed87c3920d310c4c0cdfaf350cee62a`): remove deletion
  after normal download; fixed expiry from published DOCX mtime, same
  deadline for sanitized companion, no access renewal. Maintainer
  reported all checks green following the local test instructions.
- 13C (`792a7b11502d0abcb975455d17e0e4dff6b713ff`): initial automatic
  delivery, manual repeat/retry on the same page, fixed unavailable
  message and disabled button after recognized unavailable 404.
  Maintainer reported full pytest passing and confirmed GUI testing.
  At preparation, offline checks passed: 416 unittest cases (one native
  Windows PowerShell test skipped), 220 direct/parametrized cases and 38
  JavaScript fake-DOM cases. These are not counts from the maintainer's
  real full pytest run. Exact Windows counts, separate manual partial/
  offline-retry/expiry observations and Word build were not supplied.

13D is documentation/version only (1.2.4 -> 1.2.5):
BACKLOG.md, IMPLEMENTATION_NOTES.md, README.md and VERSION. No model,
rendering, safety-guard, test, dependency, deployment or retention changes
beyond 13A–C. In particular no new application-specific encryption,
browser persistence or delivery-acknowledgement protocol. Server-side
expiry rejects new requests after 86400 seconds; actual deletion occurs
on the existing cleanup schedule and may lag if the service is stopped
or deletion fails. Restart/storage loss can remove a result earlier.
The unchanged one-hour original/diagnostic fallback and 30-day log
policy remain.

### Release gate and dev acceptance (original checklist)

Follow the README 1.2.5 checklist before and after the merge. Run the
full local pytest suite with skip reasons, optional Node regression,
review the intended paths and VERSION. Reuse approved 13A–C practical
observations and complete any missing repeat download and Word checks.
Merge only to dev after local acceptance; check the real Linux Actions
run including packaging/digest and Azure Login/OneDeploy, /healthz,
/config and deployed GUI/Word repeat download. Record actual observed
results and the exact dev SHA/run URL before deleting the feature
branch. Production promotion is not authorized by patch 13D.

### 1.2.5 dev acceptance recorded (2026-12-17)

The merge commit is `fb6e593298074fd4617ac354db51eda4956e2a87`
(VERSION 1.2.5). [Actions run 50072521538](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50072521538)
completed both build and deploy successfully. The fresh Linux test gate
reported 636 passed, one skipped (individual skip reason not printed),
and 396 subtests passed. The archive contained 126 tracked files plus
fresh build_info.json; artifact download, digest/ZIP verification,
Azure Login v3.1.0 (system-assigned managed identity), and OneDeploy to
dev succeeded, with no observed Node 20 deprecation warning.

The maintainer confirmed the deployed version behaved as expected.
13A–C local test and GUI approvals were previously recorded. Separate 13D
Windows counts, exact health/config responses, Word build and observations
for each offline-retry/expiry case were not supplied. These are not claimed
as individually verified. Dev acceptance is closed on the reported and CI
evidence; additional practical evaluation precedes a separate production
promotion decision.

### Documentation-only backlog cleanup and plan for patches 14–16

Reconcile release history, the current retention/retry contracts and the
implemented word-level rendering/global-review work. Prioritize proven
local/global duplicate comments (G3.3b), then inventory and safe support
for Word content controls/template boundaries, then targeted GUI usability
informed by pilot feedback and the sister service. Patch 14 must prove
that a relevant local correction actually rendered before suppressing a
global error comment; preserve the comment whenever proof is missing.
No runtime implementation, new dependency, workflow, prompt, VERSION or
production change in this planning patch. Use a separate feature branch
to avoid inadvertently redeploying dev while 1.2.5 is under evaluation.

## Patch 13E and production acceptance of 1.2.5 (2026-12-18)

The compact edit-level tooltip patch removed two common paragraphs and
their obsolete CSS/ARIA references and adjusted the GUI regression,
retaining the dynamic level-specific description and all review logic.
The maintainer confirmed local tests and GUI success. Final dev merge:
`8170d5d74fa0a430aa39391721ef84edf4b8519f` (VERSION 1.2.5).
[Actions run 50251325615](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50251325615)
successfully built and deployed dev; maintainer reported positive practical
results. Prod was fast-forwarded from 1.1.1 (`7d5ab9e`) to the exact
same tested commit.

[Prod Actions run 50252187734](https://github.com/slimebob1975/JBGLangImprover/actions/runs/50252187734)
passed build and deployment. The Linux runner reported 636 tests passed,
one skipped (individual reason not printed), and 398 subtests passed.
Packaged 126 tracked files plus fresh build_info.json, verified digest
and ZIP, completed managed-identity Azure Login v3.1.0 and OneDeploy to
the prod slot. No observed Node 20 deprecation warning. The maintainer
confirmed the deployed production service worked as expected. Separate
health/config responses, exact Word build and individual repeat-download
or other manual feature-specific observations were not supplied.
Dev and prod are identical at 1.2.5; release acceptance is closed.
No additional production operation is part of the next planning patch.

## Patch 14-Plan.1 – Prioritize selectable local prompt instructions (2026-12-23)

Source: the supplied dev ZIP and GitHub dev both represent commit
`8170d5d74fa0a430aa39391721ef84edf4b8519f`. The two communicator documents
"Grundprompt för klarspråk" (187508, three pages) and "Grundprompt för
format och textleverans" (187510, one page) motivated the maintainer's
approved revised scope. The comparison with JBGtranscription dev 1.3.0
covered the policy catalog, backend resolution/validation and modal
editor (README, policy/prompt_policy.json, src/JBGPromptPolicy.py,
main.py, static/index.html and static/javascript/script.js).

The previous backlog plan is superseded, not erased: new 14A–E covers
common locked policy, selectable IAF-standard and communicator pilot,
compact editor, named browser-local save/import/export, and verification/
release (candidate 1.2.6). Former patch 14 (G3.3b) moves to 15, former
15 (content controls) to 16, and remaining former 16 usability to 17.
The historical numbering above refers to the original 14-Plan.

In the 1.2.5 code, load_prompt_parts in app/main.py reads the locked
role/JSON contract around the editable policy in policy/prompt_policy.md.
The latter still contains protected-name/title/reference/template and
fixed terminology instructions; previous tests pinned that placement.
The level instruction and model assessment are added later in the
pipeline. Patch 14A must isolate common rules without weakening the
code-level validation/guard/planner/renderer contracts or implying that
a locked model instruction guarantees correctness. Preserve IAF-standard
as the default, with no deliberate change of its editorial preferences;
record and compare any prompt assembly differences after extracting the
shared rules. Keep global review fixed. Use the language PDF as a
separate pilot after adapting generation-oriented language to anchored
local edits; only compatible parts of the format PDF inform locked
delivery rules, never remove existing Word formatting or motivations.
The full approved implementation/test plan is in BACKLOG.md.

14-Plan.1 changes BACKLOG.md, README.md and IMPLEMENTATION_NOTES.md only.
No source, policy, GUI, tests, dependencies, workflows or VERSION changes.
Use the prompt-variants feature branch for implementation; no automatic
merge, deployment or prod promotion.


## Patch 14A – Common local prompt contract (2026-12-23)

Base: feature/prompt-variants at
`975c812b6faeca91ae5907ccbb63ae5b85e047af` (14-Plan.1). VERSION 1.2.5.
The actual previous combined policy (before level and model assessment
suffixes) is preserved in tests/fixtures/local_prompt_baseline_1_2_5.txt.
The locked role and original input/output/JSON/motivation contract are
unchanged. The IAF editorial goal, style, tone and perspective remain
verbatim; terminology (correcting the typo arbetslöshetkassorna),
protected names/titles/references/templates, threshold, scope and
conditions for larger rewrites have moved into the canonical suffix.
Explicit priority, precision, input-as-data, exact local anchoring,
preservation of existing Word formatting and no extraneous delivery
text clarify the common contract. These format rules are the compatible
parts of the communicator's format instructions, not a requirement to
strip existing formatting or explanations for edits. The full language
pilot and prompt catalog are deferred to 14B. The changed order and new
wording can affect real model output; frozen proposals test technical
behavior, not model equivalence.

JBGPromptPolicy strictly parses the canonical three-section policy and
assembles it server-side for uploads and both CLI entry points. Marker
injection is rejected; this is format validation, not a promise of
general prompt-injection immunity. The unreferenced malformed legacy
policy template is now an editable-only example. CLI custom marked
files contribute only editable content; plain files contribute their
text, with optional additions before the locked suffix. Old HTTP clients
with omitted/blank text retain empty editorial semantics until 14B.
Common edit-level guardrails now also apply without a selected level;
there is still no profile/assessment of a nonexistent level. Existing
global review, deterministic checks, planners and renderer code are
unchanged. No extra model call, GUI change, workflow or dependency change.

Regression coverage checks baseline text, precedence/structure, rejected
markers, HTTP and CLI assembly, legacy/no-level behavior and frozen
allowed/protected proposals in both Word modes. Local maintainer full
pytest, actual GUI/Word smoke test and later comparative real model
evaluation remain acceptance gates. The 1.2.5 dev/prod deployments
remain untouched.


## Patch 14B – Server-owned prompt catalog (2026-12-23)

Base: feature/prompt-variants at
`19bcf56b70e2456e30fafb234e14d480a3c409f0` (14A). The maintainer confirmed
pytest and practical GUI testing passed, then committed/pushed; exact
counts and individual Word observations were not provided. VERSION 1.2.5.

Catalog schema 1: policy/review_prompts.json contains stable ids, Swedish
labels/descriptions, variant versions, one default id and source files.
The IAF-standard editable text remains byte-for-byte unchanged in
policy/prompt_policy.md. The new pilot
policy/prompt_kommunikator_klarsprak.md adapts the communicator's three-page
"Grundprompt för klarspråk" (187508) to anchored review: target audience,
natural sentence variation, cohesion, supported explanations, terminology,
tone, factual precision and quality check. No whole-document rewrite,
structural editing, unsupported explanations, extra prose or new model
call. The format document (187510) informed the common policy in 14A;
there is no new format variant. Both editable variants and the common
contract start at version 1.0 and are versioned independently.

JBGPromptPolicy validates the entire catalog (including all referenced
editorial files, unique ids/labels/sources, canonical default, path and
marker checks, schema/version and text budgets). GET /review_prompts
exposes only editable texts and known metadata plus the authoritative
limit; legacy GET /get_editable_prompt/ uses the same resolved default
and keeps its response shape. Catalog errors return safe 503; neither
success nor error responses are cached. POST /upload/ accepts optional
prompt_id and existing editable_prompt, resolving once before model
metadata preflight/job creation. Explicit invalid/blank ids, duplicate
form fields, invalid controls, marker injection and over-limit text are
rejected with the existing safe upload_prompt_invalid code; catalog
errors use upload_unavailable. No custom text/name in prompt logging
or run summary. The prior 14A legacy empty/missing override behavior
intentionally changes to IAF-standard default, while non-empty legacy
overrides remain IAF-based. Overrides use exact normalized text
(trim + normalize newline, preserve interior whitespace), compared
with the selected standard for customized status. No silent truncation.
The actual model level and assessment suffix are appended as in 14A.
CLI file-based use remains unchanged; CLI has no web catalog metadata.

The server override limit is 12,000 Unicode code points before trim;
validate effective system prompt <= 24,000 characters including
level/assessment. Existing estimated 8,000-token chunker counts four
characters per token, so reserve 8,000 estimated document characters.
Current maximum at level 100 and full-length override is 23,647 chars.
A 20,000-character override would leave too little document space;
14C–D must reuse the 12,000 limit. This does not guarantee actual token
counts or change oversized single-element handling.

RunSummary and "Om klarspråkningen" record trusted variant id, label,
version, policy version and customization plus existing app/build info.
Existing output/gallring/global review/guards/renderer unchanged
(except about-section metadata). GUI layout unchanged; old fetch
handles an invalid catalog response without inserting undefined text,
and safe rejection wording covers invalid choice or size. Tests verify
all level boundaries, malformed manifests and requests, no preflight/
job/log on rejects, unchanged deterministic protected proposals in
both Word modes, submission snapshot and metadata in actual mock-rendered
Word and run summary, and safe retry in the existing GUI.
Live model quality and actual Word/GUI verification remain acceptance
gates; selectable GUI is 14C. Dev/prod remain accepted 1.2.5.


## Patch 14C – Compact prompt selector and editor (2026-12-23)

Base: feature/prompt-variants at
`26199e23ee88bd0c62001a0e01ddd729d900b636` (14B). The maintainer confirmed
pytest and practical GUI testing passed, then committed/pushed; exact
counts and individual Word observations were not provided. VERSION 1.2.5.

The pilot's visible label is now "Kommunikatör standard" per maintainer
request. The stable id remains kommunikator_klarsprak and variant
version 1.0; only label metadata changes. Neither editorial text nor
the common policy is changed. The catalog remains the source of labels
for GUI, run summary and "Om klarspråkningen".

The existing local prompt textarea is replaced with a labeled select,
variant description, applied/custom status and edit button. The new
static/javascript/prompt-editor.js controller validates the complete
public catalog before enabling review, starts at IAF-standard on each
fresh page, renders metadata as text, and keeps the selected/applied
state separate from the temporary draft. Klar validates and applies;
Avbryt, Escape, backdrop and native close retain applied state.
Reset restores only the selected variant's standard in the open draft.
Switching away from an applied customization requires an explicit
native confirmation dialog; the main selector is inert while the
editor is open. Native dialogs sit outside the upload form, use
accessible names, focus restoration, bounded iframe-viewport sizing
and internal scrolling. No browser prompt storage until 14D.
Existing API-key read is tolerant of unavailable localStorage.

Submission sends the stable selected id, the two expected version
fields and an override only for a valid applied customization. The
server verifies both expected versions if either is supplied, rejecting
stale versions with safe upload_prompt_stale before preflight. Existing
clients may omit both; legacy fields/semantics and CLI remain
compatible. UI recognizes the confirmed pre-job code and restores
the prior selection and instruction; normal/uncertain reviews keep
prompt controls locked even after delivery. No new model call,
rendering/guard, retention, edit level, or global review changes.
The unused submit_old event handler (which referenced the removed
textarea and predated the job protocol) is removed.

Regression cases exercise actual JS handlers in the dependency-free
fake DOM: pending/malformed catalog, standard/custom choice, draft
validation including Unicode lengths, apply/cancel/reset/backdrop,
switch-confirmation, focus calls, snapshot submission, version errors,
locked prompt controls and safe retry/repeat-download. Python tests
check API version guards and template wiring. Physical browser/iframe
rendering and native keyboard behavior still require practical testing:
the local headless Chromium executable was unavailable; no visual
browser, live model or actual Word check was completed here.
Dev/prod remain accepted 1.2.5. Named saved instructions/import/export
are deferred to 14D.


## Patch 14D – Personal prompt library (2026-12-23)

Base: feature/prompt-variants at
`55ed71a85346199b69d1317ea8568b7839387f80` (14C). The maintainer
confirmed full pytest and successful practical GUI testing, committed
and pushed 14C, and requested a slightly wider popup. VERSION 1.2.5.

The modal now has a collapsed personal-library section, not another
main-form selector. Maximum editor width rises from 660 to 720px
with viewport margins and mobile layout. Explicit save-as, load,
confirm-update/rename, confirm-delete, export-all and confirm-import
are implemented in prompt-library.js. Switching a dirty draft to a
saved instruction requires confirmation. Draft reset uses the current
standard of its originating built-in, detaching the saved entry but
never overwriting it. Cancel/Escape/backdrop do not apply the draft;
explicit saving/import/deletion are already committed to the local
library. No auto-save, automatic selection or automatic application
on page load. Current page review locking remains unchanged.

Storage key klarsprakshjalpen.saved-prompts.v1, format
klarsprakshjalpen.saved-prompts, schema_version 1. Strict envelope
and record fields: opaque random id, unique name (NFC, case-insensitive),
base_id, base_version and normalized text. Known catalog ids and valid
version syntax required; differing base versions remain provenance and
are disclosed when loaded. The current server catalog versions are
still used for submission. Saved names/ids and library envelope never
enter the review request. 20 records, 60 code points per name, server
12,000-code-point text limit, 1 MiB UTF-8 file/serialized size limit.
No hidden locked policy, keys, documents, job state or result data
are added. Explicit editorial text can itself contain private content:
GUI warns not to store it, browser storage and exported files are
plaintext. No account synchronization or server storage.

Import validates the entire file and combined library, rejects malformed
UTF-8, JSON/schema errors, unknown base ids, duplicates/conflicts and
oversized libraries; explicit confirmation adds all or none. Async
file read is scoped to the current editor session and read token.
Untrusted names use textContent, not HTML. Malformed/unavailable
storage disables library actions but leaves ad hoc edits functional;
failed writes do not replace the in-memory snapshot. Before write/load/
export, a fresh storage read rejects a changed snapshot; localStorage
is not a transactional multi-tab database, so simultaneous writes
cannot be made fully atomic across tabs. No storage clearing or
automatic repair. Server policy, API, Word output, global review,
retention, workflow and VERSION unchanged.

Node fake-DOM regressions exercise existing outcomes/downloads/editor
and new explicit saves, cross-variant/old version loading, updates,
deletion, discard confirmation, import/export, validation, capacity,
cancelled async reads and storage failures. Python static checks
verify wiring and separation from the upload form. Actual browser
storage, iframe layout, JSON download/import and Word/GUI testing
remain maintainer acceptance gates; no real API call or deployment.


## Patch 14D.1 – Simplified personal prompt actions (2026-12-23)

The maintainer confirmed full pytest and successful practical GUI
testing of 14D, and requested a more compact personal-instructions
section. It now contains only list/load/delete/import/export controls;
the name of the linked instruction (or Ej sparad) and action feedback
are displayed below the prompt. Spara and Uppdatera sit between reset
and cancel. Spara opens a separate modal for the new name, accepts
Enter (except during composition), keeps validation/write errors in
that dialog and supports cancel/Escape/backdrop without persistence.
The existing nested confirmation dialog is reused with a name-entry
mode. Privacy information is shown before a save/import.

Both write actions require valid modified text as compared with the
linked saved text or the built-in standard. Update additionally requires
a linked stored record, whether just saved or previously loaded, and
preserves the record's name. Merely highlighting another record does
not redirect Update; the name displayed below the draft identifies
the target. A previously applied but unsaved customization can be
saved when the editor is reopened. Reset detaches the link; reverting
to the comparison text disables the write actions. Save-as creates
a new record rather than replacing an old one. Only Klar applies
the draft to the review; storage key, schema, bounds, import/export,
server prompt policy, Word rendering and VERSION are unchanged.
Any in-flight import is invalidated on opening a new nested dialog.

Regression coverage includes button state and reversion, new-name
popup validation, cancellation, Enter/composition, persistence,
updates targeting the linked rather than highlighted record, save-as,
and asynchronous import interaction. Practical browser layout and
keyboard tests must be repeated by the maintainer. Apply to the exact
14D file state before committing the combined change (or to the exact
committed equivalent).


## Patch 14D.2 – Applied personal instruction name (2026-12-23)

Base: 14D/14D.1, feature/prompt-variants at
`627a66c2bbc079108475226ce6be85a0bb73814f`. Maintainer confirmed
full pytest and successful practical GUI testing of both patches.
At the maintainer's request the main form status now shows
Anpassad: [name] for an explicitly applied named personal instruction.
Capture the name and whether the draft differs from its stored text
in the applied page-memory snapshot at Klar, not during loading,
saving, highlighting or changing a draft. Append (ändrad) if the
applied named text differs from its saved text. An unnamed edit
still displays Anpassad instruktion; resetting to the built-in and
applying or switching variants removes the name. Cancel preserves
the applied snapshot. Deleting a record does not change the snapshot
until Klar applies the now unlinked draft. Old named records with
standard-equivalent text retain the name but do not send an override.
Names are rendered as text and never transmitted in submission data.
No storage schema, policy, API, Word output, workflow or VERSION
changes. Regression tests cover the applied name, unsaved edits,
save without apply, reversion, deletion, switch, and submission.


## Patch 14E – Release candidate 1.2.6 (2026-12-23)

Base: feature/prompt-variants at
`569abf1380ef616579c8f9f7d9c6285fffaf682d` (14D.2).
Maintainer confirmed full pytest and practical GUI testing of 14D.2,
committed/pushed. Individual test counts and detailed Word observations
were not reported. Prior 14A–D.1 user confirmations are recorded above.

VERSION 1.2.6; accepted dev and prod remain 1.2.5 at
`8170d5d74fa0a430aa39391721ef84edf4b8519f`. The 14E patch itself
changes documentation, VERSION, regression tests and an opt-in
comparison tool only. No application, prompt policy, GUI, data
retention, dependency, packaging or workflow change beyond version.

The frozen release matrix passes the same seven local proposals and
one global finding through the actual current model-message, filter,
planning and DOCX-rendering pipeline with mocked responses. Eight
paths: frozen 1.2.5 baseline, legacy omitted/blank/custom, IAF
standard/custom and Kommunikatör standard/custom. Sixteen level
settings (None plus five representative in-band levels and all
boundaries/endpoints), two Word modes = 256 cases. It checks full
local system message, selected level/profile and assessment suffix,
unchanged global system/user inputs, one local and one global call,
complete coverage, one accepted/planned/applied safe change, no
alteration of legal/template/semantic/name or missing/ambiguous
anchors, original bytes and accept/reject text projections (simple
markup's deliberate separator is excluded from the projection),
global and local comments as appropriate, DOCX ZIP integrity and
trusted variant/policy metadata without raw overrides. The deployed
1.2.5 global policy source blob was verified against GitHub at the
accepted SHA: cc568e2fd125f60904869e8df095214f8227e2d6. Its system
message SHA-256 is pinned in the regression test.

The optional scripts/compare_prompt_variants.py implements a
matched live experiment with frozen 1.2.5 baseline and the two
standards on the same current rendering/guard pipeline, not a
previous-binary performance comparison. Dry run by default;
3–5 distinct approved non-sensitive DOCX inputs, fixed model,
level and temperature; 2 repetitions by default, order rotated.
Explicit --run --confirm-non-sensitive and metadata preflight
required. Uses a hidden key prompt or process-local environment key,
never persists it; local output only outside the repo, source copies
and intermediate files temporary; debug text/capture disabled.
Stores hashes, metadata, counts, coverage, token usage, elapsed
seconds and actual result/summary. Stops at the first incomplete
review; no automatic continuation or silent substitution. Six
offline tests check planning, dry run, consent, preflight, failure
and mocked real pipeline output. No actual model call has been made
by patch preparation or test suite. Live comparison and manual
Word/GUI/iframe checks are separate from synthetic regression tests.

Release acceptance remains open: full Windows pytest and practical
candidate smoke test, live paired quality observations (no automatic
quality or billing claim), exact dev Actions build and deployment,
health/config/version and real Word/GUI verification. Follow README
checklist. Retain feature/prompt-variants until dev acceptance.
Prod promotion is a later separately authorized action.
