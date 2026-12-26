# Scientific data and session integrity review — 2026-12-26

Baseline: main at 41ad0c37d5a49a7bfb3af6b382d7cd6f654909ba.
The separate draft [PR #11](https://github.com/garethbeaumo/originlab-mcp/pull/11)
at c3827614fe188d069d049edbafd1b1e4508d1262 corrects worksheet sort/clear
return contracts and session enumeration. It is not merged or superseded here.
Issue [#12](https://github.com/garethbeaumo/originlab-mcp/issues/12) remains open.

### Integration with PR #11

Git three-way merge simulation produced exactly one conflict, in
clear_worksheet. In a separate detached test worktree, retain #11's inclusive
range validation and native zero-return check; run bounds validation first,
then preflight with the same live backend and then clear within a single
manager callback. Remove #11's separate bounds/preflight dispatch. The
system.py changes merge automatically. The combined worktree (both branches
plus that resolution only) passed 583 tests (75% coverage), Ruff and Mypy.
No integration commit or change has been pushed to PR #11. The separate
draft from main still needs its own Windows acceptance.

## Changes and evidence

| Risk | Change | Evidence / limitation |
|---|---|---|
| P0: destructive calls can save project A, then mutate same-named worksheet in project B | Move preflight into the same serialized manager dispatch as typed destructive operations and confirmed destructive LabTalk. Check deadline after connection and preflight; no late mutation if a slow precondition used the budget. | Deterministic two-project fake reproduces the interleave; event-based timeout tests wait until the old call finishes. Not a transaction with the Origin UI. |
| P0: explicitly read-only project can reach implicit/periodic in-place save | Remember an explicitly opened read-only path and block overwrite; allow explicit Save As at a different path. Strict preflight fails closed. | Fake records save destinations, confirms original untouched and save-as works. Native read-only metadata for manually opened sessions is not established. |
| P0: typed nonlinear fit inputs enter OriginPro LabTalk strings | Validate function and parameter identifiers, finite numeric values (boolean fix/unfix flags remain allowed), and worksheet column ranges before constructing the fit. | Locked OriginPro 1.1.15 source interpolates these fields in GetFDFAsXML, nlbegin and tree assignment. Malformed inputs are rejected before native fit calls; not a LabTalk sandbox. |
| P1: valid linear Y-error index zero silently lost | Pass its nonempty short column name to the native API, preserve requested index in data. | Locked SDK LinearFit.set_data uses a truthiness check for err; fake tests assert a nonempty argument. This does not validate the native weighting method or numerical weighting. |
| P1: nonempty nonlinear result reported as converged even on failure | Decode documented fitstatus; preserve parameters, raw tree and report range for diagnosis; error on known failures/unreliable results, distinguish unknown status, sanitize nonfinite values to JSON null. | Official status code documentation and stdio tests; convergence is not a guarantee of model quality. |
| P1: pasted delimiter/quoted fields become extra rows/columns; sample IDs are silently converted | CSV-aware parsing for single-character delimiters; keep strings with leading zeros, large integer lexemes and explicit text_columns. Validate malformed input before mutation. | Tests assert exact cell values sent to fake Origin. Native worksheet storage/readback for digit-only text still requires acceptance. |
| P1: duplicate CSV headers lose distinct measurements in name-based readers; write failure overwrites good file | Unique deterministic headings, include units for collided columns; optional include_units for all; exact column metadata returned. Write via temp file in destination directory, replace only after success; avoid repeated COM cols access in row loop. | DictReader verifies all original values (V and mV); test generated-heading/fallback collision and failure preservation. Still reads whole columns to memory. |
| P1: Origin exit exceptions appear as successful close | Propagate error; clear uncertain connection state instead of reporting confirmed close. | Fake exit exception returns failure. A returned native exit call is not independently verified OS process termination. |
| P2: nonfinite dispatch timeout/autosave interval reaches platform timer primitives | Invalid NaN/infinity uses existing default policy, keeping off/0 behavior. | Deterministic configuration tests. |
| Test fidelity | Fake attachment no longer replaces OriginManager.execute; tests exercise production locking and deadline paths against FakeOrigin. | Real stdio host still uses production registration and SDK ClientSession. |

## Compatibility notes

- Existing tool names, positional parameters, successful payload keys and the
  protocol JSON text envelope are retained. Additional optional fields:
  import_data_from_text(text_columns=[0]) and export_worksheet_to_csv(include_units=True).
  Columns use zero-based indices. Single-character separators use CSV quoting;
  multi-character separators retain literal splitting. Header-only text now
  returns an input error instead of silently importing a header as data; blank
  framing lines are ignored, quoted line breaks and trailing empty fields kept.
  Ordinary numbers are numeric; leading-zero and unsafe integer literals are
  passed to the native API as strings. Use text_columns for IDs even if their
  lexical spelling is otherwise a valid number. Neither CSV nor a spreadsheet
  consumer's independent type inference guarantees lossless round-trip.
- Unique CSV headers are unchanged by default. Only collisions are renamed;
  original index, long name, short name, units and final header appear in
  column_metadata, and the response warns about collision handling.
  include_units=True appends units also to unique headings.
- Known nonconvergence/unreliability now returns ok:false / isError:true with
  diagnostic data and warnings. If the native result has no recognized status,
  ok:true means a result was obtained, not that convergence was established;
  check data.fit_status.converged. Raw nonfinite float values become null,
  and nonfinite fitted coefficients are rejected. Custom function and
  parameter names must be plain identifier tokens; scripts or strings are
  not numerical parameters.
- Required in-place autosave still blocks destructive changes if the current
  project lacks an authoritative writable path or saving fails. Explicitly
  opened read-only projects require a different save path. Existing warn mode
  can continue after a skipped/failed save and returns the reason. In-place
  saving is not an independent backup. If a native call has already started,
  soft timeout still cannot cancel it: inspect the actual project before retry.

## Source contract checks

Downloaded the exact wheel named in uv.lock, OriginPro 1.1.15, with
SHA-256 85f3555a5386af6af5975bc61f96194aacd4f18bf984b579f3c51991143772a5.
Reviewed analysis.py, worksheet.py, utils.py, project.py and config.py without
importing the Windows COM package. Relevant official docs:

- [NLFit API and result/report order](https://docs.originlab.com/originpro/classoriginpro_1_1analysis_1_1NLFit.html)
- [NLFit status codes](https://docs.originlab.com/origin-help/nlfit-result-fitstatuscode/)
- [Worksheet API](https://docs.originlab.com/originpro/classoriginpro_1_1worksheet_1_1WSheet.html)
- [LabTalk document commands](https://docs.originlab.com/labtalk/ref/document_options_for_project/)

The native doc -s command disables the dirty-project save prompt; it does
not save a project. The library's open/new defaults suppress that prompt,
which is another reason required preflight matters.

## Remaining priorities (not claims of runtime defects)

- P0: real Windows + licensed Origin acceptance for [PR #11](https://github.com/garethbeaumo/originlab-mcp/pull/11)
  and this change; one disposable two-project scenario, named sentinels, not
  the user's active research project. Keep both requests draft until accepted.
- P0: COM apartment/thread owner. Per-call executors and lifecycle/timer
  methods can still reach the same bridge on different threads; get_info and
  explicit reconnect are not all serialized through the same owner. Establish
  a single owner and test modal dialog/release/reattach without closing user
  Origin. A blocked COM call cannot safely be force-cancelled.
- P0: issue #12. OriginPro 1.1.15 attach() takes no selector and config.APP.Attach
  calls OriginExt.ApplicationSI() without a PID or title. Source does not prove
  an alternative selector works; verify with two isolated native instances.
  Do not market a PID/window enumerator as targeted connection until binding
  and project identity are verified. Manual UI switches still need identity
  revalidation, particularly same-named worksheets and externally opened
  read-only files. The current wrapper can still recreate a session after a
  lost connection.
- P1: validate autosave path/readonly metadata in the exact supported Origin
  versions. Verify stale idle/periodic callbacks cannot detach or reattach
  newer sessions; periodic timer is currently restarted after operations,
  so it is not independently scheduled during sustained editing.
- P1: verify native weighted fit against known X=[0,1,2], Y=[1,3,9],
  uncertainty=[1,1,10] (move error column to index 0), compare explicitly
  selected weighting method with the independent reference. Validate fitted
  coefficients and statistics; run failed nonlinear fit plus a known
  converged nonlinear fit, with and without report.
- P1: native pasted sample IDs with leading zeros and >53-bit integer
  lexemes; export CSV, reopen/independently read values and label/units.
  Confirm Data Connector external file persistence with a disposable
  >500 KB CSV and standalone project copy; imported file retention is separate
  from successful readback. Existing named-sheet import can replace content.
- P2: add Linux locked sync, Windows portable CI lane and ultimately an
  explicitly gated licensed Windows test suite. Package declaration currently
  allows MCP 1.26–1.x but the lock/tests use 1.26.0; validate other SDK versions
  in a separate environment rather than simultaneously upgrading dependencies.
  Prioritize bounded export I/O for huge worksheets and split the 2,000-line
  customize module only when a specific behavior/test boundary justifies it.

**Validation:** original main passed 493 tests (72% branch-aware coverage). Initial 35 focused tests: 33 failures / 2 passes before the fixes, then all 35 passed. Four of five initial session checks reproduced failures; later tests use the actual manager dispatch. Final 544 tests passed (74% coverage); Ruff, Mypy (28 source files), git diff --check, and both sdist and wheel build passed.

**Validation scope**: Linux + Python 3.12.16, locked MCP 1.26.0, portable
fake Origin backend and actual MCP stdio transport only. No native Origin
COM instance, licensed software, project close or native file save was used.
See the exact head CI results for the additional Python matrix; CI passing
does not imply Windows/Origin acceptance.
