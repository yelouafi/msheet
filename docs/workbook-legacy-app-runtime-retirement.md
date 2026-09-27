# Retired app runtime host

`apps/msheet/src/store/spreadsheet-runtime.ts` had no callers outside its own
seven-test suite. The live app enters through `mount-workbook-workspace.tsx`,
`openPersistedWorkbookSession`, `WorkbookSession`, and `WorkbookInteractionController`.
Removing the old module does not change the running application. Its two direct
legacy workbook import/export declarations are gone. The app's legacy workbook
dependency is now development-only for remaining comparison tests, and the source
boundary checker rejects new production imports, including subpaths.

The retired tests were reviewed individually:

| Retired assertion | Current evidence and limits |
| --- | --- |
| Workbook/session subscriber logging belongs to the host | `workbook-host-lifecycle.test.ts` mounts the actual host and observes session/interaction errors reaching its console reporter without losing state. `runtime-commit-boundary.test.ts` covers workbook observer failure isolation and unsubscribe behavior. Logging labels are not preserved as API. |
| Interaction-only changes do not invalidate the renderer subscription | The new lifecycle test proves keyboard focus changes leave the session snapshot and subscription untouched. `WorkbookGrid` subscribes to session snapshots; `WorkbookGridCanvas.dom.test.tsx` verifies painting captured current frames. The old broad/renderer subscription pair no longer exists. |
| Rapid selection changes coalesce after the first two publications | The new test checks each current selection and its published snapshot. The old exact callback counts and 16 ms timer mechanism are retired implementation details, not reproduced. This is **not** proof of equivalent paint cost or responsiveness. |
| Non-selection state publishes immediately | The new test checks print scope is immediately present in the current published snapshot without changing workbook state. |
| Keyboard navigation coalesces from the first selection | The new test dispatches repeated keyboard navigation and verifies each current selection. The old store's timing policy is not reproduced; compiled navigation/paint and performance acceptance remain separate requirements. |
| Large text paste yields before publication | The new test uses the production browser preparation scheduler, observes a pending host timer and the unchanged workbook, then verifies all 15,001 authored rows after releasing the task boundary. It does not establish a bound on preparation time or guarantee a paint during that boundary. |
| Blocked workers do not prevent text paste | The new test blocks Worker construction, exercises Pivot executor prewarm fallback, and successfully pastes through the current session. Existing Pivot executor tests cover fallback computation itself. Native-export failures remain a separate save-error contract. |

Focused current coverage includes host mounting, the four new lifecycle tests,
canvas/grid DOM behavior, replacement-session scheduler cancellation, and Pivot
worker execution. The following increment also retires the old persistence coordinator and serializer,
as detailed below. Remaining session/package imports and performance/memory
acceptance are also still open.

## Retired persistence coordinator and serializer (increment 597)

The 366-line store coordinator and 141-line browser serializer had no remaining
production callers after the old runtime host was removed. Their only consumers
were each other and nine tests. The live IndexedDB backend remains in use and is
retained, including its connection recovery fix from increment 596.

| Retired test | Current evidence and limits |
| --- | --- |
| Old persistence model round-trips while yielding between chunks | Current async-document-preparation tests check paused preparation, supersession, the latest edited value, the 300-cell retry record and no write after preparation failure. Native-worker transfer tests cover the current encoding path. This does not prove equivalent responsiveness. |
| Debounced saves coalesce before snapshot creation | scheduled-workbook-save tests check deferred export, latest-only capture, cancellation, flush/disposal and stale callbacks. The old exact 500 ms debounce is not a current contract. |
| IndexedDB preferred over old localStorage recovery | Current native reload tests check the selected backend. The mounted-host test verifies old recovery is ignored and preserved. Old recovery authority selection is not reproduced. |
| Legacy recovery loads and migrates non-destructively | Old native/startup migration was explicitly excluded by the user and removed in increment 453. The mounted-host test verifies ignored old data remains untouched. |
| Writes stay in revision order and only latest is saved | workbook-session-persistence tests cover overlapping writes, latest replacements behind old writes and pending commands keeping saving visible. |
| Durable write failures are reported | Current session persistence tests verify committed edits survive save failure, error reporting and retry on the next commit or explicit retry. IndexedDB lifecycle tests verify aborted transactions reject and successful writes wait for completion. |
| Small localStorage fallback after backend failure | No equivalent fallback exists in the current app. It exposes save failure and retry. Removing this unreachable implementation does not change live behavior, but is not fallback parity. |
| Authoritative fallback beats stale IndexedDB | No secondary recovery authority exists in the current save path. Current ordered writes and retry tests do not establish this old behavior. |
| New successful primary save restores authority | Current retry/reload tests verify the selected backend stores the latest committed workbook. Switching authority between two backends is not implemented. |

The last three differences remain explicit limitations, not successful parity
claims. General performance, retained memory and complete acceptance remain open.

## Retired text-paste worker (increment 599)

The 124-line executor and 38-line worker entry have no remaining consumers outside
their five-test suite. They are removed with that suite. Current paste flows through
WorkbookSession.pasteText, prepareWorkbookTextPaste and runtime command preparation.
It uses host scheduling rather than the retired worker protocol.

| Retired test | Current evidence and limits |
| --- | --- |
| Small payload is prepared synchronously | workbook-text-paste tests cover parsed values, settings, quoted text, formulas, atomicity and history. The old synchronous preparation mechanism is not retained as a public contract. |
| Large preparation uses a reusable worker | workbook-large-text-paste tests cover large payload acceptance and undo/redo; workbook-host-lifecycle verifies a host task boundary before atomic publication. Worker reuse is no longer applicable; neither check proves the unresolved performance gates pass. |
| postMessage failure falls back synchronously | The active paste path has no postMessage operation. Existing mounted-host lifecycle coverage accepts text paste when Worker construction is blocked. |
| Asynchronous worker load failure disables later attempts | There is no paste worker to load or disable. Runtime/session preparation failure and cancellation remain relevant; this worker-specific state machine is retired. |
| Disposal rejects pending worker work | New workbook-text-paste-disposal coverage pauses a 400-row text/formula paste, disposes the session, checks rejection and zero authored cells/history, then releases preparation and checks no late publication. |

The legacy session's own prepareTextPaste implementation remains for its still-live
legacy consumers/tests. Removing the unreachable app worker does not establish
responsiveness, memory acceptance or full session retirement.
