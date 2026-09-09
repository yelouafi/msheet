# Background preparation boundary

The package-private command coordinator now accepts a background preparation
descriptor from workbook orchestration. Its promise and cancellation function
are execution mechanics, never document data or public command parameters.
Submitting a command still owns its input immediately and starts preparation
against the version current at its queued turn.

Background work leaves the command queue free. Completion owns the returned
state, feedback and effects, then returns through the queue and checks the exact
base version again before publishing. A newer version causes rejection without
overwriting it. Stale results are discarded before traversing their payload.
Successful completion produces one normal reversible commit; rejection,
exceptions and unchanged results do not publish.

Successful undo/redo cancels pending work and settles its command promise even
when the host ignores cancellation. Late success or failure cannot publish.
Cancellation and error-reporting exceptions cannot undo restoration. Detached
promise relays release coordinator/base references on cancellation, so a host
promise that never settles need not retain the workbook through its observer.
Failed history restoration leaves pending work alone.

Coordinator tests cover queue progress, input/output ownership, simultaneous
computations, completion racing a queued edit, observer reentrancy, exact history,
feedback, failures and ignored/throwing cancellation. The full runtime and session
suites also exercise the unchanged synchronous command path.

This is not yet a public asynchronous Pivot implementation. The generic boundary
rejects every stale base, including unrelated edits. Pivot orchestration still
needs owner-aware reuse or replanning against the latest version, bounded output
validation, executor configuration, refresh/cancellation commands, automatic
refresh and session integration. No preparation handle or generic state-replacement
API has been added to the public workbook facade.
