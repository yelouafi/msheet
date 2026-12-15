/** The outcome fields the queue reads (a session command outcome). */
type Outcome = {status: string; commit?: {before: {revision: number}; after: {revision: number}}};

/**
 * Serializes one live panel's commands (field commits and clicks) and rebases a queued command only across this
 * panel's own uninterrupted publications, as the chart editor's queue does: a click made while a field's blur commit is
 * in flight runs after it against the revision that commit published. A publication from anywhere else keeps the
 * session's normal stale-revision guard (the command is sent unchanged and rejected there).
 */
export function createPanelCommandQueue(revision: () => number) {
  let tail: Promise<unknown> = Promise.resolve(), queued = 0, last = -1;
  const owned = new Set<number>();
  return function run<C extends {expectedRevision: number}, O extends Outcome>(command: C, execute: (command: C) => Promise<O>): Promise<O> {
    const idle = queued++ === 0;
    if (idle) {last = revision(); owned.clear(); owned.add(last);}
    const step = async () => {
      const current = revision();
      const next = current === last && owned.has(command.expectedRevision) ? {...command, expectedRevision: current} : command;
      const outcome = await execute(next);
      if (outcome.status === "committed" && outcome.commit?.before.revision === last) {last = outcome.commit.after.revision; owned.add(last);}
      return outcome;
    };
    // An idle queue dispatches at once (synchronously), like a direct call.
    const result = idle ? step() : tail.then(step);
    tail = result.catch(() => {}).finally(() => {if (--queued === 0) owned.clear();});
    return result;
  };
}
