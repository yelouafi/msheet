type PanelCommand = {expectedRevision?: number; kind?: string};
/** The outcome fields the queue reads (a session command outcome). */
type Outcome = {status: string; commit?: {before: {revision: number}; after: {revision: number}}};
type PanelSnapshot = {workbook: {revision: number}; historyTransparentRevisionBase: number};
type PanelSource = {snapshot(): PanelSnapshot; subscribe(listener: (snapshot: PanelSnapshot) => void): () => void};

/** Rebase only across this panel's own contiguous publications and transparent
 * publications. Background completion cannot bridge an intervening external edit. */
export function createWorkbookPanelCommandQueue(source: PanelSource,
  preservesDrafts: (command: {kind?: string}) => boolean = () => true) {
  let tail: Promise<unknown> = Promise.resolve(), queued = 0, first = -1, last = -1;
  let unsubscribe: (() => void) | undefined;
  const observe = (snapshot: PanelSnapshot) => {
    const revision = snapshot.workbook.revision;
    if (snapshot.historyTransparentRevisionBase <= last && revision >= last) last = revision;
  };
  function run<C extends PanelCommand, O extends Outcome>(command: C, execute: (command: C) => Promise<O>): Promise<O>;
  function run<C extends PanelCommand, O extends Outcome, R>(command: C, execute: (command: C) => Promise<O>, project: (outcome: O) => R): Promise<R>;
  function run<C extends PanelCommand, O extends Outcome, R>(command: C, execute: (command: C) => Promise<O>, project?: (outcome: O) => R): Promise<O | R> {
    const idle = queued++ === 0;
    if (idle) {
      const snapshot = source.snapshot();
      first = snapshot.historyTransparentRevisionBase; last = snapshot.workbook.revision;
      unsubscribe = source.subscribe(observe);
    }
    const step = async () => {
      const current = source.snapshot().workbook.revision;
      const next = current === last && command.expectedRevision !== undefined && Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= first && command.expectedRevision <= last
        ? {...command, expectedRevision: current} : command;
      const outcome = await execute(next);
      if (outcome.status === "committed" && outcome.commit?.before.revision === last) {
        last = outcome.commit.after.revision;
        if (!preservesDrafts(command)) first = last;
        observe(source.snapshot());
      }
      // Convert the public result before settling the queued step, so callers
      // awaiting it can submit the next draft before this burst is released.
      return project ? project(outcome) : outcome;
    };
    // An idle queue dispatches at once, as a direct call does.
    const result = idle ? step() : tail.then(step);
    tail = result.catch(() => {}).finally(() => {if (--queued === 0) {unsubscribe?.(); unsubscribe = undefined;}});
    return result;
  }
  return run;
}
