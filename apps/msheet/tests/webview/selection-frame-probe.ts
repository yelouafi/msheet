export interface SelectionTarget {readonly row: number; readonly col: number}

export function cellAddress({row, col}: SelectionTarget): string {
  if (!Number.isSafeInteger(row) || row < 0 || !Number.isSafeInteger(col) || col < 0)
    throw new RangeError("Expected a nonnegative cell coordinate.");
  let column = "", index = col + 1;
  while (index > 0) {index--; column = String.fromCharCode(65 + index % 26) + column; index = Math.floor(index / 26);}
  return `${column}${row + 1}`;
}

export function interactionTarget(beforeNameBox: string, kind: "keyboard" | "pointer", index: number): SelectionTarget {
  if (kind === "pointer") {
    const target = index % 4 === 1 ? 2 : 4;
    return {row: target, col: target};
  }
  const match = /^([A-Z]+)([1-9][0-9]*)$/.exec(beforeNameBox);
  if (!match) throw new Error(`Expected a single-cell address before ArrowDown: ${beforeNameBox}`);
  let col = 0;
  for (const letter of match[1]!) col = col * 26 + letter.charCodeAt(0) - 64;
  return {row: Number(match[2]), col: col - 1};
}

export function observeSelectionOnFrame(input: {
  readonly beforeNameBox: string;
  readonly expectedSelection: SelectionTarget;
  readonly dispatchAt: number;
  readonly now: () => number;
  readonly readNameBox: () => string;
  readonly requestFrame: (callback: () => void) => void;
  readonly timeoutMs?: number;
}): Promise<{selectionMatched: boolean; expectedNameBox: string; observedNameBox: string; selectionObservedOnFrameMs: number}> {
  const expectedNameBox = cellAddress(input.expectedSelection);
  if (expectedNameBox === input.beforeNameBox)
    throw new Error(`Interaction target ${expectedNameBox} was already selected before dispatch.`);
  return new Promise(resolve => {
    let settled = false;
    const timeoutMs = input.timeoutMs ?? 1_000;
    const finish = (observedNameBox: string, elapsed: number, selectionMatched: boolean) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      resolve({selectionMatched, expectedNameBox, observedNameBox,
        selectionObservedOnFrameMs: elapsed});
    };
    const remainingMs = Math.max(0, timeoutMs - (input.now() - input.dispatchAt));
    const timer = setTimeout(() => finish(input.readNameBox(), input.now() - input.dispatchAt, false), remainingMs);
    const frame = () => {
      if (settled) return;
      const observedNameBox = input.readNameBox(), elapsed = input.now() - input.dispatchAt;
      if (observedNameBox === expectedNameBox || elapsed >= timeoutMs)
        finish(observedNameBox, elapsed, observedNameBox === expectedNameBox);
      else input.requestFrame(frame);
    };
    input.requestFrame(frame);
  });
}
