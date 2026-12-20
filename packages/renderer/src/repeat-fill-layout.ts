import type {FormattedCellDisplay} from "@msheet/session";

/** Positions use the caller's units (canvas pixels or print millimetres). */
export interface RepeatFillLayout {
  before: string;
  repeat: string;
  after: string;
  beforeLeft: number;
  fillLeft: number;
  afterLeft: number;
  right: number;
  repeatCount: number;
}

export function getRepeatFillLayout(text: string, fill: FormattedCellDisplay["fill"],
  left: number, right: number, measure: (text: string) => number): RepeatFillLayout | undefined {
  if (!fill || fill.index < 0 || fill.index > text.length || /[\r\n]/.test(text)) return undefined;
  const before = text.slice(0, fill.index), after = text.slice(fill.index);
  const beforeWidth = measure(before), afterWidth = measure(after);
  if (Math.max(measure(text), beforeWidth + afterWidth) > right - left) return undefined;
  const fillStart = left + beforeWidth, afterLeft = right - afterWidth;
  const charWidth = measure(fill.char);
  const repeatCount = charWidth > 0 && Number.isFinite(charWidth)
    ? Math.floor(Math.max(0, afterLeft - fillStart) / charWidth) : 0;
  // Abut a suffix; trailing fill instead starts immediately after the prefix.
  const repeatWidth = repeatCount > 0 ? repeatCount * charWidth : 0;
  const fillLeft = after.length > 0 ? afterLeft - repeatWidth : fillStart;
  return {before, repeat: fill.char.repeat(repeatCount), after, beforeLeft: left, fillLeft, afterLeft, right, repeatCount};
}
