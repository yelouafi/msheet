import { compileFindTextTokens } from "./find-text-pattern";
import type { CalculationBudget } from "./model/calculation-limits";

/** Leftmost, longest wildcard matches, with literal replacement strings. Active
 * states retain their earliest start; later equivalent paths cannot win. */
export function replaceFindText(text: string, query: string, replacement: string, options: {
  readonly matchCase?: boolean; readonly matchEntireCell?: boolean; readonly replaceAllOccurrences?: boolean;
}, budget: CalculationBudget): {text: string; count: number} | null {
  if (query === "") return null;
  const tokens = compileFindTextTokens(query, options.matchCase ?? false, budget);
  const all = options.replaceAllOccurrences && tokens.some(token => token !== "star");
  budget.charge("maxMaterializedCells", 2 * (text.length + 1));
  const chars = [...text], offsets = [0];
  for (const char of chars) {budget.charge("maxExpressionSteps", 1); offsets.push(offsets[offsets.length - 1] + char.length);}
  const span = (from: number) => {
    budget.charge("maxMaterializedCells", 2 * (tokens.length + 1));
    let previous = new Array<number>(tokens.length + 1).fill(Infinity), next = new Array<number>(tokens.length + 1).fill(Infinity);
    let found: {start: number; end: number} | undefined;
    for (let position = from; position <= chars.length; position++) {
      previous[0] = options.matchEntireCell && position !== 0 ? Infinity : position;
      for (let index = 0; index < tokens.length; index++) {
        budget.charge("maxExpressionSteps", 1);
        if (tokens[index] === "star") previous[index + 1] = Math.min(previous[index + 1], previous[index]);
      }
      const start = previous[tokens.length];
      if (start !== Infinity && (!options.matchEntireCell || position === chars.length)
        && (!found || start <= found.start)) found = {start, end: position};
      if (position === chars.length) break;
      next.fill(Infinity);
      let earliest = Infinity;
      for (let index = 0; index < tokens.length; index++) {
        budget.charge("maxExpressionSteps", 1);
        const token = tokens[index];
        if (token === "star") next[index + 1] = Math.min(next[index + 1], previous[index + 1]);
        else if (previous[index] !== Infinity && (token === "any" || token.test(chars[position]))) next[index + 1] = Math.min(next[index + 1], previous[index]);
        earliest = Math.min(earliest, next[index + 1]);
      }
      if (found && earliest > found.start) break;
      [previous, next] = [next, previous];
    }
    return found;
  };
  let cursor = 0, count = 0;
  const pieces: string[] = [];
  while (cursor <= chars.length) {
    const match = span(cursor); if (!match) break;
    budget.charge("maxMaterializedCells", replacement.length + offsets[match.start] - offsets[cursor] + 2);
    pieces.push(text.slice(offsets[cursor], offsets[match.start]), replacement); count++;
    cursor = match.end;
    if (!all || options.matchEntireCell) break;
  }
  if (!count) return null;
  budget.charge("maxMaterializedCells", text.length - offsets[cursor] + 1);
  pieces.push(text.slice(offsets[cursor]));
  const result = pieces.join("");
  return {text: result, count: result === text ? 0 : count};
}
