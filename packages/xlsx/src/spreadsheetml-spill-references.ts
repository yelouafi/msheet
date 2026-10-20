import {tokenizeFormula} from "./spreadsheetml-local-parameters";

/** SpreadsheetML stores the postfix spill operator as a function. Work on
 * syntax tokens so quoted text, sheet names and structured columns stay intact. */
export function transformSpillReferences(expression: string, exporting: boolean): string {
  const tokens = tokenizeFormula(expression), pairs = new Map<number, number>(), stack: number[] = [];
  for (let i = 0; i < tokens.length; i++) {
    if (tokens[i]!.text === "(" || tokens[i]!.text === "{") stack.push(i);
    else if (tokens[i]!.text === ")" || tokens[i]!.text === "}") {
      const open = stack.pop();
      if (open !== undefined) {pairs.set(open, i); pairs.set(i, open);}
    }
  }
  const starts = new Map<number, number>(), compactRanges = new Map<number, number>();
  const bareCell = (index: number) => /^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$/.test(tokens[index]?.text ?? "");
  for (let i = 0; i < tokens.length; i++) if (bareCell(i) && tokens[i + 1]?.text === ":" && bareCell(i + 2)) {
    compactRanges.set(i + 2, i); i += 2;
  }
  function atomStart(end: number): number {
    const token = tokens[end];
    if (!token) return end;
    let start = starts.get(end) ?? end;
    if (token.text === ")" || token.text === "}") {
      start = pairs.get(end) ?? end;
      if (tokens[start - 1]?.text === ")") start = atomStart(start - 1);
      else if (tokens[start - 1]?.name) start--;
    } else if (token.text.startsWith("[") && tokens[end - 1]?.name) start--;
    if (tokens[start - 1]?.text === "!") start -= 2;
    // The compact A1:B2 range binds before #. An expression range with a
    // spilled/function endpoint instead applies # to the endpoint alone.
    const left = compactRanges.get(end);
    if (left !== undefined) start = atomStart(left);
    return start;
  }
  const before = new Map<number, string[]>(), after = new Map<number, string[]>(), remove = new Set<number>();
  const add = (map: Map<number, string[]>, index: number, text: string) => map.set(index, [...map.get(index) ?? [], text]);
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i]!;
    if (exporting && token.text === "#" && i > 0) {
      const start = atomStart(i - 1); starts.set(i, start);
      add(before, start, "_xlfn.ANCHORARRAY("); add(after, i, ")"); remove.add(i);
    } else if (!exporting && /^_xlfn\.ANCHORARRAY$/i.test(token.text) && tokens[i - 1]?.text !== "!" && tokens[i + 1]?.text === "(") {
      const close = pairs.get(i + 1);
      if (close === undefined || close === i + 2) continue;
      // Parentheses preserve the argument's reference precedence, including a
      // colon/union operand and nested ANCHORARRAY calls.
      remove.add(i); add(after, close, "#");
    }
  }
  let out = "", cursor = 0;
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i]!;
    out += expression.slice(cursor, token.start) + (before.get(i)?.join("") ?? "")
      + (remove.has(i) ? "" : token.text) + (after.get(i)?.join("") ?? "");
    cursor = token.end;
  }
  return out + expression.slice(cursor);
}
