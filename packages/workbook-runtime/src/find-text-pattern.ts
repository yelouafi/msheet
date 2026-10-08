import type { CalculationBudget } from "./model/calculation-limits";

/** Excel-style wildcards with Unicode characters and tilde escapes. Dynamic
 * programming bounds work by text length × pattern length; no backtracking. */
export type FindTextToken = "star" | "any" | RegExp;
export function compileFindTextTokens(query: string, matchCase: boolean, budget: CalculationBudget): FindTextToken[] {
  budget.charge("maxExpressionSteps", query.length);
  budget.charge("maxMaterializedCells", 2 * (query.length + 2));
  const tokens: FindTextToken[] = [];
  const literal = (char: string) => new RegExp(`^${char.replace(/[\\^$.*+?()[\]{}|]/g, "\\$&")}$`, matchCase ? "u" : "iu");
  const chars = [...query];
  const star = () => {if (tokens[tokens.length - 1] !== "star") tokens.push("star");};
  for (let i = 0; i < chars.length; i++) {
    const char = chars[i];
    if (char === "~" && ["~", "*", "?"].includes(chars[i + 1])) tokens.push(literal(chars[++i]));
    else if (char === "*") star();
    else tokens.push(char === "?" ? "any" : literal(char));
  }
  return tokens;
}

export function createFindTextPattern(query: string, matchCase: boolean, matchEntireCell: boolean, budget: CalculationBudget) {
  const tokens = compileFindTextTokens(query, matchCase, budget);
  if (!matchEntireCell) {tokens.unshift("star"); tokens.push("star");}
  return (text: string): boolean => {
    if (query === "") return false;
    budget.charge("maxMaterializedCells", (tokens.length + 1) * 2);
    let previous = new Array<boolean>(tokens.length + 1).fill(false), next = new Array<boolean>(tokens.length + 1).fill(false);
    previous[0] = true;
    for (let index = 0; index < tokens.length; index++) {
      budget.charge("maxExpressionSteps", 1); previous[index + 1] = tokens[index] === "star" && previous[index];
    }
    for (const char of text) {
      next[0] = false;
      for (let index = 0; index < tokens.length; index++) {
        budget.charge("maxExpressionSteps", 1);
        const token = tokens[index];
        next[index + 1] = token === "star" ? next[index] || previous[index + 1]
          : previous[index] && (token === "any" || token.test(char));
      }
      [previous, next] = [next, previous];
    }
    return previous[tokens.length];
  };
}
