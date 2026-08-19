const MODERN_FORMULA_PREFIXES: Readonly<Record<string, string>> = {
  FILTER: "_xlfn._xlws.",
  RANDARRAY: "_xlfn.",
  SEQUENCE: "_xlfn.",
  SORT: "_xlfn._xlws.",
  SORTBY: "_xlfn.",
  UNIQUE: "_xlfn._xlws.",
};

function transformFunctionNames(
  expression: string,
  transform: (name: string) => string,
): string {
  let result = "";
  let index = 0;
  while (index < expression.length) {
    const char = expression[index]!;
    if (char === '"' || char === "'") {
      const quote = char;
      const start = index;
      index += 1;
      while (index < expression.length) {
        if (expression[index] !== quote) {
          index += 1;
          continue;
        }
        if (expression[index + 1] === quote) {
          index += 2;
          continue;
        }
        index += 1;
        break;
      }
      result += expression.slice(start, index);
      continue;
    }
    if (char === "[") {
      const start = index;
      index += 1;
      while (index < expression.length && expression[index] !== "]") index += 1;
      if (expression[index] === "]") index += 1;
      result += expression.slice(start, index);
      continue;
    }
    if (/[A-Za-z_]/.test(char)) {
      const start = index;
      index += 1;
      while (index < expression.length && /[A-Za-z0-9_.]/.test(expression[index]!)) {
        index += 1;
      }
      const name = expression.slice(start, index);
      let next = index;
      while (next < expression.length && /\s/.test(expression[next]!)) next += 1;
      result += expression[next] === "(" ? transform(name) : name;
      continue;
    }
    result += char;
    index += 1;
  }
  return result;
}

export function normalizeSpreadsheetFormula(expression: string): string {
  return transformFunctionNames(expression, (name) => {
    const normalized = name.toLowerCase();
    if (normalized.startsWith("_xlfn._xlws.")) return name.slice(12);
    if (normalized.startsWith("_xlfn.")) return name.slice(6);
    return name;
  });
}

export function serializeSpreadsheetFormula(expression: string): string {
  return transformFunctionNames(expression, (name) => {
    if (name.toLowerCase().startsWith("_xlfn.")) return name;
    const prefix = MODERN_FORMULA_PREFIXES[name.toUpperCase()];
    return prefix ? `${prefix}${name}` : name;
  });
}
