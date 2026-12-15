export type DisplayFormatComparator = ">" | "<" | ">=" | "<=" | "=";

export interface DisplayFormatCondition {
  comparator: DisplayFormatComparator;
  value: number;
}

export type DisplayFormatPart =
  | { kind: "literal"; text: string; raw?: string }
  | { kind: "fill"; char: string }
  | { kind: "general"; raw: string }
  | { kind: "text"; raw: "@" }
  | { kind: "number"; raw: string }
  | { kind: "date"; raw: string }
  | { kind: "duration"; raw: "[h]" | "[hh]" | "[m]" | "[mm]" | "[s]" | "[ss]" };

export interface DisplayFormatSectionAst {
  raw: string;
  directivesRaw: string;
  body: string;
  condition?: DisplayFormatCondition;
  color?: string;
  parts: DisplayFormatPart[];
}

export interface DisplayFormatAst {
  raw: string;
  sections: DisplayFormatSectionAst[];
}

const COLOR_NAMES = new Set([
  "black",
  "blue",
  "cyan",
  "green",
  "magenta",
  "red",
  "white",
  "yellow",
]);

export interface DisplayFormatToken {
  kind: "quoted" | "escape" | "spacing" | "fill" | "bracket" | "general" | "date" | "number" | "text" | "literal";
  raw: string;
}

/** The format lexer is shared by parsing, section splitting and TEXT translation. */
export function tokenizeDisplayFormat(pattern: string): DisplayFormatToken[] {
  const tokens: DisplayFormatToken[] = [];
  for (let index = 0; index < pattern.length;) {
    const start = index;
    const ch = pattern[index++];
    let kind: DisplayFormatToken["kind"] = "literal";
    if (ch === '"') {
      kind = "quoted";
      while (index < pattern.length && pattern[index] !== '"') index++;
      if (index < pattern.length) index++;
    } else if (ch === "\\" || ch === "_" || ch === "*") {
      kind = ch === "\\" ? "escape" : ch === "_" ? "spacing" : "fill";
      if (index < pattern.length) index += ch === "*" ? String.fromCodePoint(pattern.codePointAt(index)!).length : 1;
    } else if (ch === "[") {
      const end = pattern.indexOf("]", index);
      if (end !== -1) {kind = "bracket"; index = end + 1;}
    } else if (pattern.slice(start, start + 7).toLowerCase() === "general") {
      kind = "general"; index = start + 7;
    } else if (/^AM\/PM/i.test(pattern.slice(start))) {
      kind = "date"; index = start + 5;
    } else if (/^A\/P/i.test(pattern.slice(start))) {
      kind = "date"; index = start + 3;
    } else if ((ch === "E" || ch === "e") && /[+-]/.test(pattern[index] ?? "")) {
      kind = "number"; index++;
    } else if ("0#?.%,@".includes(ch)) {
      kind = ch === "@" ? "text" : "number";
    } else if ("ymdhsYMDHS".includes(ch)) {
      kind = "date";
      while (index < pattern.length && pattern[index].toLowerCase() === ch.toLowerCase()) index++;
    }
    tokens.push({kind, raw: pattern.slice(start, index)});
  }
  return tokens;
}

export function splitDisplayFormatSections(pattern: string): string[] {
  const sections = [""];
  for (const token of tokenizeDisplayFormat(pattern)) {
    if (token.kind === "literal" && token.raw === ";") sections.push("");
    else sections[sections.length - 1] += token.raw;
  }
  return sections;
}

function parseDirectiveToken(
  token: string,
): { kind: "condition"; value: DisplayFormatCondition } | { kind: "color"; value: string } | null {
  const trimmed = token.trim();
  const conditionMatch = trimmed.match(/^(>=|<=|>|<|=)\s*([+-]?(?:\d+\.?\d*|\.\d+))$/);
  if (conditionMatch) {
    const [, comparator, valueText] = conditionMatch;
    const value = Number(valueText);
    if (Number.isFinite(value)) {
      return {
        kind: "condition",
        value: {
          comparator: comparator as DisplayFormatComparator,
          value,
        },
      };
    }
  }

  if (COLOR_NAMES.has(trimmed.toLowerCase())) {
    return {
      kind: "color",
      value: trimmed,
    };
  }

  return null;
}

function parseSectionDirectives(
  raw: string,
): {
  directivesRaw: string;
  body: string;
  condition?: DisplayFormatCondition;
  color?: string;
} {
  const spacing = raw.match(/^\s*/)![0];
  let index = spacing.length;
  let directivesRaw = "";
  let condition: DisplayFormatCondition | undefined;
  let color: string | undefined;

  while (raw[index] === "[") {
    const closingIndex = raw.indexOf("]", index + 1);
    if (closingIndex === -1) break;

    const bracketRaw = raw.slice(index, closingIndex + 1);
    const parsed = parseDirectiveToken(raw.slice(index + 1, closingIndex));
    if (!parsed) break;

    directivesRaw += bracketRaw;
    if (parsed.kind === "condition") {
      condition = parsed.value;
    } else {
      color = parsed.value;
    }
    index = closingIndex + 1;
  }

  return {
    directivesRaw,
    body: spacing + raw.slice(index),
    condition,
    color,
  };
}

function pushLiteralPart(parts: DisplayFormatPart[], text: string, quoted = false): void {
  if (!text) return;
  const previous = parts[parts.length - 1];
  const part = previous?.kind === "literal" && (previous.raw !== undefined) === quoted
    ? previous : undefined;
  if (part) part.text += text;
  const literal = part ?? {kind: "literal" as const, text};
  if (quoted) literal.raw = `"${literal.text.replace(/"/g, '"\\""')}"`;
  if (!part) parts.push(literal);
}

function parseSectionParts(body: string): DisplayFormatPart[] {
  const parts: DisplayFormatPart[] = [];
  for (const token of tokenizeDisplayFormat(body)) {
    switch (token.kind) {
      case "quoted":
        pushLiteralPart(parts, token.raw.slice(1, token.raw.endsWith('"') ? -1 : undefined), true);
        break;
      case "escape":
        pushLiteralPart(parts, token.raw[1] ?? "\\", true);
        break;
      case "spacing": pushLiteralPart(parts, " "); break;
      case "fill": {
        if (token.raw.length === 1) break;
        const previous = parts.findIndex(part => part.kind === "fill");
        if (previous !== -1) parts.splice(previous, 1);
        parts.push({kind: "fill", char: token.raw.slice(1)});
        break;
      }
      case "bracket": {
        if (/^\[(hh?|mm?|ss?)\]$/i.test(token.raw)) {
          parts.push({kind: "duration", raw: token.raw.toLowerCase() as Extract<DisplayFormatPart, {kind: "duration"}>["raw"]});
        } else if (token.raw.startsWith("[$")) {
          pushLiteralPart(parts, token.raw.slice(2, -1).split("-")[0]);
        } else {
          pushLiteralPart(parts, token.raw, true);
        }
        break;
      }
      case "general": parts.push({kind: "general", raw: token.raw}); break;
      case "date": parts.push({kind: "date", raw: token.raw}); break;
      case "number": parts.push({kind: "number", raw: token.raw}); break;
      case "text": parts.push({kind: "text", raw: "@"}); break;
      case "literal": pushLiteralPart(parts, token.raw); break;
    }
  }
  return parts;
}

function parseDisplayFormatSection(raw: string): DisplayFormatSectionAst {
  const directives = parseSectionDirectives(raw);
  return {
    raw,
    directivesRaw: directives.directivesRaw,
    body: directives.body,
    condition: directives.condition,
    color: directives.color,
    parts: parseSectionParts(directives.body),
  };
}

export function parseDisplayFormat(
  pattern: string,
): DisplayFormatAst {
  return {
    raw: pattern,
    sections: splitDisplayFormatSections(pattern).map(parseDisplayFormatSection),
  };
}
