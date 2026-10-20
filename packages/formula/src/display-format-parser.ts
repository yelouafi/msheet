export type DisplayFormatComparator = ">" | "<" | ">=" | "<=" | "=";

export interface DisplayFormatCondition {
  comparator: DisplayFormatComparator;
  value: number;
}

export type DisplayFormatPart =
  | { kind: "literal"; text: string; raw?: string }
  | { kind: "text"; raw: "@" }
  | { kind: "number"; raw: string }
  | { kind: "date"; raw: string }
  | { kind: "duration"; raw: "[h]" | "[m]" | "[s]" };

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

function splitDisplayFormatSections(pattern: string): string[] {
  const sections: string[] = [];
  let current = "";
  let inQuotes = false;

  for (let index = 0; index < pattern.length; index++) {
    const ch = pattern[index];
    if (ch === "\\") {
      current += ch;
      if (index + 1 < pattern.length) {
        current += pattern[index + 1];
        index++;
      }
      continue;
    }

    if (ch === "\"") {
      current += ch;
      if (inQuotes && pattern[index + 1] === "\"") {
        current += "\"";
        index++;
        continue;
      }
      inQuotes = !inQuotes;
      continue;
    }

    if (!inQuotes && ch === ";") {
      sections.push(current);
      current = "";
      continue;
    }

    current += ch;
  }

  sections.push(current);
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
  if (quoted) literal.raw = `"${literal.text.replace(/"/g, '\"\"')}"`;
  if (!part) parts.push(literal);
}

function parseQuotedLiteral(body: string, start: number): { text: string; nextIndex: number } {
  let text = "";
  let index = start + 1;

  while (index < body.length) {
    const ch = body[index];
    if (ch === "\"") {
      if (body[index + 1] === "\"") {
        text += "\"";
        index += 2;
        continue;
      }
      return { text, nextIndex: index + 1 };
    }
    text += ch;
    index++;
  }

  return { text, nextIndex: index };
}

function parseCurrencyLiteralToken(
  body: string,
  start: number,
): { text: string; nextIndex: number } | null {
  if (body[start] !== "[" || body[start + 1] !== "$") return null;
  const closingIndex = body.indexOf("]", start + 2);
  if (closingIndex === -1) return null;

  const token = body.slice(start + 2, closingIndex);
  const [symbol = ""] = token.split("-");
  return {
    text: symbol,
    nextIndex: closingIndex + 1,
  };
}

function parseSectionParts(body: string): DisplayFormatPart[] {
  const parts: DisplayFormatPart[] = [];
  let index = 0;

  while (index < body.length) {
    const remaining = body.slice(index);
    const ch = body[index];

    if (ch === "\"") {
      const { text, nextIndex } = parseQuotedLiteral(body, index);
      pushLiteralPart(parts, text, true);
      index = nextIndex;
      continue;
    }

    const currencyLiteral = parseCurrencyLiteralToken(body, index);
    if (currencyLiteral) {
      pushLiteralPart(parts, currencyLiteral.text);
      index = currencyLiteral.nextIndex;
      continue;
    }

    if (ch === "\\") {
      pushLiteralPart(parts, body[index + 1] ?? "\\", true);
      index += body[index + 1] === undefined ? 1 : 2;
      continue;
    }

    if (ch === "_") {
      pushLiteralPart(parts, " ");
      index += body[index + 1] === undefined ? 1 : 2;
      continue;
    }

    if (ch === "*") {
      index += body[index + 1] === undefined ? 1 : 2;
      continue;
    }

    const durationMatch = remaining.match(/^\[(h|m|s)\]/i);
    if (durationMatch) {
      parts.push({
        kind: "duration",
        raw: `[${durationMatch[1].toLowerCase()}]` as "[h]" | "[m]" | "[s]",
      });
      index += durationMatch[0].length;
      continue;
    }

    if (remaining.match(/^AM\/PM/i)) {
      parts.push({ kind: "date", raw: "AM/PM" });
      index += 5;
      continue;
    }

    if (remaining.match(/^A\/P/i)) {
      parts.push({ kind: "date", raw: "A/P" });
      index += 3;
      continue;
    }

    if ((ch === "E" || ch === "e") && (body[index + 1] === "+" || body[index + 1] === "-")) {
      parts.push({ kind: "number", raw: `E${body[index + 1]}` });
      index += 2;
      continue;
    }

    if ("0#?.%,@".includes(ch)) {
      if (ch === "@") {
        parts.push({ kind: "text", raw: "@" });
      } else {
        parts.push({ kind: "number", raw: ch });
      }
      index++;
      continue;
    }

    if ("ymdhsYMDHS".includes(ch)) {
      let nextIndex = index + 1;
      while (
        nextIndex < body.length &&
        body[nextIndex].toLowerCase() === ch.toLowerCase()
      ) {
        nextIndex++;
      }
      parts.push({
        kind: "date",
        raw: body.slice(index, nextIndex),
      });
      index = nextIndex;
      continue;
    }

    pushLiteralPart(parts, ch);
    index++;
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
