import {
  parseDisplayFormat,
  type DisplayFormatAst,
  type DisplayFormatCondition,
  type DisplayFormatPart,
  type DisplayFormatSectionAst,
} from "./display-format-parser";

export type CompiledDisplayFormatKind =
  | "general"
  | "number"
  | "date-time"
  | "duration"
  | "text"
  | "literal";

export type CompiledDisplayFormatPart =
  | { kind: "literal"; text: string }
  | { kind: "fill"; char: string; backtrack?: number }
  | { kind: "general" }
  | { kind: "fractional-second"; width: number }
  | { kind: "text"; raw: "@" }
  | { kind: "number"; raw: string }
  | { kind: "date"; field: "year" | "month" | "monthName" | "day" | "weekday" | "hour" | "minute" | "second" | "meridiem"; width?: number; style?: "short" | "long" }
  | { kind: "duration"; unit: "h" | "m" | "s"; width: number };

export interface CompiledDisplayFormatSection {
  raw: string;
  body: string;
  directivesRaw: string;
  condition?: DisplayFormatCondition;
  color?: string;
  kind: CompiledDisplayFormatKind;
  parts: CompiledDisplayFormatPart[];
  numericPattern?: string;
  /** Numeric syntax on either side of the fill, compiled with the same literal rules. */
  numericFillPattern?: {before: string; after: string};
  dateNameLocale?: string;
  invalid?: boolean;
}

export interface CompiledDisplayFormat {
  pattern: string;
  ast: DisplayFormatAst;
  sections: CompiledDisplayFormatSection[];
}

export interface CompiledDisplayFormatSelection {
  section: CompiledDisplayFormatSection;
  suppressNumericSign: boolean;
}

function isTimeContextCandidate(part: DisplayFormatPart): boolean {
  if (part.kind === "duration") return true;
  if (part.kind !== "date") return false;
  if (part.raw.toUpperCase() === "AM/PM") return true;
  const token = part.raw[0]?.toLowerCase();
  return token === "h" || token === "s";
}

function hasAdjacentTimeContext(parts: DisplayFormatPart[], index: number): boolean {
  for (let cursor = index - 1; cursor >= 0; cursor--) {
    const part = parts[cursor];
    if (part.kind === "fill" || part.kind === "literal" && /^[\s:]+$/.test(part.text)) continue;
    return isTimeContextCandidate(part);
  }

  for (let cursor = index + 1; cursor < parts.length; cursor++) {
    const part = parts[cursor];
    if (part.kind === "fill" || part.kind === "literal" && /^[\s:]+$/.test(part.text)) continue;
    return isTimeContextCandidate(part);
  }

  return false;
}

function rawFromPart(part: DisplayFormatPart): string {
  switch (part.kind) {
    case "fill": return "";
    case "literal":
      return part.raw ?? part.text;
    case "general":
    case "text":
    case "number":
    case "date":
    case "duration":
      return part.raw;
  }
}

function compileDatePart(
  part: Extract<DisplayFormatPart, { kind: "date" }>,
  parts: DisplayFormatPart[],
  index: number,
): CompiledDisplayFormatPart {
  const upper = part.raw.toUpperCase();
  if (upper === "AM/PM") {
    return { kind: "date", field: "meridiem", style: "long" };
  }
  if (upper === "A/P") {
    return { kind: "date", field: "meridiem", style: "short" };
  }

  const lower = part.raw.toLowerCase();
  if (lower.startsWith("y")) {
    return { kind: "date", field: "year", width: part.raw.length };
  }

  if (lower.startsWith("d")) {
    if (part.raw.length === 3) {
      return { kind: "date", field: "weekday", style: "short" };
    }
    if (part.raw.length >= 4) {
      return { kind: "date", field: "weekday", style: "long" };
    }
    return { kind: "date", field: "day", width: part.raw.length };
  }

  if (lower.startsWith("h")) {
    return { kind: "date", field: "hour", width: Math.min(2, part.raw.length) };
  }

  if (lower.startsWith("s")) {
    return { kind: "date", field: "second", width: Math.min(2, part.raw.length) };
  }

  if (lower.startsWith("m")) {
    const isMinute = part.raw.length <= 2 && hasAdjacentTimeContext(parts, index);
    if (isMinute) {
      return { kind: "date", field: "minute", width: part.raw.length };
    }
    if (part.raw.length === 3) {
      return { kind: "date", field: "monthName", style: "short" };
    }
    if (part.raw.length >= 4) {
      return { kind: "date", field: "monthName", style: "long", ...(part.raw.length === 5 ? {width: 5} : {}) };
    }
    return { kind: "date", field: "month", width: part.raw.length };
  }

  return { kind: "literal", text: part.raw };
}

function compileDurationPart(
  part: Extract<DisplayFormatPart, { kind: "duration" }>,
): CompiledDisplayFormatPart {
  return {
    kind: "duration",
    unit: part.raw[1] as "h" | "m" | "s",
    width: part.raw.length - 2,
  };
}

function compilePlainParts(parts: DisplayFormatPart[]): CompiledDisplayFormatPart[] {
  return parts.map((part, index) => {
    switch (part.kind) {
      case "fill": return {kind: "fill", char: part.char};
      case "general": return {kind: "general"};
      case "literal":
        return { kind: "literal", text: part.text };
      case "text":
        return { kind: "text", raw: "@" };
      case "number":
        return { kind: "number", raw: part.raw };
      case "date":
        return compileDatePart(part, parts, index);
      case "duration":
        return compileDurationPart(part);
    }
  });
}

function buildNumericPattern(parts: DisplayFormatPart[]): string {
  // Ignoring fill must retain the old literal coalescing and pattern bytes.
  const plain: DisplayFormatPart[] = [];
  for (const part of parts) {
    if (part.kind === "fill") continue;
    const previous = plain[plain.length - 1];
    if (part.kind === "literal" && previous?.kind === "literal"
      && (part.raw !== undefined) === (previous.raw !== undefined)) {
      previous.text += part.text;
      if (previous.raw !== undefined) previous.raw = `"${previous.text.replace(/"/g, '"\\""')}"`;
    } else plain.push({...part});
  }
  return plain.map(rawFromPart).join("");
}

/** Section precedence shared with regional TEXT translation. */
export function getDisplayFormatSectionKind(section: DisplayFormatSectionAst): CompiledDisplayFormatKind {
  if (section.parts.some(part => part.kind === "general")) return "general";
  if (section.parts.some(part => part.kind === "duration")) return "duration";
  if (section.parts.some(part => part.kind === "date")) return "date-time";
  if (section.parts.some(part => part.kind === "number")) return "number";
  return section.parts.some(part => part.kind === "text") ? "text" : "literal";
}

function compileSection(section: DisplayFormatSectionAst): CompiledDisplayFormatSection {
  const kind = getDisplayFormatSectionKind(section);
  const parts = compilePlainParts(section.parts);
  const numericFillIndex = kind === "number" ? section.parts.findIndex(part => part.kind === "fill") : -1;
  let invalid = kind === "general" && section.parts.some(part => part.kind === "number" && /[0#?]/.test(part.raw));
  if (kind === "date-time" || kind === "duration") {
    for (let index = 0; index < parts.length; index++) {
      const part = parts[index];
      if (!((part.kind === "date" && part.field === "second") || (part.kind === "duration" && part.unit === "s"))) continue;
      const decimalIndex = parts[index + 1]?.kind === "fill" ? index + 2 : index + 1;
      const decimal = parts[decimalIndex];
      if (decimal?.kind !== "number" || decimal.raw !== ".") continue;
      let end = decimalIndex + 1, width = 0, fillOffset = 0;
      let fill: Extract<CompiledDisplayFormatPart, {kind: "fill"}> | undefined;
      while (end < parts.length) {
        const next = parts[end];
        if (next.kind === "number" && next.raw === "0") width++;
        else if (next.kind === "fill") {fill = next; fillOffset = width;}
        else break;
        end++;
      }
      // Fill is transparent to precision. A fill inside the fraction records its
      // position after rendering the complete rounded digits, before the tail.
      if (width === 0) parts.splice(decimalIndex, 1, {kind: "literal", text: "."});
      else if (width <= 3) parts.splice(index + 1, end - index - 1,
        ...parts.slice(index + 1, decimalIndex), {kind: "fractional-second", width},
        ...(fill ? [{...fill, backtrack: width - fillOffset}] : []));
      else invalid = true;
    }
  }
  return {
    raw: section.raw, body: section.body, directivesRaw: section.directivesRaw,
    condition: section.condition, color: section.color, kind, parts,
    ...(kind === "date-time" ? {dateNameLocale: section.body.match(/\[\$-([a-z]{2,3}(?:-[a-z0-9]+)+)\]/i)?.[1]} : {}),
    ...(kind === "number" ? {
      numericPattern: buildNumericPattern(section.parts),
      ...(numericFillIndex >= 0 ? {numericFillPattern: {
        before: buildNumericPattern(section.parts.slice(0, numericFillIndex)),
        after: buildNumericPattern(section.parts.slice(numericFillIndex + 1)),
      }} : {}),
    } : {}),
    ...(invalid ? {invalid: true} : {}),
  };
}

function matchesCondition(
  condition: DisplayFormatCondition | undefined,
  value: number,
): boolean {
  if (!condition) return false;
  switch (condition.comparator) {
    case ">":
      return value > condition.value;
    case "<":
      return value < condition.value;
    case ">=":
      return value >= condition.value;
    case "<=":
      return value <= condition.value;
    case "=":
      return value === condition.value;
  }
}

function isRenderableNumericSection(section: CompiledDisplayFormatSection): boolean {
  return section.kind !== "text";
}

export function compileDisplayFormat(pattern: string): CompiledDisplayFormat {
  const ast = parseDisplayFormat(pattern);
  return {
    pattern,
    ast,
    sections: ast.sections.map(compileSection),
  };
}

export function selectDisplayFormatSection(
  compiled: CompiledDisplayFormat,
  value: number | string,
): CompiledDisplayFormatSelection | null {
  if (typeof value === "string") {
    const textSection = compiled.sections[3];
    if (textSection && (textSection.kind === "text" || textSection.kind === "literal")) {
      return {
        section: textSection,
        suppressNumericSign: false,
      };
    }

    const singleSection = compiled.sections[0];
    if (
      compiled.sections.length === 1 &&
      singleSection &&
      singleSection.kind === "text"
    ) {
      return {
        section: singleSection,
        suppressNumericSign: false,
      };
    }

    return null;
  }

  for (const section of compiled.sections) {
    if (matchesCondition(section.condition, value) && isRenderableNumericSection(section)) {
      return {
        section,
        suppressNumericSign: false,
      };
    }
  }

  if (compiled.sections.some((section) => section.condition)) {
    const fallback = compiled.sections.find((section) =>
      !section.condition && isRenderableNumericSection(section),
    );
    if (fallback) {
      return {
        section: fallback,
        suppressNumericSign: false,
      };
    }
  }

  const positionalSections = compiled.sections.slice(0, Math.min(3, compiled.sections.length));
  if (value < 0 && positionalSections[1] && isRenderableNumericSection(positionalSections[1])) {
    return {
      section: positionalSections[1],
      suppressNumericSign: true,
    };
  }

  if (value === 0 && positionalSections[2] && isRenderableNumericSection(positionalSections[2])) {
    return {
      section: positionalSections[2],
      suppressNumericSign: false,
    };
  }

  const firstSection = positionalSections[0];
  if (!firstSection || !isRenderableNumericSection(firstSection)) return null;

  return {
    section: firstSection,
    suppressNumericSign: false,
  };
}
