import {
  parseDisplayFormat,
  type DisplayFormatAst,
  type DisplayFormatCondition,
  type DisplayFormatPart,
  type DisplayFormatSectionAst,
} from "./display-format-parser";

export type CompiledDisplayFormatKind =
  | "number"
  | "date-time"
  | "duration"
  | "text"
  | "literal";

export type CompiledDisplayFormatPart =
  | { kind: "literal"; text: string }
  | { kind: "text"; raw: "@" }
  | { kind: "number"; raw: string }
  | { kind: "date"; field: "year" | "month" | "monthName" | "day" | "weekday" | "hour" | "minute" | "second" | "meridiem"; width?: number; style?: "short" | "long" }
  | { kind: "duration"; unit: "h" | "m" | "s" };

export interface CompiledDisplayFormatSection {
  raw: string;
  body: string;
  directivesRaw: string;
  condition?: DisplayFormatCondition;
  color?: string;
  kind: CompiledDisplayFormatKind;
  parts: CompiledDisplayFormatPart[];
  numericPattern?: string;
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
    if (part.kind === "literal" && /^[\s:]+$/.test(part.text)) continue;
    return isTimeContextCandidate(part);
  }

  for (let cursor = index + 1; cursor < parts.length; cursor++) {
    const part = parts[cursor];
    if (part.kind === "literal" && /^[\s:]+$/.test(part.text)) continue;
    return isTimeContextCandidate(part);
  }

  return false;
}

function rawFromPart(part: DisplayFormatPart): string {
  switch (part.kind) {
    case "literal":
      return part.raw ?? part.text;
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
      return { kind: "date", field: "monthName", style: "long" };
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
  };
}

function compilePlainParts(parts: DisplayFormatPart[]): CompiledDisplayFormatPart[] {
  return parts.map((part, index) => {
    switch (part.kind) {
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
  return parts.map((part) => rawFromPart(part)).join("");
}

function compileSection(section: DisplayFormatSectionAst): CompiledDisplayFormatSection {
  const hasDuration = section.parts.some((part) => part.kind === "duration");
  const hasDate = section.parts.some((part) => part.kind === "date");
  const hasNumber = section.parts.some((part) => part.kind === "number");
  const hasTextPlaceholder = section.parts.some((part) => part.kind === "text");

  if (hasDuration) {
    return {
      raw: section.raw,
      body: section.body,
      directivesRaw: section.directivesRaw,
      condition: section.condition,
      color: section.color,
      kind: "duration",
      parts: compilePlainParts(section.parts),
    };
  }

  if (hasDate) {
    return {
      raw: section.raw,
      body: section.body,
      directivesRaw: section.directivesRaw,
      condition: section.condition,
      color: section.color,
      kind: "date-time",
      parts: compilePlainParts(section.parts),
    };
  }

  if (hasNumber) {
    return {
      raw: section.raw,
      body: section.body,
      directivesRaw: section.directivesRaw,
      condition: section.condition,
      color: section.color,
      kind: "number",
      parts: compilePlainParts(section.parts),
      numericPattern: buildNumericPattern(section.parts),
    };
  }

  return {
    raw: section.raw,
    body: section.body,
    directivesRaw: section.directivesRaw,
    condition: section.condition,
    color: section.color,
    kind: hasTextPlaceholder ? "text" : "literal",
    parts: compilePlainParts(section.parts),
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
      (singleSection.kind === "text" || singleSection.kind === "literal")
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
