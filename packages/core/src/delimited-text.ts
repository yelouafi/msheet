export type DelimitedTextDelimiter = "," | "\t" | ";" | "|";

export interface DelimitedTextParseOptions {
  delimiter: DelimitedTextDelimiter;
  /** File imports can retain embedded CRLF/CR; clipboard callers keep LF normalization. */
  preserveFieldLineEndings?: boolean;
  /** Optional transport bounds, checked before retaining oversized output. */
  maxFields?: number;
  maxLength?: number;
}

export interface DelimitedTextSerializeOptions {
  delimiter: DelimitedTextDelimiter;
  preserveFieldLineEndings?: boolean;
  lineEnding?: "\n" | "\r\n";
}

export type DelimitedTextParseErrorCode = "unterminatedQuotedField" | "fieldLimit" | "textLimit";

export class DelimitedTextParseError extends Error {
  constructor(
    readonly code: DelimitedTextParseErrorCode,
    readonly offset: number,
  ) {
    super(getDelimitedTextParseErrorMessage(code));
    this.name = "DelimitedTextParseError";
  }
}

function getDelimitedTextParseErrorMessage(code: DelimitedTextParseErrorCode): string {
  switch (code) {
    case "unterminatedQuotedField":
      return "The selected delimited text contains an unterminated quoted field.";
    case "fieldLimit": return "The selected delimited text contains too many fields.";
    case "textLimit": return "The selected delimited text is too large.";
  }
}

function readLineBreak(text: string, index: number): { nextIndex: number } | null {
  const char = text[index];
  if (char === "\n") return { nextIndex: index + 1 };
  if (char !== "\r") return null;
  return { nextIndex: text[index + 1] === "\n" ? index + 2 : index + 1 };
}

export function parseDelimitedText(
  text: string,
  options: DelimitedTextParseOptions,
): string[][] {
  for (const limit of [options.maxFields, options.maxLength]) {
    if (limit !== undefined && (!Number.isSafeInteger(limit) || limit < 0))
      throw new TypeError("Delimited text limits must be nonnegative safe integers.");
  }
  if (options.maxLength !== undefined && text.length > options.maxLength)
    throw new DelimitedTextParseError("textLimit", options.maxLength);
  if (text.length === 0) return [];

  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let quoteState: "none" | "open" | "closed" = "none";
  let index = 0;
  let lastTokenWasRecordBreak = false;
  let fields = 0;

  const pushField = () => {
    if (options.maxFields !== undefined && fields >= options.maxFields)
      throw new DelimitedTextParseError("fieldLimit", index);
    fields++;
    row.push(field);
    field = "";
    quoteState = "none";
  };

  const pushRow = () => {
    pushField();
    rows.push(row);
    row = [];
  };

  while (index < text.length) {
    const lineBreak = readLineBreak(text, index);
    if (lineBreak) {
      if (quoteState === "open") {
        field += options.preserveFieldLineEndings ? text.slice(index, lineBreak.nextIndex) : "\n";
      } else {
        pushRow();
        lastTokenWasRecordBreak = true;
      }
      index = lineBreak.nextIndex;
      continue;
    }

    const char = text[index];
    lastTokenWasRecordBreak = false;

    if (char === "\"") {
      if (quoteState === "open") {
        if (text[index + 1] === "\"") {
          field += "\"";
          index += 2;
          continue;
        }
        quoteState = "closed";
      } else if (quoteState === "none" && field.length === 0) {
        quoteState = "open";
      } else {
        field += "\"";
      }
      index += 1;
      continue;
    }

    if (char === options.delimiter && quoteState !== "open") {
      pushField();
      index += 1;
      continue;
    }

    field += char;
    index += 1;
  }

  if (quoteState === "open") {
    throw new DelimitedTextParseError("unterminatedQuotedField", text.length);
  }

  if (!lastTokenWasRecordBreak || row.length > 0 || field.length > 0) {
    pushField();
    rows.push(row);
  }

  return rows;
}

// Rarest in field data first: a delimiter that consistently splits every record wins over the comma, which also
// appears in decimal numbers (`1,5;2,5`) and prose.
const SNIFF_CANDIDATES: readonly DelimitedTextDelimiter[] = ["\t", "|", ";", ","];

/**
 * Guess the delimiter of delimited text from its first records (at most `maxRecords`, within `maxLength` characters):
 * the candidate whose modal field count (at least 2) covers the largest share of non-empty records (one holding only
 * delimiters is not empty), then the one leaving fewer quotes inside unquoted fields (a sign of splitting inside
 * quoted fields), then the rarer candidate.
 * Quoted fields are respected. Null when no candidate splits the sample. Never called by `parseDelimitedText`;
 * callers that sniff pass the result explicitly.
 */
export function sniffDelimiter(text: string, maxRecords = 20, maxLength = 65_536): DelimitedTextDelimiter | null {
  let best: DelimitedTextDelimiter | null = null, bestShare = 0, bestStrays = 0;
  for (const delimiter of SNIFF_CANDIDATES) {
    const counts = new Map<number, number>();
    let records = 0, strays = 0, fields = 1, content = false, quote: "none" | "open" | "closed" = "none", fieldStart = true, index = 0;
    const end = Math.min(text.length, maxLength);
    const pushRecord = () => {
      if (content) {records++; counts.set(fields, (counts.get(fields) ?? 0) + 1);}
      fields = 1; content = false; quote = "none"; fieldStart = true;
    };
    for (; index < end && records < maxRecords; index++) {
      const char = text[index];
      if (quote === "open") {
        if (char === "\"") {
          if (text[index + 1] === "\"") index++;
          else quote = "closed";
        }
      } else if (char === "\n" || char === "\r") {
        if (char === "\r" && text[index + 1] === "\n") index++;
        pushRecord();
      } else if (char === delimiter) {
        fields++; fieldStart = true; quote = "none"; content = true;
      } else {
        if (char === "\"") {if (fieldStart) quote = "open"; else strays++;}
        content = true; fieldStart = false;
      }
    }
    // A record cut by the sample bound is incomplete; one ending the text counts.
    if (index >= text.length && quote !== "open") pushRecord();
    let mode = 0, modeCount = 0;
    for (const [count, times] of counts) if (times > modeCount || times === modeCount && count > mode) {mode = count; modeCount = times;}
    const share = records ? modeCount / records : 0;
    if (mode >= 2 && (share > bestShare || share === bestShare && strays < bestStrays)) {best = delimiter; bestShare = share; bestStrays = strays;}
  }
  return best;
}

function normalizeSerializedField(value: string): string {
  return value.replace(/\r\n?/g, "\n");
}

function shouldQuoteField(
  value: string,
  delimiter: DelimitedTextDelimiter,
  quoteEmptySingleField: boolean,
): boolean {
  return (
    (quoteEmptySingleField && value === "")
    || value.includes("\"")
    || value.includes(delimiter)
    || value.includes("\n")
    || value.includes("\r")
    || value.startsWith(" ")
    || value.endsWith(" ")
    || value.startsWith("\t")
    || value.endsWith("\t")
  );
}

function serializeDelimitedField(
  value: string,
  delimiter: DelimitedTextDelimiter,
  quoteEmptySingleField: boolean,
  preserveFieldLineEndings: boolean,
): string {
  const normalized = preserveFieldLineEndings ? value : normalizeSerializedField(value);
  if (!shouldQuoteField(normalized, delimiter, quoteEmptySingleField)) {
    return normalized;
  }
  return `"${normalized.replace(/"/g, "\"\"")}"`;
}

export function serializeDelimitedText(
  rows: readonly (readonly string[])[],
  options: DelimitedTextSerializeOptions,
): string {
  const lineEnding = options.lineEnding ?? "\n";
  return rows
    .map((row) => {
      const fields = row.length > 0 ? row : [""];
      const quoteEmptySingleField = fields.length === 1;
      return fields
        .map((value) =>
          serializeDelimitedField(
            value,
            options.delimiter,
            quoteEmptySingleField,
            options.preserveFieldLineEndings === true,
          ))
        .join(options.delimiter);
    })
    .join(lineEnding);
}
