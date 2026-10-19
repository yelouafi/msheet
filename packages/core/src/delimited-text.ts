export type DelimitedTextDelimiter = "," | "\t";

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
