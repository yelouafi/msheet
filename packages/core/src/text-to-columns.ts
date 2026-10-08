export type SpreadsheetTextToColumnsQuote = "double" | "single" | "none";

export interface SpreadsheetTextToColumnsParseOptions {
  delimiter: string;
  quote: SpreadsheetTextToColumnsQuote;
  maxFields?: number;
  maxLength?: number;
}

export class TextToColumnsLimitError extends Error {
  constructor(readonly limit: "fields" | "length", readonly offset: number) {
    super(`Text to Columns ${limit} limit exceeded.`);
    this.name = "TextToColumnsLimitError";
  }
}

export type SpreadsheetTextToColumnsParseErrorCode =
  | "invalidDelimiter"
  | "delimiterMatchesQuote"
  | "unterminatedQuote";

export class SpreadsheetTextToColumnsParseError extends Error {
  constructor(
    readonly code: SpreadsheetTextToColumnsParseErrorCode,
    readonly offset: number,
  ) {
    super(code === "unterminatedQuote"
      ? "The source text contains an unterminated quoted field."
      : code === "delimiterMatchesQuote"
        ? "The delimiter and quote character must be different."
        : "The delimiter must contain exactly one character.");
    this.name = "SpreadsheetTextToColumnsParseError";
  }
}

function quoteCharacter(quote: SpreadsheetTextToColumnsQuote): string | null {
  return quote === "double" ? "\"" : quote === "single" ? "'" : null;
}

function isSingleCharacter(value: string): boolean {
  return Array.from(value).length === 1;
}

/** Splits one cell into columns while honoring the selected text qualifier. */
export function parseTextToColumnsRow(
  text: string,
  options: SpreadsheetTextToColumnsParseOptions,
): string[] {
  for (const limit of [options.maxFields, options.maxLength]) {
    if (limit !== undefined && (!Number.isSafeInteger(limit) || limit < 0))
      throw new TypeError("Text to Columns limits must be nonnegative safe integers.");
  }
  if (options.maxLength !== undefined && text.length > options.maxLength)
    throw new TextToColumnsLimitError("length", options.maxLength);
  if (!isSingleCharacter(options.delimiter)) {
    throw new SpreadsheetTextToColumnsParseError("invalidDelimiter", 0);
  }
  const quote = quoteCharacter(options.quote);
  if (quote === options.delimiter) {
    throw new SpreadsheetTextToColumnsParseError("delimiterMatchesQuote", 0);
  }

  const fields: string[] = [];
  let field = "";
  let quoteState: "none" | "open" | "closed" = "none";
  let index = 0;

  const pushField = () => {
    if (options.maxFields !== undefined && fields.length >= options.maxFields)
      throw new TextToColumnsLimitError("fields", index);
    fields.push(field);
    field = "";
    quoteState = "none";
  };

  while (index < text.length) {
    if (quote && text.startsWith(quote, index)) {
      if (quoteState === "open") {
        if (text.startsWith(quote, index + quote.length)) {
          field += quote;
          index += quote.length * 2;
          continue;
        }
        quoteState = "closed";
      } else if (quoteState === "none" && field.length === 0) {
        quoteState = "open";
      } else {
        field += quote;
      }
      index += quote.length;
      continue;
    }

    if (text.startsWith(options.delimiter, index) && quoteState !== "open") {
      pushField();
      index += options.delimiter.length;
      continue;
    }

    field += text[index];
    index += 1;
  }

  if (quoteState === "open") {
    throw new SpreadsheetTextToColumnsParseError("unterminatedQuote", text.length);
  }
  pushField();
  return fields;
}
