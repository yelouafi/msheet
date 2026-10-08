/** Format-neutral text clipboard codec. No workbook or browser dependencies. */
function escapeTSVField(value: string): string {
  if (/[\"\t\r\n]/.test(value)) {
    return `"${value.replace(/"/g, "\"\"")}"`;
  }
  return value;
}

export function stringifyTSV(rows: readonly (readonly string[])[]): string {
  // A lone empty field must not become an empty document or an ignorable
  // trailing host newline when parsed again.
  return rows.map((row) => row.length === 1 && row[0] === ""
    ? '""' : row.map(escapeTSVField).join("\t")).join("\n");
}

export class ClipboardTextLimitError extends RangeError {}

export function parseTSV(text: string, maxFields = Infinity): string[][] {
  if (maxFields !== Infinity && (!Number.isSafeInteger(maxFields) || maxFields < 1)) throw new RangeError("Invalid clipboard field limit.");
  if (text === "") return [];

  const rows: string[][] = [[]];
  let fieldParts: string[] | null = null;
  let fieldIsEmpty = true;
  let inQuotes = false;
  let segmentStart = 0;
  let fields = 0;

  const appendSegment = (end: number): void => {
    if (end <= segmentStart) return;
    (fieldParts ??= []).push(text.slice(segmentStart, end));
    fieldIsEmpty = false;
  };

  const finishField = (end: number): void => {
    if (++fields > maxFields) throw new ClipboardTextLimitError("Clipboard text contains too many cells.");
    const tail = text.slice(segmentStart, end);
    if (fieldParts) {
      if (tail !== "") fieldParts.push(tail);
      rows[rows.length - 1]!.push(fieldParts.join(""));
    } else {
      rows[rows.length - 1]!.push(tail);
    }
    fieldParts = null;
    fieldIsEmpty = true;
  };

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];

    if (inQuotes) {
      // Quoted fields may contain long text and embedded delimiters. Only the
      // next quote can change parser state; scan that segment in native code.
      const quote = text.indexOf('"', i);
      if (quote === -1) break;
      i = quote;
      if (i + 1 < text.length && text[i + 1] === "\"") {
        appendSegment(i);
        (fieldParts ??= []).push("\"");
        fieldIsEmpty = false;
        i++;
        segmentStart = i + 1;
      } else {
        appendSegment(i);
        inQuotes = false;
        segmentStart = i + 1;
      }
      continue;
    }

    if (ch === "\"" && fieldIsEmpty) {
      inQuotes = true;
      segmentStart = i + 1;
      continue;
    }

    if (ch === "\t") {
      finishField(i);
      segmentStart = i + 1;
      continue;
    }

    if (ch === "\r" || ch === "\n") {
      finishField(i);
      if (ch === "\r" && i + 1 < text.length && text[i + 1] === "\n") {
        i++;
      }
      rows.push([]);
      segmentStart = i + 1;
      continue;
    }

    fieldIsEmpty = false;
  }

  if (segmentStart === text.length && fieldParts === null && rows[rows.length - 1].length === 0 && /(?:\r?\n)$/.test(text)) {
    rows.pop();
    return rows;
  }
  finishField(text.length);

  const lastRow = rows[rows.length - 1];
  if (lastRow.length === 1 && lastRow[0] === "" && /(?:\r?\n)$/.test(text)) {
    rows.pop();
  }

  return rows;
}
