import type { CellFormat } from "@msheet/core/types";
import { isNumericValue } from "@msheet/core/numeric";
import { isFormulaInput } from "@msheet/formula-language";
import {
  createCellDataFromInput,
  PREPARED_CELL_INPUT_KIND,
  type PreparedCellInputBatch,
  type SpreadsheetSettings,
} from "@msheet/workbook";
import { parseTSV } from "./clipboard";

export type TextPasteSettings = Pick<
  SpreadsheetSettings,
  | "dateOrderPreference"
  | "decimalSeparator"
  | "functionLanguage"
  | "locale"
  | "thousandsSeparator"
>;

export interface TextPastePreparationInput {
  settings: TextPasteSettings;
  text: string;
}

export const PREPARED_TEXT_PASTE_CELL_KIND = PREPARED_CELL_INPUT_KIND;
export type PreparedTextPaste = PreparedCellInputBatch;

export interface TextPastePreparationExecutor {
  prepare(input: TextPastePreparationInput): Promise<PreparedTextPaste>;
}

export interface TextPasteCommitScheduler {
  chunkSize: number;
  yieldToHost(): Promise<void>;
}

const MAX_TEXT_PASTE_PARSE_CACHE_SIZE = 16_384;

function getTemporalKindCode(kind: "date" | "time" | "date-time"): number {
  if (kind === "date") return 1;
  if (kind === "time") return 2;
  return 3;
}

/**
 * Parses and classifies plain-text clipboard data into a compact serializable
 * command. Typed-array columns keep worker delivery proportional to the input
 * bytes rather than the number of nested JavaScript objects.
 */
export function prepareTextPaste(
  input: TextPastePreparationInput,
): PreparedTextPaste {
  const rows = parseTSV(input.text);
  const rowLengths = Uint32Array.from(rows.map((row) => row.length));
  const cellCount = rowLengths.reduce((total, length) => total + length, 0);
  const inputDictionary = [""];
  const inputIndexes = new Uint32Array(cellCount);
  const inputIndexByValue = new Map<string, number>([["", 0]]);
  const kinds = new Uint8Array(cellCount);
  const numericValues = new Float64Array(cellCount);
  const fractionDigits = new Uint16Array(cellCount);
  const sourceFlags = new Uint8Array(cellCount);
  const temporalKinds = new Uint8Array(cellCount);
  const formats: Record<number, CellFormat> = {};
  const parsedInputs = new Map<string, ReturnType<typeof createCellDataFromInput>>();
  let columnCount = 0;
  let index = 0;

  const internInput = (value: string): number => {
    const existingIndex = inputIndexByValue.get(value);
    if (existingIndex !== undefined) return existingIndex;
    const dictionaryIndex = inputDictionary.length;
    inputDictionary.push(value);
    inputIndexByValue.set(value, dictionaryIndex);
    return dictionaryIndex;
  };

  for (const row of rows) {
    columnCount = Math.max(columnCount, row.length);
    for (const cellInput of row) {
      if (cellInput === "") {
        kinds[index] = PREPARED_TEXT_PASTE_CELL_KIND.blank;
        index += 1;
        continue;
      }
      if (isFormulaInput(cellInput)) {
        kinds[index] = PREPARED_TEXT_PASTE_CELL_KIND.formula;
        inputIndexes[index] = internInput(cellInput);
        index += 1;
        continue;
      }

      let cell = parsedInputs.get(cellInput);
      if (!cell) {
        cell = createCellDataFromInput(cellInput, input.settings);
        if (parsedInputs.size < MAX_TEXT_PASTE_PARSE_CACHE_SIZE) {
          parsedInputs.set(cellInput, cell);
        }
      }
      let preparedInput = cell.input;
      if (cell.format) formats[index] = cell.format;
      switch (cell.source?.kind) {
        case "number":
          kinds[index] = PREPARED_TEXT_PASTE_CELL_KIND.number;
          if (isNumericValue(cell.value)) numericValues[index] = cell.value.value;
          fractionDigits[index] = cell.source.fractionDigits;
          sourceFlags[index] = cell.source.isPercent ? 1 : 0;
          break;
        case "boolean":
          kinds[index] = PREPARED_TEXT_PASTE_CELL_KIND.boolean;
          sourceFlags[index] = cell.value === true ? 1 : 0;
          break;
        case "temporal":
          kinds[index] = PREPARED_TEXT_PASTE_CELL_KIND.temporal;
          if (isNumericValue(cell.value)) numericValues[index] = cell.value.value;
          temporalKinds[index] = getTemporalKindCode(cell.source.temporalKind);
          break;
        case "formula":
          kinds[index] = PREPARED_TEXT_PASTE_CELL_KIND.formula;
          preparedInput = cellInput;
          break;
        case "text":
        default:
          kinds[index] = PREPARED_TEXT_PASTE_CELL_KIND.text;
          break;
      }
      inputIndexes[index] = internInput(preparedInput);
      index += 1;
    }
  }

  return {
    columnCount,
    formats,
    fractionDigits,
    inputDictionary,
    inputIndexes,
    kinds,
    numericValues,
    rowLengths,
    sourceFlags,
    temporalKinds,
  };
}

export const synchronousTextPastePreparationExecutor: TextPastePreparationExecutor = {
  prepare: (input) => Promise.resolve(prepareTextPaste(input)),
};

export const synchronousTextPasteCommitScheduler: TextPasteCommitScheduler = {
  chunkSize: Number.POSITIVE_INFINITY,
  yieldToHost: () => Promise.resolve(),
};
