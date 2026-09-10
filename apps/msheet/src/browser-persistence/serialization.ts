import type {NativeWorkbookDocumentV1 as PersistedState} from "@msheet/msheet-format";

/** Scheduling controls for cooperative workbook serialization. */
export interface PersistedStateSerializationOptions {
  entriesPerChunk?: number;
  shouldContinue?: () => boolean;
  yieldToHost?: () => Promise<void>;
}

export class PersistedStateSerializationCancelledError extends Error {
  constructor() {
    super("Persisted-state serialization was superseded.");
    this.name = "PersistedStateSerializationCancelledError";
  }
}

const DEFAULT_ENTRIES_PER_CHUNK = 1_000;
const TOP_LEVEL_RECORD_KEYS = new Set([
  "namedRanges",
  "tables",
  "pivotSources",
  "pivotTables",
  "sheetObjects",
]);

function defaultYieldToHost(): Promise<void> {
  if (typeof MessageChannel === "function") {
    return new Promise((resolve) => {
      const channel = new MessageChannel();
      channel.port1.onmessage = () => {
        channel.port1.close();
        channel.port2.close();
        resolve();
      };
      channel.port2.postMessage(undefined);
    });
  }

  return new Promise((resolve) => globalThis.setTimeout(resolve, 0));
}

/**
 * Serializes the large cell maps in bounded tasks so autosave does not turn
 * JSON.stringify of the whole workbook into one long browser task.
 */
export async function serializePersistedState(
  state: PersistedState,
  options: PersistedStateSerializationOptions = {},
): Promise<string> {
  const entriesPerChunk = Math.max(
    1,
    Math.floor(options.entriesPerChunk ?? DEFAULT_ENTRIES_PER_CHUNK),
  );
  const shouldContinue = options.shouldContinue ?? (() => true);
  const yieldToHost = options.yieldToHost ?? defaultYieldToHost;
  const pieces: string[] = [];
  let entriesUntilYield = entriesPerChunk;

  const checkpoint = async (): Promise<void> => {
    entriesUntilYield -= 1;
    if (entriesUntilYield > 0) return;
    if (!shouldContinue()) {
      throw new PersistedStateSerializationCancelledError();
    }
    await yieldToHost();
    if (!shouldContinue()) {
      throw new PersistedStateSerializationCancelledError();
    }
    entriesUntilYield = entriesPerChunk;
  };

  const appendRecord = async (
    record: Record<string, unknown>,
    appendValue?: (key: string, value: unknown) => Promise<void>,
  ): Promise<void> => {
    pieces.push("{");
    let wroteEntry = false;
    for (const [key, value] of Object.entries(record)) {
      const serializedValue = appendValue ? null : JSON.stringify(value);
      if (!appendValue && serializedValue === undefined) continue;
      if (wroteEntry) pieces.push(",");
      pieces.push(JSON.stringify(key), ":");
      if (appendValue) {
        await appendValue(key, value);
      } else {
        pieces.push(serializedValue as string);
      }
      wroteEntry = true;
      await checkpoint();
    }
    pieces.push("}");
  };

  const appendSheet = async (sheet: PersistedState["sheets"][string]): Promise<void> => {
    pieces.push("{");
    let wroteProperty = false;
    for (const [key, value] of Object.entries(sheet)) {
      const serializedValue = key === "cells" ? null : JSON.stringify(value);
      if (key !== "cells" && serializedValue === undefined) continue;
      if (wroteProperty) pieces.push(",");
      pieces.push(JSON.stringify(key), ":");
      if (key === "cells") {
        await appendRecord(value as Record<string, unknown>);
      } else {
        pieces.push(serializedValue as string);
      }
      wroteProperty = true;
    }
    pieces.push("}");
  };

  pieces.push("{");
  let wroteTopLevelProperty = false;
  for (const [key, value] of Object.entries(state)) {
    const serializedValue = key === "sheets" || TOP_LEVEL_RECORD_KEYS.has(key)
      ? null
      : JSON.stringify(value);
    if (serializedValue === undefined) continue;
    if (wroteTopLevelProperty) pieces.push(",");
    pieces.push(JSON.stringify(key), ":");
    if (key === "sheets") {
      await appendRecord(
        value as Record<string, unknown>,
        async (_sheetId, sheet) => appendSheet(
          sheet as PersistedState["sheets"][string],
        ),
      );
    } else if (TOP_LEVEL_RECORD_KEYS.has(key)) {
      await appendRecord(value as Record<string, unknown>);
    } else {
      pieces.push(serializedValue as string);
    }
    wroteTopLevelProperty = true;
  }
  pieces.push("}");

  if (!shouldContinue()) {
    throw new PersistedStateSerializationCancelledError();
  }
  return pieces.join("");
}
