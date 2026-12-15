import {isStoredProgramRoot} from "../../internal/stored-program-root";
import {materializeStoredProgram, type StoredFormulaProgram} from "../../internal/stored-formula-program";
import {storedCells, type CellStore} from "../../internal/cell-store";
import {isCellStoreRoot} from "../../internal/cell-store-root";

/** Preserve the content coverage of internal-state assertions after stores
 * became opaque. Root markers alone cannot establish logical equality. */
export function logicalStorageData(value: unknown): unknown {
  if (!value || typeof value !== "object") return value;
  if (isStoredProgramRoot(value)) return logicalStorageData(materializeStoredProgram(value as StoredFormulaProgram));
  if (isCellStoreRoot(value)) return [...storedCells(value as CellStore<unknown>)].map(([row, col, payload]) =>
    [row, col, logicalStorageData(payload)]);
  if (Array.isArray(value)) return value.map(logicalStorageData);
  return Object.fromEntries(Object.entries(value).map(([key, entry]) => [key, logicalStorageData(entry)]));
}
