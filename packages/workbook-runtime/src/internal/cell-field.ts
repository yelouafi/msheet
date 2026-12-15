/** Private classification for a data node; never a logical workbook value. */
export const objectField = Symbol("cell data node");
export type ScalarField = undefined | null | boolean | number | string | typeof objectField;
export interface CellFieldReader {
  (path: readonly string[]): ScalarField;
  hasOnly(path: readonly string[], allowed: readonly string[], exact?: boolean): boolean;
}

export function readDataField(value: unknown, path: readonly string[]): ScalarField {
  for (const key of path) {
    if (!value || typeof value !== "object" || !Object.hasOwn(value, key)) return undefined;
    value = (value as Record<string, unknown>)[key];
  }
  return value && typeof value === "object" ? objectField : value as ScalarField;
}
export function dataHasOnlyFields(value: unknown, path: readonly string[], allowed: readonly string[], exact?: boolean): boolean {
  for (const key of path) {
    if (!value || typeof value !== "object" || !Object.hasOwn(value, key)) return false;
    value = (value as Record<string, unknown>)[key];
  }
  return !!value && typeof value === "object" && (!exact || !Array.isArray(value) && Object.keys(value).length === allowed.length) && Object.keys(value).every(key => allowed.includes(key));
}
