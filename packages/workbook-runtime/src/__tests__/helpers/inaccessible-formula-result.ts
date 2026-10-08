/** An unexpected host failure, distinct from invalid scalar/array data that
 * becomes a spreadsheet #VALUE! result. Used to exercise atomic rollback. */
export function inaccessibleFormulaResult() {
  return Object.defineProperty({kind: "array" as const, height: 1, width: 1, values: [[null]]}, "values", {
    get() {throw new Error("Host result unavailable");},
  });
}
