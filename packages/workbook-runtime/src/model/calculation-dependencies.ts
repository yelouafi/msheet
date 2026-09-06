/** Actual reads observed during one formula's committed evaluation. Worksheet
 * names remain explicit so unresolved references can be invalidated on creation. */
export interface CalculationDependencies {
  readonly visibility: readonly {readonly sheet: string; readonly row: number; readonly kind: "filtered" | "hidden"}[];
  readonly tables: readonly {readonly name: string | null; readonly sheetId: string}[];
  readonly functions: readonly { readonly id: string; readonly volatile: boolean }[];
  readonly occupancy: readonly CalculationRangeRead[];
  readonly values: readonly CalculationRangeRead[];
  readonly inputs: readonly CalculationRangeRead[];
  readonly names: readonly { readonly name: string; readonly qualifier: string | null; readonly sheetId: string }[];
}
export interface CalculationRangeRead {
  readonly sheet: string;
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}
