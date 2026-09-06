// Compatibility exports for the current workbook engine. Resolution is a pure
// formula-language/domain operation shared with the replacement runtime.
export {
  resolveStructuredReferenceTable,
  structuredReferenceTargetsTableColumns,
  inspectStructuredReferenceResolution,
  resolveStructuredReferenceFormulaResult,
  getStructuredReferenceDependencyKeys,
  type StructuredReferenceContext,
} from "@msheet/formula-language";
