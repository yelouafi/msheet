import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useConditionalFormatReferenceStoreBridge() {
  const setConditionalFormatInputRefs = useSpreadsheetStore(
    (state) => state.setConditionalFormatInputRefs,
  );

  return {
    setConditionalFormatInputRefs,
  };
}
