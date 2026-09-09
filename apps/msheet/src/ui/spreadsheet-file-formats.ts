/** Legacy file commands own their adapter imports; shared presentation does not. */
export {NativeWorkbookFormatError, NATIVE_WORKBOOK_EXTENSION, NATIVE_WORKBOOK_MIME_TYPE,
  parseNativeWorkbook, type NativeWorkbookFormatErrorCode} from "@msheet/msheet-format";
export {parseXlsxWorkbook, XlsxWorkbookFormatError, XLSX_WORKBOOK_EXTENSION,
  XLSX_WORKBOOK_MIME_TYPE, type XlsxWorkbookFormatErrorCode} from "@msheet/workbook-xlsx";
