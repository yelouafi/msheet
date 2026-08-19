import type { XlsxWarningCode } from "../src/index";

export const LIBREOFFICE_XLSX_CORPUS_REVISION =
  "365de006d14c50ea7de82330f780d58c10518718";
export const APACHE_POI_XLSX_CORPUS_REVISION =
  "29c9cacc354613eedf6c7ee24007a597f64c1951";
export const GOOGLE_SHEETS_CLASS_DATA_DOCUMENT_ID =
  "1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgvE2upms";

export type XlsxCorpusSource =
  | "libreoffice"
  | "apache-poi"
  | "google-sheets";

export interface XlsxCorpusCellExpectation {
  sheet: string;
  address: string;
  input: string;
}

export interface XlsxCorpusCellNumberFormatExpectation {
  sheet: string;
  address: string;
  numberFormat: string;
}

export interface XlsxCorpusRangeExpectation {
  sheet: string;
  range: string;
}

export interface XlsxCorpusFreezeExpectation {
  sheet: string;
  rows: number;
  columns: number;
}

export interface XlsxCorpusPrintScalingExpectation {
  sheet: string;
  kind: "actual" | "percentage" | "fit-width" | "fit-height" | "fit-page";
  percentage?: number;
}

export interface XlsxCorpusConditionalFormatExpectation {
  sheet: string;
  type: string;
  count: number;
  range?: string;
}

export interface XlsxCorpusAxisSizeExpectation {
  sheet: string;
  index: number;
  pixels: number;
  tolerance?: number;
}

export interface XlsxCorpusTableColumnExpectation {
  name: string;
  totalFunction?: string;
  customFormula?: string;
}

export interface XlsxCorpusTableExpectation {
  name: string;
  sheet: string;
  range: string;
  showTotals: boolean;
  columns: XlsxCorpusTableColumnExpectation[];
}

export interface XlsxCorpusNamedRangeExpectation {
  name: string;
  sheet: string;
  range: string;
}

export interface XlsxCorpusExpectation {
  dateSystem?: "1900" | "1904";
  sheetNames?: string[];
  cells?: XlsxCorpusCellExpectation[];
  cellNumberFormats?: XlsxCorpusCellNumberFormatExpectation[];
  filterRanges?: XlsxCorpusRangeExpectation[];
  freezePanes?: XlsxCorpusFreezeExpectation[];
  printScaling?: XlsxCorpusPrintScalingExpectation[];
  conditionalFormats?: XlsxCorpusConditionalFormatExpectation[];
  columnWidths?: XlsxCorpusAxisSizeExpectation[];
  rowHeights?: XlsxCorpusAxisSizeExpectation[];
  hiddenColumns?: { sheet: string; index: number; hidden: boolean }[];
  hiddenRows?: { sheet: string; index: number; hidden: boolean }[];
  tables?: XlsxCorpusTableExpectation[];
  sheetVisibilities?: { sheet: string; visibility: "visible" | "hidden" }[];
  namedRanges?: XlsxCorpusNamedRangeExpectation[];
  dataValidationCounts?: { sheet: string; count: number }[];
  minimumBorderEdges?: { sheet: string; count: number }[];
  sourceWarningCodes?: XlsxWarningCode[];
}

export interface XlsxCorpusFixture {
  id: string;
  source: XlsxCorpusSource;
  file: string;
  sha256: string;
  feature: string;
  upstreamAssertions: string[];
  expectation: XlsxCorpusExpectation;
  /**
   * Stable check keys that are known to miss the upstream oracle today.
   * The corpus test requires this list to match exactly: new regressions fail,
   * and fixed gaps require an intentional manifest promotion.
   */
  expectedFailingChecks: string[];
  /** Stable check keys known to fail only after format-native export and reimport. */
  expectedRoundtripFailingChecks?: string[];
  /** Stable check keys known to change only after a LibreOffice open/resave cycle. */
  expectedLibreOfficeFailingChecks?: string[];
}

export const XLSX_CORPUS_FIXTURES: readonly XlsxCorpusFixture[] = [
  {
    id: "libreoffice-cell-values",
    source: "libreoffice",
    file: "cell-value.xlsx",
    sha256: "dd44d55e56de00dfcf597d68d0b7661e90b17dd6a38a8b29cfb1d79a5464679c",
    feature: "numeric and shared-string cell values",
    upstreamAssertions: [
      "sc/qa/unit/subsequent_filters_test.cxx:testCellValueXLSX",
      "sc/qa/unit/data/contentCSV/cell-value.csv",
    ],
    expectation: {
      sheetNames: ["Sheet1", "Sheet2", "Sheet3"],
      cells: [
        { sheet: "Sheet1", address: "A1", input: "-2012" },
        { sheet: "Sheet1", address: "E1", input: "2012" },
        { sheet: "Sheet1", address: "A2", input: "-3.14" },
        { sheet: "Sheet1", address: "D2", input: "3.14" },
        { sheet: "Sheet1", address: "A3", input: "H" },
        { sheet: "Sheet1", address: "B3", input: "Hello, Calc!" },
      ],
    },
    expectedFailingChecks: [],
  },
  {
    id: "libreoffice-preserve-whitespace",
    source: "libreoffice",
    file: "preserve-whitespace.xlsx",
    sha256: "9728cae72a31de518a0c5acc3317cab6f70ae3bb7d247097d1b686da5e36fe65",
    feature: "leading whitespace in shared strings",
    upstreamAssertions: [
      "sc/qa/unit/subsequent_export_test3.cxx:testPreserveTextWhitespaceXLSX",
    ],
    expectation: {
      cells: [{ sheet: "Sheet1", address: "A1", input: "   abc" }],
    },
    expectedFailingChecks: [],
  },
  {
    id: "libreoffice-autofilter-range",
    source: "libreoffice",
    file: "autofilter.xlsx",
    sha256: "fcd5b6599e2c25cbe5aa7f89f44ffeaaf72e6240b51be0d4bd4c22ae0bcde7f4",
    feature: "worksheet AutoFilter range",
    upstreamAssertions: [
      "sc/qa/unit/subsequent_filters_test2.cxx:testAutofilterXLSX",
    ],
    expectation: {
      filterRanges: [{ sheet: "Sheet1", range: "A1:C5" }],
    },
    expectedFailingChecks: [],
  },
  {
    id: "libreoffice-color-scales",
    source: "libreoffice",
    file: "colorscale.xlsx",
    sha256: "ce50c450bc80b85be700aa90344d327816eeeab6d9c7635e1b08595530a8924d",
    feature: "two- and three-stop conditional-format color scales",
    upstreamAssertions: [
      "sc/qa/unit/cond_format.cxx:testColorScaleXLSX",
      "sc/qa/unit/cond_format.cxx:testColorScaleExportXLSX",
    ],
    expectation: {
      conditionalFormats: [
        { sheet: "Sheet1", type: "colorScale", count: 3 },
        { sheet: "Sheet2", type: "colorScale", count: 3 },
      ],
    },
    expectedFailingChecks: [],
  },
  {
    id: "libreoffice-frozen-panes",
    source: "libreoffice",
    file: "freezePaneStartCell.xlsx",
    sha256: "a1252dc9e87a593026d4bac29b26b2eca6d88129d903ee6bd24293f07b0aee19",
    feature: "combined frozen row and column panes",
    upstreamAssertions: [
      "sc/qa/unit/data/xlsx/freezePaneStartCell.xlsx:xl/worksheets/sheet1.xml",
    ],
    expectation: {
      freezePanes: [{ sheet: "Sheet1", rows: 10, columns: 5 }],
    },
    expectedFailingChecks: [],
  },
  {
    id: "libreoffice-page-scale",
    source: "libreoffice",
    file: "page_scale.xlsx",
    sha256: "d56bb58e86002d3498ecb845231c8306b5f282998d6b559d231805f7aadcb770",
    feature: "percentage print scaling",
    upstreamAssertions: [
      "sc/qa/unit/data/xlsx/page_scale.xlsx:xl/worksheets/sheet1.xml",
    ],
    expectation: {
      printScaling: [{ sheet: "Sheet1", kind: "percentage", percentage: 90 }],
    },
    expectedFailingChecks: [],
  },
  {
    id: "libreoffice-table-total-function",
    source: "libreoffice",
    file: "totalsRowFunction.xlsx",
    sha256: "174fb09653d8fb6cabae2df96f611f20ff8f5547d83f4a3c50474173733cd63e",
    feature: "table bounds, columns, and standard total function",
    upstreamAssertions: [
      "sc/qa/unit/subsequent_export_test5.cxx:testTotalsRowFunction",
    ],
    expectation: {
      tables: [{
        name: "PresentPlanner",
        sheet: "Present planner",
        range: "B2:G7",
        showTotals: true,
        columns: [
          { name: "WHEN" },
          { name: "WHO" },
          { name: "WHAT" },
          { name: "WHERE" },
          { name: "HOW MUCH", totalFunction: "sum" },
          { name: "NOTES" },
        ],
      }],
    },
    expectedFailingChecks: [],
  },
  {
    id: "libreoffice-cell-borders",
    source: "libreoffice",
    file: "cell-borders.xlsx",
    sha256: "edd882ecf3faaea2950c95d347a22b907918e6e2f883891cdfac8945778c4df7",
    feature: "Excel border line styles on otherwise-empty cells",
    upstreamAssertions: [
      "sc/qa/unit/subsequent_export_test.cxx:testCellBordersXLSX",
    ],
    expectation: {
      minimumBorderEdges: [{ sheet: "Borders", count: 12 }],
    },
    expectedFailingChecks: [],
  },
  {
    id: "libreoffice-hidden-sheets",
    source: "libreoffice",
    file: "hidden_sheets.xlsx",
    sha256: "837080e7711525b62104cc8a675d26b5903365ea25c0bb016ce3caa17f13761d",
    feature: "worksheet visibility",
    upstreamAssertions: [
      "sc/qa/unit/subsequent_filters_test2.cxx:testHiddenSheetsXLSX",
    ],
    expectation: {
      sheetVisibilities: [
        { sheet: "Sheet1", visibility: "hidden" },
        { sheet: "Sheet2", visibility: "visible" },
        { sheet: "Sheet3", visibility: "hidden" },
      ],
    },
    expectedFailingChecks: [],
  },
  {
    id: "libreoffice-global-named-ranges",
    source: "libreoffice",
    file: "named-ranges-global.xlsx",
    sha256: "8fe1f4a558fe51bf5807aff77c0fe6c6f6581bad395a9ee1f01d1fe016e87bfa",
    feature: "workbook-scoped named ranges",
    upstreamAssertions: [
      "sc/qa/unit/subsequent_filters_test.cxx:testRangeNameXLSX",
    ],
    expectation: {
      namedRanges: [
        { name: "Global1", sheet: "Sheet1", range: "A1:A1" },
        { name: "Global2", sheet: "Sheet1", range: "A2:A2" },
        { name: "Global3", sheet: "Sheet1", range: "A1:A4" },
        { name: "Global6", sheet: "Sheet2", range: "B1:B1" },
      ],
    },
    expectedFailingChecks: [],
  },
  {
    id: "libreoffice-x14-data-validation",
    source: "libreoffice",
    file: "data_validation_test.xlsx",
    sha256: "a9537c68719201cc64b35a6185bb5cbb602ce9d9e8d9d38a629846a67ac42488",
    feature: "x14 extension-list data validation",
    upstreamAssertions: [
      "sc/qa/unit/subsequent_export_test4.cxx:testDataValidationExport",
    ],
    expectation: {
      dataValidationCounts: [{ sheet: "Sheet1", count: 4 }],
    },
    expectedFailingChecks: [],
    expectedLibreOfficeFailingChecks: ["dataValidation:Sheet1"],
  },
  {
    id: "libreoffice-table-custom-total",
    source: "libreoffice",
    file: "TableStyleTest.xlsx",
    sha256: "48293a9961176b34a6cb0f8a44c4e76dcafccab241b64d12a6446827e5380cee",
    feature: "table style with custom and standard totals",
    upstreamAssertions: [
      "sc/qa/unit/subsequent_export_test6.cxx:testTableStyleDefaultExportXLSX",
    ],
    expectation: {
      tables: [{
        name: "Table2",
        sheet: "Sheet1",
        range: "A1:C10",
        showTotals: true,
        columns: [
          { name: "A" },
          {
            name: "B",
            totalFunction: "none",
            customFormula: "=COUNTIF(Table2[B],\">5\")",
          },
          { name: "C", totalFunction: "average" },
        ],
      }],
    },
    expectedFailingChecks: [],
  },
  {
    id: "libreoffice-drawing-hyperlink",
    source: "libreoffice",
    file: "hyperlink.xlsx",
    sha256: "8693ab165bdfa767f071596ff29368ccc4771c5f0c1ef1a1fe81aa4f9524e2d6",
    feature: "drawing hyperlink loss warning",
    upstreamAssertions: [
      "sc/qa/unit/subsequent_export_test3.cxx:testHyperlinkXLSX",
    ],
    expectation: {
      sourceWarningCodes: ["hyperlinks"],
    },
    expectedFailingChecks: [],
  },
  {
    id: "libreoffice-1904-date-system",
    source: "libreoffice",
    file: "tdf165180_date1904.xlsx",
    sha256: "23b1189f96c388559bc837b521902a465a5bec6a0b8833858c25f1e0c65f72b7",
    feature: "1904 workbook date system",
    upstreamAssertions: [
      "sc/qa/unit/data/xlsx/tdf165180_date1904.xlsx:xl/workbook.xml",
    ],
    expectation: {
      dateSystem: "1904",
      cells: [{
        sheet: "Sheet1",
        address: "A1",
        input: "60",
      }],
      cellNumberFormats: [{
        sheet: "Sheet1",
        address: "A1",
        numberFormat: "[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy",
      }],
    },
    expectedFailingChecks: [],
    expectedLibreOfficeFailingChecks: ["numberFormat:Sheet1!A1"],
  },
  {
    id: "apache-poi-widths-and-heights",
    source: "apache-poi",
    file: "WidthsAndHeights.xlsx",
    sha256: "72a84c23b2939f31fa6357867e6b34d3454efb84c830739c10797f767de1007e",
    feature: "Excel Online column widths, row heights, and hidden axes",
    upstreamAssertions: [
      "poi-ooxml/src/test/java/org/apache/poi/xssf/usermodel/TestXSSFSheet.java:testCustomWidthAndHeight",
      "docProps/app.xml:Microsoft Excel Online 16.0300",
    ],
    expectation: {
      cells: [
        {
          sheet: "Sheet1",
          address: "A1",
          input: "Column and Row with Custom Width/Height",
        },
        { sheet: "Sheet1", address: "B1", input: "Standard Width" },
        { sheet: "Sheet1", address: "A2", input: "Standard Height" },
      ],
      columnWidths: [
        { sheet: "Sheet1", index: 0, pixels: 145, tolerance: 0.5 },
        { sheet: "Sheet1", index: 2, pixels: 5, tolerance: 0.5 },
      ],
      rowHeights: [
        { sheet: "Sheet1", index: 0, pixels: 50, tolerance: 0.5 },
        { sheet: "Sheet1", index: 2, pixels: 1, tolerance: 0.5 },
      ],
      hiddenColumns: [{ sheet: "Sheet1", index: 2, hidden: true }],
      hiddenRows: [{ sheet: "Sheet1", index: 2, hidden: true }],
    },
    expectedFailingChecks: [],
    expectedLibreOfficeFailingChecks: ["columnWidth:Sheet1:2"],
  },
  {
    id: "apache-poi-conditional-formatting",
    source: "apache-poi",
    file: "WithConditionalFormatting.xlsx",
    sha256: "ead4aad13d2b975f795b50e7c8b7da443fb1525a8f9fa7347a5f09041a3ed426",
    feature: "Excel 2010 cell-value and formula conditional formats",
    upstreamAssertions: [
      "poi-ooxml/src/test/java/org/apache/poi/xssf/usermodel/TestXSSFConditionalFormatting.java:testRead",
      "poi/src/test/java/org/apache/poi/ss/usermodel/BaseTestConditionalFormatting.java:testRead",
      "docProps/app.xml:Microsoft Excel 14.0300",
    ],
    expectation: {
      sheetNames: ["CF", "Sheet2", "Sheet3"],
      cells: [
        { sheet: "CF", address: "A1", input: "2" },
        { sheet: "CF", address: "A8", input: "=SUM(A1:A7)" },
        { sheet: "CF", address: "B9", input: "A8 > 5" },
      ],
      conditionalFormats: [
        { sheet: "CF", type: "cellValue", range: "A1:A8", count: 2 },
        { sheet: "CF", type: "formula", range: "B9:B9", count: 1 },
        { sheet: "CF", type: "cellValue", range: "B1:B7", count: 2 },
      ],
      sourceWarningCodes: ["conditional-formats"],
    },
    expectedFailingChecks: [],
  },
  {
    id: "apache-poi-hidden-sheet",
    source: "apache-poi",
    file: "TwoSheetsOneHidden.xlsx",
    sha256: "3e9749837cac5a19a7628d7e60c1a1c6d0ff7657f27fa7904b217b96e0dc534f",
    feature: "Excel 2007 hidden worksheet state",
    upstreamAssertions: [
      "poi-ooxml/src/test/java/org/apache/poi/xssf/usermodel/TestSheetHiding.java",
      "poi/src/test/java/org/apache/poi/ss/usermodel/BaseTestSheetHiding.java:testHideUnHideFlags",
      "docProps/app.xml:Microsoft Excel 12.0000",
    ],
    expectation: {
      sheetNames: ["Sheet1", "Sheet2"],
      cells: [
        { sheet: "Sheet1", address: "A1", input: "Sheet1A1" },
        { sheet: "Sheet2", address: "A1", input: "Sheet2A1" },
      ],
      sheetVisibilities: [
        { sheet: "Sheet1", visibility: "hidden" },
        { sheet: "Sheet2", visibility: "visible" },
      ],
    },
    expectedFailingChecks: [],
  },
  {
    id: "apache-poi-various-data",
    source: "apache-poi",
    file: "WithVariousData.xlsx",
    sha256: "1440a832bb810c09687d3498b841782964b0b697e9242428fed1072ab22d078a",
    feature: "Excel 2007 values with hyperlinks and cell comments",
    upstreamAssertions: [
      "poi-ooxml/src/test/java/org/apache/poi/xssf/model/TestCommentsTable.java:existing",
      "docProps/app.xml:Microsoft Excel 12.0000",
    ],
    expectation: {
      sheetNames: ["Sheet1", "Sheet2", "Sheet3"],
      cells: [
        { sheet: "Sheet1", address: "A1", input: "A1" },
        { sheet: "Sheet1", address: "A2", input: "22.3" },
        { sheet: "Sheet1", address: "C4", input: "Link to http://poi.apache.org/" },
        { sheet: "Sheet1", address: "C5", input: "I have a comment" },
        { sheet: "Sheet1", address: "C7", input: "I have two comments" },
      ],
      sourceWarningCodes: ["notes"],
    },
    expectedFailingChecks: [],
  },
  {
    id: "google-sheets-class-data",
    source: "google-sheets",
    file: "class-data.xlsx",
    sha256: "ede9ebbb46694d94ca48c381ce2e102403c4a48587336c96b4f1f43fce3afa82",
    feature: "Google Sheets shared strings and tabular values",
    upstreamAssertions: [
      "Google Sheets API Python quickstart:SAMPLE_SPREADSHEET_ID and Class Data!A2:E",
      "Google Sheets document 1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgvE2upms",
    ],
    expectation: {
      sheetNames: ["Class Data"],
      cells: [
        { sheet: "Class Data", address: "A1", input: "Student Name" },
        { sheet: "Class Data", address: "F1", input: "Extracurricular Activity" },
        { sheet: "Class Data", address: "A2", input: "Alexandra" },
        { sheet: "Class Data", address: "C2", input: "4. Senior" },
        { sheet: "Class Data", address: "F2", input: "Drama Club" },
        { sheet: "Class Data", address: "A3", input: "Andrew" },
        { sheet: "Class Data", address: "E3", input: "Math" },
      ],
    },
    expectedFailingChecks: [],
  },
] as const;
