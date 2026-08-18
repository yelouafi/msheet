import { colToLetter } from "@msheet/core/cell-address";
import {
  CONTENT_TYPES_PART_NAME,
  RELATIONSHIPS_CONTENT_TYPE,
  createContentTypeRegistry,
  createOoxmlPackage,
  createRelationshipSet,
  readOoxmlPackageGraph,
  writeContentTypes,
  writeRelationships,
  writeXml,
  type OoxmlPackage,
  type XmlElementNode,
  type XmlWriteAttribute,
  type XmlWriteNode,
} from "@msheet/ooxml";
import type {
  XlsxCoreCellRecord,
  XlsxCoreCellValue,
  XlsxCoreMergeRecord,
  XlsxCoreWorkbookRecord,
  XlsxCoreWorksheetRecord,
} from "./xlsx-core-records";
import { XlsxWorkbookFormatError } from "./xlsx-workbook";

const SPREADSHEETML_NAMESPACE =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const DOCUMENT_RELATIONSHIPS_NAMESPACE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const OFFICE_DOCUMENT_RELATIONSHIP =
  `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/officeDocument`;
const WORKSHEET_RELATIONSHIP = `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/worksheet`;
const SHARED_STRINGS_RELATIONSHIP = `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/sharedStrings`;
const WORKBOOK_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const WORKSHEET_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const SHARED_STRINGS_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";
const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;
const MAX_XLSX_CELL_TEXT_LENGTH = 32_767;
const MAX_XLSX_FORMULA_LENGTH = 8_192;

interface SharedStringTable {
  count: number;
  entries: string[];
  indexByValue: ReadonlyMap<string, number>;
}

function invalidFile(message: string): never {
  throw new XlsxWorkbookFormatError("invalid-file", message);
}

function element(
  localName: string,
  attributes: readonly XmlWriteAttribute[] = [],
  children: readonly XmlWriteNode[] = [],
): XmlElementNode {
  return {
    type: "element",
    name: { localName, namespaceUri: SPREADSHEETML_NAMESPACE },
    ...(attributes.length > 0 ? { attributes } : {}),
    ...(children.length > 0 ? { children } : {}),
  };
}

function plainAttribute(localName: string, value: string): XmlWriteAttribute {
  return { name: { localName }, value };
}

function relationshipAttribute(localName: string, value: string): XmlWriteAttribute {
  return {
    name: {
      prefix: "r",
      localName,
      namespaceUri: DOCUMENT_RELATIONSHIPS_NAMESPACE,
    },
    value,
  };
}

function textElement(localName: string, value: string): XmlElementNode {
  return element(localName, [], [{ type: "text", value }]);
}

function cellReference(row: number, col: number): string {
  if (
    !Number.isInteger(row)
    || !Number.isInteger(col)
    || row < 0
    || row >= MAX_XLSX_ROWS
    || col < 0
    || col >= MAX_XLSX_COLUMNS
  ) {
    return invalidFile("A cell coordinate is outside the XLSX grid.");
  }
  return `${colToLetter(col)}${row + 1}`;
}

function mergeReference(merge: XlsxCoreMergeRecord): string {
  if (merge.start.row > merge.end.row || merge.start.col > merge.end.col) {
    return invalidFile("A merged-cell range is reversed.");
  }
  return `${cellReference(merge.start.row, merge.start.col)}:${cellReference(merge.end.row, merge.end.col)}`;
}

function assertSheetName(name: string, seenNames: Set<string>): void {
  if (
    name.length === 0
    || name.length > 31
    || /[\\/*?:\[\]]/.test(name)
    || name.startsWith("'")
    || name.endsWith("'")
  ) {
    invalidFile(`The worksheet name is invalid: ${JSON.stringify(name)}.`);
  }
  const folded = name.normalize("NFC").toLowerCase();
  if (seenNames.has(folded)) invalidFile("Worksheet names must be unique ignoring case.");
  seenNames.add(folded);
}

function assertText(value: string): void {
  if ([...value].length > MAX_XLSX_CELL_TEXT_LENGTH) {
    invalidFile("A cell string exceeds Excel's supported length.");
  }
}

function collectSharedStrings(workbook: XlsxCoreWorkbookRecord): SharedStringTable {
  const entries: string[] = [];
  const indexByValue = new Map<string, number>();
  let count = 0;
  for (const sheet of workbook.sheets) {
    for (const cell of sheet.cells) {
      if (cell.formula || cell.value?.kind !== "string") continue;
      assertText(cell.value.value);
      count += 1;
      if (!indexByValue.has(cell.value.value)) {
        indexByValue.set(cell.value.value, entries.length);
        entries.push(cell.value.value);
      }
    }
  }
  return { count, entries, indexByValue };
}

function formulaAttributes(cell: XlsxCoreCellRecord): XmlWriteAttribute[] {
  const formula = cell.formula;
  if (!formula || formula.kind === "ordinary") return [];
  const type = formula.kind === "data-table" ? "dataTable" : formula.kind;
  return [
    plainAttribute("t", type),
    ...(formula.reference ? [plainAttribute("ref", formula.reference)] : []),
    ...(formula.sharedIndex !== undefined
      ? [plainAttribute("si", String(formula.sharedIndex))]
      : []),
  ];
}

function serializedCellValue(
  value: XlsxCoreCellValue,
  formula: boolean,
  sharedStrings: SharedStringTable,
): { type?: string; text: string } {
  switch (value.kind) {
    case "string": {
      assertText(value.value);
      if (formula) return { type: "str", text: value.value };
      const index = sharedStrings.indexByValue.get(value.value);
      if (index === undefined) return invalidFile("A shared string was not registered.");
      return { type: "s", text: String(index) };
    }
    case "number":
      if (!Number.isFinite(value.value)) invalidFile("A numeric cell is not finite.");
      return { text: String(value.value) };
    case "boolean":
      return { type: "b", text: value.value ? "1" : "0" };
    case "date":
      if (!Number.isFinite(Date.parse(value.value))) invalidFile("A date cell is invalid.");
      return { type: "d", text: value.value };
    case "error":
      if (!/^#[A-Z0-9/?!]+$/.test(value.value)) invalidFile("A cell error value is invalid.");
      return { type: "e", text: value.value };
  }
}

function writeCell(cell: XlsxCoreCellRecord, sharedStrings: SharedStringTable): XmlElementNode {
  const reference = cellReference(cell.row, cell.col);
  if ((cell.styleIndex ?? 0) !== 0) {
    invalidFile("The first-party core writer cannot emit non-default cell styles yet.");
  }
  if (cell.formula?.expression && [...cell.formula.expression].length > MAX_XLSX_FORMULA_LENGTH) {
    invalidFile("A cell formula exceeds Excel's supported length.");
  }
  const serializedValue = cell.value
    ? serializedCellValue(cell.value, cell.formula !== undefined, sharedStrings)
    : undefined;
  const attributes = [
    plainAttribute("r", reference),
    ...(serializedValue?.type ? [plainAttribute("t", serializedValue.type)] : []),
  ];
  const children: XmlWriteNode[] = [];
  if (cell.formula) {
    children.push(element(
      "f",
      formulaAttributes(cell),
      cell.formula.expression === null
        ? []
        : [{ type: "text", value: cell.formula.expression }],
    ));
  }
  if (serializedValue) children.push(textElement("v", serializedValue.text));
  return element("c", attributes, children);
}

function worksheetDimension(sheet: XlsxCoreWorksheetRecord): string {
  let maxRow = 0;
  let maxCol = 0;
  for (const cell of sheet.cells) {
    maxRow = Math.max(maxRow, cell.row);
    maxCol = Math.max(maxCol, cell.col);
  }
  for (const merge of sheet.merges) {
    maxRow = Math.max(maxRow, merge.end.row);
    maxCol = Math.max(maxCol, merge.end.col);
  }
  const end = cellReference(maxRow, maxCol);
  return end === "A1" ? "A1" : `A1:${end}`;
}

function writeSheetViews(sheet: XlsxCoreWorksheetRecord): XmlElementNode {
  const frozen = sheet.frozenRows > 0 || sheet.frozenColumns > 0;
  const pane = frozen
    ? element("pane", [
        ...(sheet.frozenColumns > 0
          ? [plainAttribute("xSplit", String(sheet.frozenColumns))]
          : []),
        ...(sheet.frozenRows > 0
          ? [plainAttribute("ySplit", String(sheet.frozenRows))]
          : []),
        plainAttribute(
          "topLeftCell",
          cellReference(sheet.frozenRows, sheet.frozenColumns),
        ),
        plainAttribute(
          "activePane",
          sheet.frozenRows > 0 && sheet.frozenColumns > 0
            ? "bottomRight"
            : sheet.frozenRows > 0 ? "bottomLeft" : "topRight",
        ),
        plainAttribute("state", "frozen"),
      ])
    : null;
  return element("sheetViews", [], [
    element("sheetView", [
      plainAttribute("workbookViewId", "0"),
      plainAttribute("showGridLines", sheet.showGridlines ? "1" : "0"),
    ], pane ? [pane] : []),
  ]);
}

function writeWorksheet(sheet: XlsxCoreWorksheetRecord, sharedStrings: SharedStringTable): Uint8Array {
  const seenCells = new Set<string>();
  const rows = new Map<number, XlsxCoreCellRecord[]>();
  for (const cell of sheet.cells) {
    cellReference(cell.row, cell.col);
    const key = `${cell.row},${cell.col}`;
    if (seenCells.has(key)) invalidFile(`Worksheet ${JSON.stringify(sheet.name)} contains a duplicate cell.`);
    seenCells.add(key);
    const row = rows.get(cell.row) ?? [];
    row.push(cell);
    rows.set(cell.row, row);
  }
  const rowNodes = [...rows]
    .sort(([left], [right]) => left - right)
    .map(([row, cells]) => element(
      "row",
      [plainAttribute("r", String(row + 1))],
      cells
        .sort((left, right) => left.col - right.col)
        .map((cell) => writeCell(cell, sharedStrings)),
    ));
  const mergeNodes = sheet.merges.map((merge) => (
    element("mergeCell", [plainAttribute("ref", mergeReference(merge))])
  ));
  return writeXml(element("worksheet", [], [
    element("dimension", [plainAttribute("ref", worksheetDimension(sheet))]),
    writeSheetViews(sheet),
    element("sheetData", [], rowNodes),
    ...(mergeNodes.length > 0
      ? [element("mergeCells", [plainAttribute("count", String(mergeNodes.length))], mergeNodes)]
      : []),
  ]));
}

function writeWorkbook(workbook: XlsxCoreWorkbookRecord): Uint8Array {
  const calculationMode = workbook.calculationMode === "automatic"
    ? "auto"
    : workbook.calculationMode === "automatic-except-tables" ? "autoNoTable" : "manual";
  const sheetNodes = workbook.sheets.map((sheet, index) => element("sheet", [
    plainAttribute("name", sheet.name),
    plainAttribute("sheetId", String(index + 1)),
    relationshipAttribute("id", `rId${index + 1}`),
    ...(sheet.visibility === "visible"
      ? []
      : [plainAttribute("state", sheet.visibility === "very-hidden" ? "veryHidden" : "hidden")]),
  ]));
  return writeXml(element("workbook", [], [
    element("workbookPr", [
      plainAttribute("date1904", workbook.dateSystem === "1904" ? "1" : "0"),
    ]),
    element("sheets", [], sheetNodes),
    element("calcPr", [
      plainAttribute("calcMode", calculationMode),
      plainAttribute("fullCalcOnLoad", workbook.fullCalculationOnLoad ? "1" : "0"),
    ]),
  ]));
}

function writeSharedStrings(table: SharedStringTable): Uint8Array {
  return writeXml(element("sst", [
    plainAttribute("count", String(table.count)),
    plainAttribute("uniqueCount", String(table.entries.length)),
  ], table.entries.map((value) => element("si", [], [
    {
      ...textElement("t", value),
      attributes: [{
        name: {
          prefix: "xml",
          localName: "space",
          namespaceUri: "http://www.w3.org/XML/1998/namespace",
        },
        value: "preserve",
      }],
    },
  ]))));
}

export function encodeXlsxCoreWorkbook(workbook: XlsxCoreWorkbookRecord): OoxmlPackage {
  if (workbook.sheets.length === 0) {
    throw new XlsxWorkbookFormatError(
      "empty-workbook",
      "A workbook must contain at least one worksheet before XLSX export.",
    );
  }
  const seenNames = new Set<string>();
  for (const sheet of workbook.sheets) assertSheetName(sheet.name, seenNames);
  if (!workbook.sheets.some((sheet) => sheet.visibility === "visible")) {
    invalidFile("At least one worksheet must be visible.");
  }

  const sharedStrings = collectSharedStrings(workbook);
  const hasSharedStrings = sharedStrings.entries.length > 0;
  const contentTypes = createContentTypeRegistry({
    defaults: [
      ["rels", RELATIONSHIPS_CONTENT_TYPE],
      ["xml", "application/xml"],
    ],
    overrides: [
      ["xl/workbook.xml", WORKBOOK_CONTENT_TYPE],
      ...workbook.sheets.map((_, index) => (
        [`xl/worksheets/sheet${index + 1}.xml`, WORKSHEET_CONTENT_TYPE] as const
      )),
      ...(hasSharedStrings
        ? [["xl/sharedStrings.xml", SHARED_STRINGS_CONTENT_TYPE] as const]
        : []),
    ],
  });
  const rootRelationships = createRelationshipSet(null, [{
    id: "rId1",
    type: OFFICE_DOCUMENT_RELATIONSHIP,
    target: "xl/workbook.xml",
  }]);
  const workbookRelationships = createRelationshipSet("xl/workbook.xml", [
    ...workbook.sheets.map((_, index) => ({
      id: `rId${index + 1}`,
      type: WORKSHEET_RELATIONSHIP,
      target: `worksheets/sheet${index + 1}.xml`,
    })),
    ...(hasSharedStrings
      ? [{
          id: `rId${workbook.sheets.length + 1}`,
          type: SHARED_STRINGS_RELATIONSHIP,
          target: "sharedStrings.xml",
        }]
      : []),
  ]);
  const parts: Array<readonly [string, Uint8Array]> = [
    [CONTENT_TYPES_PART_NAME, writeContentTypes(contentTypes)],
    ["_rels/.rels", writeRelationships(rootRelationships)],
    ["xl/workbook.xml", writeWorkbook(workbook)],
    ["xl/_rels/workbook.xml.rels", writeRelationships(workbookRelationships)],
    ...workbook.sheets.map((sheet, index) => (
      [`xl/worksheets/sheet${index + 1}.xml`, writeWorksheet(sheet, sharedStrings)] as const
    )),
    ...(hasSharedStrings
      ? [["xl/sharedStrings.xml", writeSharedStrings(sharedStrings)] as const]
      : []),
  ];
  const pkg = createOoxmlPackage(parts);
  readOoxmlPackageGraph(pkg);
  return pkg;
}
