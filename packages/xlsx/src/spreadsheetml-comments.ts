import {writeXstringXml as writeXml} from "./spreadsheetml-xstring";
import {readXstringAttribute, readXstringText} from "./spreadsheetml-xstring";
import {tokenizeXml} from "./spreadsheetml-xml";
import { colToLetter, labelToCoord } from "./spreadsheet-primitives";
import {
  XML_NAMESPACE_URI,
  type XmlElementNode,
  type XmlStartElementToken,
  type XmlWriteAttribute,
  type XmlWriteNode,
} from "@msheet/ooxml";
import type { XlsxCoreNoteRecord } from "./xlsx-core-records";
import {
  XlsxWorkbookFormatError,
  type XlsxCompatibilityWarningCode,
} from "./xlsx-workbook";

const SPREADSHEETML_NAMESPACE =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT_SPREADSHEETML_NAMESPACE =
  "http://purl.oclc.org/ooxml/spreadsheetml/main";
const VML_NAMESPACE = "urn:schemas-microsoft-com:vml";
const OFFICE_NAMESPACE = "urn:schemas-microsoft-com:office:office";
const EXCEL_NAMESPACE = "urn:schemas-microsoft-com:office:excel";
const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;
const MAX_NOTES_PER_SHEET = 100_000;

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
}

interface MutableComment {
  row: number;
  col: number;
  authorId: number;
  text: string;
  richText: boolean;
  textSeen: boolean;
}

export interface SpreadsheetMlCommentWarningSink {
  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void;
}

function invalidFile(message: string): never {
  throw new XlsxWorkbookFormatError("invalid-file", message);
}

function isSpreadsheetMlNamespace(namespaceUri: string | null): boolean {
  return namespaceUri === SPREADSHEETML_NAMESPACE
    || namespaceUri === STRICT_SPREADSHEETML_NAMESPACE;
}

function isParent(frame: ElementFrame | undefined, localName: string): boolean {
  return frame?.localName === localName && isSpreadsheetMlNamespace(frame.namespaceUri);
}

function attribute(token: XmlStartElementToken, localName: string): string | undefined {
  return readXstringAttribute(token, localName);
}

function parseUnsignedInteger(value: string | undefined, label: string): number {
  if (!value || !/^[0-9]+$/.test(value)) invalidFile(`${label} must be an unsigned integer.`);
  const parsed = Number(value);
  if (!Number.isSafeInteger(parsed)) invalidFile(`${label} is outside the supported range.`);
  return parsed;
}

function parseCellReference(reference: string): { row: number; col: number } {
  if (!/^\$?[A-Z]{1,3}\$?[1-9]\d*$/i.test(reference)) {
    invalidFile(`A comment reference is invalid: ${JSON.stringify(reference)}.`);
  }
  const coord = labelToCoord(reference.replace(/\$/g, ""));
  if (
    !coord
    || coord.row < 0
    || coord.col < 0
    || coord.row >= MAX_XLSX_ROWS
    || coord.col >= MAX_XLSX_COLUMNS
  ) {
    invalidFile(`A comment reference is invalid: ${JSON.stringify(reference)}.`);
  }
  return coord;
}

export function parseSpreadsheetMlComments(
  bytes: Uint8Array,
  warnings: SpreadsheetMlCommentWarningSink,
  sheetName: string,
): XlsxCoreNoteRecord[] {
  const authors: string[] = [];
  const notes: XlsxCoreNoteRecord[] = [];
  const seenCells = new Set<string>();
  const stack: ElementFrame[] = [];
  let rootSeen = false;
  let authorsSeen = false;
  let commentListSeen = false;
  let currentAuthor: string | null = null;
  let currentComment: MutableComment | null = null;
  let captureCommentText = false;
  let commentElementText = "";

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (currentAuthor !== null) currentAuthor += token.value;
      if (captureCommentText && currentComment) commentElementText += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (isParent(ended, "t") && captureCommentText) {
        if (currentComment) currentComment.text += readXstringText(ended, commentElementText);
        commentElementText = "";
        captureCommentText = false;
      }
      if (isParent(ended, "author")) {
        if (currentAuthor === null || currentAuthor.trim().length === 0) {
          invalidFile("A SpreadsheetML comment author is empty.");
        }
        authors.push(readXstringText(ended, currentAuthor));
        currentAuthor = null;
      }
      if (isParent(ended, "comment")) {
        if (!currentComment) invalidFile("A SpreadsheetML comment is malformed.");
        const author = authors[currentComment.authorId];
        if (author === undefined) invalidFile("A SpreadsheetML comment references a missing author.");
        const key = `${currentComment.row},${currentComment.col}`;
        if (seenCells.has(key)) invalidFile("A worksheet contains duplicate comments for one cell.");
        seenCells.add(key);
        if (currentComment.richText) {
          warnings.add(
            "notes",
            "Richly formatted note text was imported as plain text.",
            sheetName,
          );
        }
        notes.push({
          row: currentComment.row,
          col: currentComment.col,
          author,
          text: currentComment.textSeen ? currentComment.text : "",
        });
        if (notes.length > MAX_NOTES_PER_SHEET) {
          throw new XlsxWorkbookFormatError(
            "file-too-large",
            "A worksheet contains too many cell notes.",
          );
        }
        currentComment = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;

    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "comments"
        || !isSpreadsheetMlNamespace(token.name.namespaceUri)
      ) {
        invalidFile("The SpreadsheetML comments part has an invalid root element.");
      }
      rootSeen = true;
    } else if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      if (token.name.localName === "authors" && isParent(parent, "comments")) {
        if (authorsSeen) invalidFile("A comments part contains duplicate author collections.");
        authorsSeen = true;
      } else if (token.name.localName === "author" && isParent(parent, "authors")) {
        if (currentAuthor !== null) invalidFile("A comment author cannot contain another author.");
        currentAuthor = "";
      } else if (token.name.localName === "commentList" && isParent(parent, "comments")) {
        if (commentListSeen) invalidFile("A comments part contains duplicate comment lists.");
        commentListSeen = true;
      } else if (token.name.localName === "comment" && isParent(parent, "commentList")) {
        if (currentComment) invalidFile("A SpreadsheetML comment cannot contain another comment.");
        const reference = attribute(token, "ref");
        if (!reference) invalidFile("A SpreadsheetML comment is missing its cell reference.");
        const coord = parseCellReference(reference);
        currentComment = {
          row: coord.row,
          col: coord.col,
          authorId: parseUnsignedInteger(attribute(token, "authorId"), "A comment author id"),
          text: "",
          richText: false,
          textSeen: false,
        };
      } else if (token.name.localName === "text" && isParent(parent, "comment")) {
        if (!currentComment || currentComment.textSeen) {
          invalidFile("A SpreadsheetML comment contains duplicate text elements.");
        }
        currentComment.textSeen = true;
      } else if (token.name.localName === "r" && currentComment) {
        currentComment.richText = true;
      } else if (token.name.localName === "t" && currentComment) {
        captureCommentText = true;
      } else if (token.name.localName === "commentPr" && currentComment) {
        warnings.add(
          "notes",
          "Legacy note presentation properties were not retained.",
          sheetName,
        );
      } else if (token.name.localName === "extLst" && isParent(parent, "comments")) {
        warnings.add(
          "notes",
          "Extended comment metadata was not retained.",
          sheetName,
        );
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (!rootSeen || !authorsSeen || !commentListSeen) {
    invalidFile("The SpreadsheetML comments part is incomplete.");
  }
  if (currentAuthor !== null || currentComment !== null) {
    invalidFile("The SpreadsheetML comments part ended unexpectedly.");
  }
  return notes;
}

function spreadsheetElement(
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

function cellReference(row: number, col: number): string {
  if (
    !Number.isInteger(row)
    || !Number.isInteger(col)
    || row < 0
    || col < 0
    || row >= MAX_XLSX_ROWS
    || col >= MAX_XLSX_COLUMNS
  ) invalidFile("A cell note has an invalid coordinate.");
  return `${colToLetter(col)}${row + 1}`;
}

function validateAndCollectAuthors(records: readonly XlsxCoreNoteRecord[]): Map<string, number> {
  if (records.length === 0) invalidFile("A comments part must contain at least one note.");
  if (records.length > MAX_NOTES_PER_SHEET) invalidFile("A worksheet contains too many cell notes.");
  const authors = new Map<string, number>();
  const seenCells = new Set<string>();
  for (const record of records) {
    cellReference(record.row, record.col);
    if (!record.author || record.author.trim().length === 0) {
      invalidFile("A cell note has an empty author.");
    }
    if (typeof record.text !== "string") invalidFile("A cell note has invalid text.");
    const key = `${record.row},${record.col}`;
    if (seenCells.has(key)) invalidFile("A worksheet contains duplicate notes for one cell.");
    seenCells.add(key);
    if (!authors.has(record.author)) authors.set(record.author, authors.size);
  }
  return authors;
}

export function writeSpreadsheetMlComments(
  records: readonly XlsxCoreNoteRecord[],
): Uint8Array {
  const authors = validateAndCollectAuthors(records);
  return writeXml(spreadsheetElement("comments", [], [
    spreadsheetElement("authors", [], [...authors.keys()].map((author) => (
      spreadsheetElement("author", [], [{ type: "text", value: author }])
    ))),
    spreadsheetElement("commentList", [], records.map((record) => (
      spreadsheetElement("comment", [
        plainAttribute("ref", cellReference(record.row, record.col)),
        plainAttribute("authorId", String(authors.get(record.author))),
      ], [
        spreadsheetElement("text", [], [
          spreadsheetElement("t", [{
            name: {
              prefix: "xml",
              localName: "space",
              namespaceUri: XML_NAMESPACE_URI,
            },
            value: "preserve",
          }], [{ type: "text", value: record.text }]),
        ]),
      ])
    ))),
  ]));
}

function namespacedElement(
  prefix: string,
  namespaceUri: string,
  localName: string,
  attributes: readonly XmlWriteAttribute[] = [],
  children: readonly XmlWriteNode[] = [],
): XmlElementNode {
  return {
    type: "element",
    name: { prefix, localName, namespaceUri },
    ...(attributes.length > 0 ? { attributes } : {}),
    ...(children.length > 0 ? { children } : {}),
  };
}

function namespacedAttribute(
  prefix: string,
  namespaceUri: string,
  localName: string,
  value: string,
): XmlWriteAttribute {
  return { name: { prefix, localName, namespaceUri }, value };
}

function vmlAnchor(record: XlsxCoreNoteRecord): string {
  let left = record.col;
  let right = left + 2;
  if (right >= MAX_XLSX_COLUMNS) {
    right = MAX_XLSX_COLUMNS - 1;
    left = Math.max(0, right - 2);
  }
  let top = Math.max(record.row - 2, 0);
  let bottom = top + 4;
  if (bottom >= MAX_XLSX_ROWS) {
    bottom = MAX_XLSX_ROWS - 1;
    top = Math.max(0, bottom - 4);
  }
  return `${left}, 6, ${top}, 14, ${right}, 2, ${bottom}, 16`;
}

export function writeLegacyNoteVml(records: readonly XlsxCoreNoteRecord[]): Uint8Array {
  validateAndCollectAuthors(records);
  const root: XmlElementNode = {
    type: "element",
    name: { localName: "xml" },
    namespaces: [
      { prefix: "v", namespaceUri: VML_NAMESPACE },
      { prefix: "o", namespaceUri: OFFICE_NAMESPACE },
      { prefix: "x", namespaceUri: EXCEL_NAMESPACE },
    ],
    children: [
      namespacedElement("o", OFFICE_NAMESPACE, "shapelayout", [
        namespacedAttribute("v", VML_NAMESPACE, "ext", "edit"),
      ], [
        namespacedElement("o", OFFICE_NAMESPACE, "idmap", [
          namespacedAttribute("v", VML_NAMESPACE, "ext", "edit"),
          plainAttribute("data", "1"),
        ]),
      ]),
      namespacedElement("v", VML_NAMESPACE, "shapetype", [
        plainAttribute("id", "_x0000_t202"),
        plainAttribute("coordsize", "21600,21600"),
        namespacedAttribute("o", OFFICE_NAMESPACE, "spt", "202"),
        plainAttribute("path", "m,l,21600r21600,l21600,xe"),
      ], [
        namespacedElement("v", VML_NAMESPACE, "stroke", [plainAttribute("joinstyle", "miter")]),
        namespacedElement("v", VML_NAMESPACE, "path", [
          plainAttribute("gradientshapeok", "t"),
          namespacedAttribute("o", OFFICE_NAMESPACE, "connecttype", "rect"),
        ]),
      ]),
      ...records.map((record, index) => namespacedElement("v", VML_NAMESPACE, "shape", [
        plainAttribute("id", `_x0000_s${1025 + index}`),
        plainAttribute("type", "#_x0000_t202"),
        plainAttribute(
          "style",
          "position:absolute;margin-left:105.3pt;margin-top:10.5pt;width:97.8pt;height:59.1pt;z-index:1;visibility:hidden",
        ),
        plainAttribute("fillcolor", "#ffffe1"),
        namespacedAttribute("o", OFFICE_NAMESPACE, "insetmode", "auto"),
      ], [
        namespacedElement("v", VML_NAMESPACE, "fill", [plainAttribute("color2", "#ffffe1")]),
        namespacedElement("v", VML_NAMESPACE, "shadow", [
          plainAttribute("on", "t"),
          plainAttribute("color", "black"),
          plainAttribute("obscured", "t"),
        ]),
        namespacedElement("v", VML_NAMESPACE, "path", [
          namespacedAttribute("o", OFFICE_NAMESPACE, "connecttype", "none"),
        ]),
        namespacedElement("v", VML_NAMESPACE, "textbox", [
          plainAttribute("style", "mso-direction-alt:auto"),
        ], [{
          type: "element",
          name: { localName: "div" },
          attributes: [plainAttribute("style", "text-align:left")],
        }]),
        namespacedElement("x", EXCEL_NAMESPACE, "ClientData", [
          plainAttribute("ObjectType", "Note"),
        ], [
          namespacedElement("x", EXCEL_NAMESPACE, "MoveWithCells"),
          namespacedElement("x", EXCEL_NAMESPACE, "SizeWithCells"),
          namespacedElement("x", EXCEL_NAMESPACE, "Anchor", [], [
            { type: "text", value: vmlAnchor(record) },
          ]),
          namespacedElement("x", EXCEL_NAMESPACE, "AutoFill", [], [
            { type: "text", value: "False" },
          ]),
          namespacedElement("x", EXCEL_NAMESPACE, "Row", [], [
            { type: "text", value: String(record.row) },
          ]),
          namespacedElement("x", EXCEL_NAMESPACE, "Column", [], [
            { type: "text", value: String(record.col) },
          ]),
        ]),
      ])),
    ],
  };
  return writeXml(root);
}

export function inspectLegacyNoteVml(
  bytes: Uint8Array,
  records: readonly XlsxCoreNoteRecord[],
  warnings: SpreadsheetMlCommentWarningSink,
  sheetName: string,
): void {
  const expected = new Set(records.map((record) => `${record.row},${record.col}`));
  const observed = new Set<string>();
  const stack: ElementFrame[] = [];
  let rootSeen = false;
  let isNote = false;
  let rowText = "";
  let colText = "";
  let capture: "row" | "col" | null = null;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (capture === "row") rowText += token.value;
      if (capture === "col") colText += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (ended?.namespaceUri === EXCEL_NAMESPACE && ended.localName === "Row") capture = null;
      if (ended?.namespaceUri === EXCEL_NAMESPACE && ended.localName === "Column") capture = null;
      if (ended?.namespaceUri === EXCEL_NAMESPACE && ended.localName === "ClientData") {
        if (isNote) {
          const row = Number(rowText.trim());
          const col = Number(colText.trim());
          if (Number.isInteger(row) && Number.isInteger(col) && row >= 0 && col >= 0) {
            observed.add(`${row},${col}`);
          } else {
            warnings.add("notes", "A legacy note shape has invalid cell placement.", sheetName);
          }
        }
        isNote = false;
        rowText = "";
        colText = "";
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    if (stack.length === 0) {
      if (rootSeen || token.name.localName !== "xml") {
        invalidFile("A legacy note VML part has an invalid root element.");
      }
      rootSeen = true;
    }
    if (token.name.namespaceUri === EXCEL_NAMESPACE && token.name.localName === "ClientData") {
      const objectType = attribute(token, "ObjectType");
      isNote = objectType === "Note";
      if (objectType && !isNote) {
        warnings.add(
          "sheet-objects",
          "A legacy VML worksheet object other than a note was not imported.",
          sheetName,
        );
      }
    } else if (isNote && token.name.namespaceUri === EXCEL_NAMESPACE) {
      if (token.name.localName === "Row") capture = "row";
      if (token.name.localName === "Column") capture = "col";
      if (token.name.localName === "Visible") {
        warnings.add(
          "notes",
          "A note's always-visible presentation was normalized to hidden-until-opened.",
          sheetName,
        );
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (!rootSeen) invalidFile("A legacy note VML part is empty.");
  if ([...expected].some((key) => !observed.has(key)) || [...observed].some((key) => !expected.has(key))) {
    warnings.add(
      "notes",
      "Legacy note shape placement did not exactly match the comment records.",
      sheetName,
    );
  }
}
