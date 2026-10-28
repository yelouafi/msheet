import {tokenizeXml} from "./spreadsheetml-xml";
import { colToLetter, labelToCoord } from "./spreadsheet-primitives";
import {
  type OoxmlRelationship,
  type XmlElementNode,
  type XmlStartElementToken,
  type XmlWriteAttribute,
} from "@msheet/ooxml";
import type {
  XlsxCoreHyperlinkRecord,
  XlsxCoreMergeRecord,
} from "./xlsx-core-records";
import {
  XlsxWorkbookFormatError,
  type XlsxCompatibilityWarningCode,
} from "./xlsx-workbook";

const SPREADSHEETML_NAMESPACE =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT_SPREADSHEETML_NAMESPACE =
  "http://purl.oclc.org/ooxml/spreadsheetml/main";
const DOCUMENT_RELATIONSHIPS_NAMESPACE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_DOCUMENT_RELATIONSHIPS_NAMESPACE =
  "http://purl.oclc.org/ooxml/officeDocument/relationships";
const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;
const MAX_HYPERLINKS = 65_530;

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
}

export interface SpreadsheetMlHyperlinkWarningSink {
  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void;
}

function invalidFile(message: string): never {
  throw new XlsxWorkbookFormatError("invalid-file", message);
}

function isSpreadsheetMlNamespace(namespaceUri: string | null): boolean {
  return namespaceUri === SPREADSHEETML_NAMESPACE
    || namespaceUri === STRICT_SPREADSHEETML_NAMESPACE;
}

function isDocumentRelationshipsNamespace(namespaceUri: string | null): boolean {
  return namespaceUri === DOCUMENT_RELATIONSHIPS_NAMESPACE
    || namespaceUri === STRICT_DOCUMENT_RELATIONSHIPS_NAMESPACE;
}

function isParent(frame: ElementFrame | undefined, localName: string): boolean {
  return frame?.localName === localName && isSpreadsheetMlNamespace(frame.namespaceUri);
}

function attribute(
  token: XmlStartElementToken,
  localName: string,
  namespace: string | null = null,
): string | undefined {
  return token.attributes.find((candidate) => (
    candidate.name.localName === localName
    && candidate.name.namespaceUri === namespace
  ))?.value;
}

function relationshipKind(type: string): string {
  return type.slice(type.lastIndexOf("/") + 1);
}

function parseRange(reference: string): XlsxCoreMergeRecord {
  const [startText, endText = startText, extra] = reference.split(":");
  if (
    extra !== undefined
    || !startText
    || !endText
    || !/^\$?[A-Z]{1,3}\$?[1-9]\d*$/i.test(startText)
    || !/^\$?[A-Z]{1,3}\$?[1-9]\d*$/i.test(endText)
  ) {
    return invalidFile(`A hyperlink range is invalid: ${JSON.stringify(reference)}.`);
  }
  const start = labelToCoord(startText.replace(/\$/g, ""));
  const end = labelToCoord(endText.replace(/\$/g, ""));
  if (
    !start
    || !end
    || end.row < start.row
    || end.col < start.col
    || end.row >= MAX_XLSX_ROWS
    || end.col >= MAX_XLSX_COLUMNS
  ) {
    return invalidFile(`A hyperlink range is invalid: ${JSON.stringify(reference)}.`);
  }
  return { start, end };
}

function rangesOverlap(left: XlsxCoreMergeRecord, right: XlsxCoreMergeRecord): boolean {
  return left.start.row <= right.end.row
    && left.end.row >= right.start.row
    && left.start.col <= right.end.col
    && left.end.col >= right.start.col;
}

export function parseSpreadsheetMlHyperlinks(
  bytes: Uint8Array,
  relationships: readonly OoxmlRelationship[],
  worksheetPartName: string,
  warnings: SpreadsheetMlHyperlinkWarningSink,
  sheetName: string,
): XlsxCoreHyperlinkRecord[] {
  const result: XlsxCoreHyperlinkRecord[] = [];
  const stack: ElementFrame[] = [];
  const usedRelationshipIds = new Set<string>();
  let rootSeen = false;
  let collectionSeen = false;
  let hyperlinkCount = 0;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "end-element") {
      stack.pop();
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "worksheet"
        || !isSpreadsheetMlNamespace(token.name.namespaceUri)
      ) {
        invalidFile("The worksheet part has an invalid root element.");
      }
      rootSeen = true;
    } else if (
      token.name.localName === "hyperlinks"
      && isSpreadsheetMlNamespace(token.name.namespaceUri)
      && isParent(parent, "worksheet")
    ) {
      if (collectionSeen) invalidFile("A worksheet contains duplicate hyperlinks collections.");
      collectionSeen = true;
    } else if (
      token.name.localName === "hyperlink"
      && isSpreadsheetMlNamespace(token.name.namespaceUri)
      && isParent(parent, "hyperlinks")
    ) {
      hyperlinkCount += 1;
      if (hyperlinkCount > MAX_HYPERLINKS) {
        throw new XlsxWorkbookFormatError(
          "file-too-large",
          "A worksheet contains too many hyperlinks.",
        );
      }
      const reference = attribute(token, "ref");
      if (!reference) invalidFile("A worksheet hyperlink is missing its cell reference.");
      const range = parseRange(reference);
      if (result.some((candidate) => rangesOverlap(candidate.range, range))) {
        invalidFile("A worksheet contains overlapping hyperlink ranges.");
      }
      const relationshipId = token.attributes.find((candidate) => (
        candidate.name.localName === "id"
        && isDocumentRelationshipsNamespace(candidate.name.namespaceUri)
      ))?.value;
      let externalTarget: string | undefined;
      let relationshipLocation: string | undefined;
      if (relationshipId) {
        const relationship = relationships.find((candidate) => candidate.id === relationshipId);
        if (!relationship || relationshipKind(relationship.type) !== "hyperlink") {
          invalidFile("A worksheet hyperlink has an invalid relationship id.");
        }
        usedRelationshipIds.add(relationshipId);
        if (relationship.targetMode === "external") {
          externalTarget = relationship.target;
        } else if (
          relationship.resolvedTarget?.partName === worksheetPartName
          && relationship.resolvedTarget.fragment
        ) {
          relationshipLocation = relationship.resolvedTarget.fragment;
        } else {
          warnings.add(
            "hyperlinks",
            "An internal hyperlink relationship targeting another package part was not imported.",
            sheetName,
          );
          continue;
        }
      }
      const location = attribute(token, "location") ?? relationshipLocation;
      if (!externalTarget && !location) {
        invalidFile("A worksheet hyperlink has neither an external target nor an internal location.");
      }
      result.push({
        range,
        ...(externalTarget ? { externalTarget } : {}),
        ...(location ? { location } : {}),
        ...(attribute(token, "tooltip") !== undefined
          ? { tooltip: attribute(token, "tooltip") }
          : {}),
        ...(attribute(token, "display") !== undefined
          ? { display: attribute(token, "display") }
          : {}),
      });
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (!rootSeen) invalidFile("The worksheet part is empty.");
  if (collectionSeen && hyperlinkCount === 0) {
    invalidFile("A worksheet hyperlinks collection must contain at least one hyperlink.");
  }
  if (relationships.some((relationship) => (
    relationshipKind(relationship.type) === "hyperlink"
    && !usedRelationshipIds.has(relationship.id)
  ))) {
    warnings.add(
      "hyperlinks",
      "An unreferenced worksheet hyperlink relationship was not imported.",
      sheetName,
    );
  }
  return result;
}

function element(
  localName: string,
  attributes: readonly XmlWriteAttribute[] = [],
  children: readonly XmlElementNode[] = [],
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
      localName,
      namespaceUri: DOCUMENT_RELATIONSHIPS_NAMESPACE,
      prefix: "r",
    },
    value,
  };
}

function cellReference(row: number, col: number): string {
  if (
    !Number.isInteger(row)
    || !Number.isInteger(col)
    || row < 0
    || col < 0
    || row >= MAX_XLSX_ROWS
    || col >= MAX_XLSX_COLUMNS
  ) {
    invalidFile("A hyperlink range contains an invalid coordinate.");
  }
  return `${colToLetter(col)}${row + 1}`;
}

function rangeReference(range: XlsxCoreMergeRecord): string {
  const start = cellReference(range.start.row, range.start.col);
  const end = cellReference(range.end.row, range.end.col);
  if (range.end.row < range.start.row || range.end.col < range.start.col) {
    invalidFile("A hyperlink range is reversed.");
  }
  return start === end ? start : `${start}:${end}`;
}

export function writeSpreadsheetMlHyperlinks(
  records: readonly XlsxCoreHyperlinkRecord[],
  externalRelationshipIds: ReadonlyMap<number, string>,
): XmlElementNode | undefined {
  if (records.length === 0) return undefined;
  if (records.length > MAX_HYPERLINKS) {
    invalidFile("A worksheet contains too many hyperlinks.");
  }
  for (let left = 0; left < records.length; left += 1) {
    const record = records[left]!;
    if (!record.externalTarget && !record.location) {
      invalidFile("A hyperlink has neither an external target nor an internal location.");
    }
    if (
      record.externalTarget
      && !externalRelationshipIds.get(left)
    ) {
      invalidFile("An external hyperlink is missing its relationship assignment.");
    }
    for (let right = 0; right < left; right += 1) {
      if (rangesOverlap(record.range, records[right]!.range)) {
        invalidFile("A worksheet contains overlapping hyperlink ranges.");
      }
    }
  }
  return element("hyperlinks", [], records.map((record, index) => element("hyperlink", [
    plainAttribute("ref", rangeReference(record.range)),
    ...(record.location ? [plainAttribute("location", record.location.replace(/^#/, ""))] : []),
    ...(record.tooltip !== undefined ? [plainAttribute("tooltip", record.tooltip)] : []),
    ...(record.display !== undefined ? [plainAttribute("display", record.display)] : []),
    ...(record.externalTarget
      ? [relationshipAttribute("id", externalRelationshipIds.get(index)!)]
      : []),
  ])));
}
