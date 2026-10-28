import {writeXstringXml as writeXml} from "./spreadsheetml-xstring";
import {tokenizeXml} from "./spreadsheetml-xml";
import {
  type XmlElementNode,
  type XmlStartElementToken,
  type XmlWriteAttribute,
  type XmlWriteNode,
} from "@msheet/ooxml";
import type {
  XlsxCoreChartRecord,
  XlsxCoreImageRecord,
  XlsxCoreWorksheetRecord,
} from "./xlsx-core-records";
import {
  XlsxWorkbookFormatError,
  type XlsxCompatibilityWarningCode,
} from "./xlsx-workbook";

export const SPREADSHEET_DRAWING_NAMESPACE =
  "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
export const DRAWING_NAMESPACE =
  "http://schemas.openxmlformats.org/drawingml/2006/main";
export const CHART_NAMESPACE =
  "http://schemas.openxmlformats.org/drawingml/2006/chart";
const DOCUMENT_RELATIONSHIPS_NAMESPACE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CHART_GRAPHIC_DATA_URI =
  "http://schemas.openxmlformats.org/drawingml/2006/chart";
const EMUS_PER_PIXEL = 9_525;
const MAX_DRAWING_OBJECTS_PER_SHEET = 1_000;
const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
}

interface DrawingMarker {
  row?: number;
  col?: number;
  rowOffsetEmu?: number;
  colOffsetEmu?: number;
}

interface MutableDrawingAnchor {
  kind: "oneCellAnchor" | "twoCellAnchor" | "absoluteAnchor";
  from: DrawingMarker;
  to: DrawingMarker;
  absoluteXEmu?: number;
  absoluteYEmu?: number;
  widthEmu?: number;
  heightEmu?: number;
  frameName?: string;
  frameId?: number;
  frameDescription?: string;
  frameTitle?: string;
  chartRelationshipId?: string;
  chartGraphicData: boolean;
  imageRelationshipId?: string;
  imageAppearanceNormalized: boolean;
  linkedImage: boolean;
  hasHyperlink: boolean;
  objectKind?: "chart" | "image" | "unsupported";
}

interface TextCapture {
  field: "row" | "col" | "rowOffsetEmu" | "colOffsetEmu";
  marker: DrawingMarker;
  text: string;
}

export interface SpreadsheetMlDrawingWarningSink {
  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void;
}

export interface ParsedSpreadsheetMlChartFrame {
  kind: "chart";
  relationshipId: string;
  name: string;
  zIndex: number;
  anchor: XlsxCoreChartRecord["anchor"];
}

export interface ParsedSpreadsheetMlImageFrame {
  kind: "image";
  relationshipId: string;
  name: string;
  zIndex: number;
  anchor: XlsxCoreImageRecord["anchor"];
  description?: string;
  title?: string;
}

export type ParsedSpreadsheetMlDrawingFrame =
  | ParsedSpreadsheetMlChartFrame
  | ParsedSpreadsheetMlImageFrame;

function invalidFile(message: string): never {
  throw new XlsxWorkbookFormatError("invalid-file", message);
}

function plainAttribute(token: XmlStartElementToken, localName: string): string | undefined {
  return token.attributes.find((candidate) => (
    candidate.name.localName === localName && candidate.name.namespaceUri === null
  ))?.value;
}

function relationshipAttribute(token: XmlStartElementToken, localName: string): string | undefined {
  return token.attributes.find((candidate) => (
    candidate.name.localName === localName
    && candidate.name.namespaceUri === DOCUMENT_RELATIONSHIPS_NAMESPACE
  ))?.value;
}

function parseNonNegativeInteger(value: string | undefined, label: string): number {
  if (value === undefined || !/^[0-9]+$/.test(value)) invalidFile(`${label} is invalid.`);
  const parsed = Number(value);
  if (!Number.isSafeInteger(parsed)) invalidFile(`${label} is outside the supported range.`);
  return parsed;
}

function parseSignedInteger(value: string | undefined, label: string): number {
  if (value === undefined || !/^-?[0-9]+$/.test(value)) invalidFile(`${label} is invalid.`);
  const parsed = Number(value);
  if (!Number.isSafeInteger(parsed)) invalidFile(`${label} is outside the supported range.`);
  return parsed;
}

function isFrame(frame: ElementFrame | undefined, localName: string, namespaceUri: string): boolean {
  return frame?.localName === localName && frame.namespaceUri === namespaceUri;
}

function columnWidthPixels(sheet: XlsxCoreWorksheetRecord, col: number): number {
  const dimension = sheet.columns.find((candidate) => col >= candidate.min && col <= candidate.max);
  if (dimension?.hidden) return 0;
  return dimension?.width === undefined ? 64 : Math.max(0, dimension.width * 7 + 5);
}

function rowHeightPixels(sheet: XlsxCoreWorksheetRecord, row: number): number {
  const dimension = sheet.rows.find((candidate) => candidate.index === row);
  if (dimension?.hidden) return 0;
  return dimension?.height === undefined ? 20 : Math.max(0, dimension.height * (96 / 72));
}

function markerAbsolutePixels(
  marker: DrawingMarker,
  sheet: XlsxCoreWorksheetRecord,
): { x: number; y: number } {
  const row = marker.row;
  const col = marker.col;
  if (
    row === undefined
    || col === undefined
    || row < 0
    || col < 0
    || row >= MAX_XLSX_ROWS
    || col >= MAX_XLSX_COLUMNS
  ) invalidFile("A spreadsheet drawing marker is outside the worksheet grid.");
  let x = (marker.colOffsetEmu ?? 0) / EMUS_PER_PIXEL;
  let y = (marker.rowOffsetEmu ?? 0) / EMUS_PER_PIXEL;
  for (let index = 0; index < col; index += 1) x += columnWidthPixels(sheet, index);
  for (let index = 0; index < row; index += 1) y += rowHeightPixels(sheet, index);
  return { x, y };
}

function locateAbsoluteAnchor(
  x: number,
  y: number,
  sheet: XlsxCoreWorksheetRecord,
): { row: number; col: number; offsetX: number; offsetY: number } {
  if (!Number.isFinite(x) || !Number.isFinite(y) || x < 0 || y < 0) {
    invalidFile("A spreadsheet drawing has an invalid absolute position.");
  }
  let col = 0;
  let remainingX = x;
  while (col < MAX_XLSX_COLUMNS - 1) {
    const width = columnWidthPixels(sheet, col);
    if (width > 0 && remainingX < width) break;
    if (width > 0) remainingX -= width;
    col += 1;
  }
  let row = 0;
  let remainingY = y;
  while (row < MAX_XLSX_ROWS - 1) {
    const height = rowHeightPixels(sheet, row);
    if (height > 0 && remainingY < height) break;
    if (height > 0) remainingY -= height;
    row += 1;
  }
  return {
    row,
    col,
    offsetX: Math.round(remainingX),
    offsetY: Math.round(remainingY),
  };
}

function finalizeAnchor(
  anchor: MutableDrawingAnchor,
  sheet: XlsxCoreWorksheetRecord,
): XlsxCoreChartRecord["anchor"] {
  if (anchor.kind === "absoluteAnchor") {
    const x = (anchor.absoluteXEmu ?? -1) / EMUS_PER_PIXEL;
    const y = (anchor.absoluteYEmu ?? -1) / EMUS_PER_PIXEL;
    const located = locateAbsoluteAnchor(x, y, sheet);
    const width = Math.round((anchor.widthEmu ?? -1) / EMUS_PER_PIXEL);
    const height = Math.round((anchor.heightEmu ?? -1) / EMUS_PER_PIXEL);
    if (width < 1 || height < 1) invalidFile("A spreadsheet drawing has an invalid extent.");
    return { ...located, width, height };
  }

  const from = markerAbsolutePixels(anchor.from, sheet);
  const row = anchor.from.row!;
  const col = anchor.from.col!;
  const offsetX = Math.round((anchor.from.colOffsetEmu ?? 0) / EMUS_PER_PIXEL);
  const offsetY = Math.round((anchor.from.rowOffsetEmu ?? 0) / EMUS_PER_PIXEL);
  let width: number;
  let height: number;
  if (anchor.kind === "oneCellAnchor") {
    width = Math.round((anchor.widthEmu ?? -1) / EMUS_PER_PIXEL);
    height = Math.round((anchor.heightEmu ?? -1) / EMUS_PER_PIXEL);
  } else {
    const to = markerAbsolutePixels(anchor.to, sheet);
    width = Math.round(to.x - from.x);
    height = Math.round(to.y - from.y);
  }
  if (width < 1 || height < 1) invalidFile("A spreadsheet drawing has an invalid extent.");
  return { row, col, offsetX, offsetY, width, height };
}

export function parseSpreadsheetMlDrawing(
  bytes: Uint8Array,
  sheet: XlsxCoreWorksheetRecord,
  warnings: SpreadsheetMlDrawingWarningSink,
  sheetName: string,
): ParsedSpreadsheetMlDrawingFrame[] {
  const frames: ParsedSpreadsheetMlDrawingFrame[] = [];
  const stack: ElementFrame[] = [];
  let rootSeen = false;
  let current: MutableDrawingAnchor | null = null;
  let capture: TextCapture | null = null;
  let nextZIndex = 1;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (capture) capture.text += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (capture && ended?.localName === (
        capture.field === "rowOffsetEmu" ? "rowOff"
          : capture.field === "colOffsetEmu" ? "colOff"
            : capture.field
      )) {
        capture.marker[capture.field] = parseNonNegativeInteger(
          capture.text.trim(),
          "A spreadsheet drawing marker value",
        );
        capture = null;
      }
      if (
        current
        && ended?.namespaceUri === SPREADSHEET_DRAWING_NAMESPACE
        && ended.localName === current.kind
      ) {
        const zIndex = nextZIndex++;
        if (current.hasHyperlink) {
          warnings.add(
            "hyperlinks",
            "A worksheet drawing hyperlink was not imported.",
            sheetName,
          );
        }
        if (
          current.objectKind === "chart"
          && current.chartRelationshipId
          && current.chartGraphicData
        ) {
          frames.push({
            kind: "chart",
            relationshipId: current.chartRelationshipId,
            name: current.frameName?.trim() || `Chart ${frames.length + 1}`,
            zIndex,
            anchor: finalizeAnchor(current, sheet),
          });
        } else if (
          current.objectKind === "image"
          && current.imageRelationshipId
          && !current.linkedImage
        ) {
          if (current.imageAppearanceNormalized) {
            warnings.add(
              "sheet-objects",
              "Worksheet image cropping, transforms, or effects were normalized to a rectangular stretch.",
              sheetName,
            );
          }
          frames.push({
            kind: "image",
            relationshipId: current.imageRelationshipId,
            name: current.frameName?.trim() || `Picture ${frames.length + 1}`,
            zIndex,
            anchor: finalizeAnchor(current, sheet),
            ...(current.frameDescription ? { description: current.frameDescription } : {}),
            ...(current.frameTitle ? { title: current.frameTitle } : {}),
          });
        } else if (current.objectKind) {
          warnings.add(
            "sheet-objects",
            current.linkedImage
              ? "A linked worksheet image was not imported; only embedded images are supported."
              : "An unsupported spreadsheet drawing object was not imported.",
            sheetName,
          );
        }
        if (nextZIndex - 1 > MAX_DRAWING_OBJECTS_PER_SHEET) {
          throw new XlsxWorkbookFormatError(
            "file-too-large",
            "A worksheet contains too many drawing objects.",
          );
        }
        current = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "wsDr"
        || token.name.namespaceUri !== SPREADSHEET_DRAWING_NAMESPACE
      ) invalidFile("A worksheet drawing part has an invalid root element.");
      rootSeen = true;
    } else if (
      token.name.namespaceUri === SPREADSHEET_DRAWING_NAMESPACE
      && isFrame(parent, "wsDr", SPREADSHEET_DRAWING_NAMESPACE)
      && (
        token.name.localName === "oneCellAnchor"
        || token.name.localName === "twoCellAnchor"
        || token.name.localName === "absoluteAnchor"
      )
    ) {
      if (current) invalidFile("Spreadsheet drawing anchors cannot be nested.");
      current = {
        kind: token.name.localName,
        from: {},
        to: {},
        chartGraphicData: false,
        imageAppearanceNormalized: false,
        linkedImage: false,
        hasHyperlink: false,
      };
    } else if (current && token.name.namespaceUri === SPREADSHEET_DRAWING_NAMESPACE) {
      if (isFrame(parent, current.kind, SPREADSHEET_DRAWING_NAMESPACE)) {
        const objectKind = token.name.localName === "graphicFrame"
          ? "chart"
          : token.name.localName === "pic" ? "image"
            : (
                token.name.localName === "sp"
                || token.name.localName === "grpSp"
                || token.name.localName === "cxnSp"
                || token.name.localName === "contentPart"
              ) ? "unsupported" : undefined;
        if (objectKind) {
          if (current.objectKind) invalidFile("A drawing anchor contains multiple objects.");
          current.objectKind = objectKind;
        }
      }
      if (token.name.localName === "cNvPr") {
        const idText = plainAttribute(token, "id");
        if (idText !== undefined) current.frameId = parseNonNegativeInteger(idText, "A drawing object id");
        current.frameName = plainAttribute(token, "name");
        current.frameDescription = plainAttribute(token, "descr")?.trim() || undefined;
        current.frameTitle = plainAttribute(token, "title")?.trim() || undefined;
      } else if (token.name.localName === "ext") {
        const cx = plainAttribute(token, "cx");
        const cy = plainAttribute(token, "cy");
        if (cx !== undefined && cy !== undefined) {
          current.widthEmu = parseNonNegativeInteger(cx, "A drawing extent width");
          current.heightEmu = parseNonNegativeInteger(cy, "A drawing extent height");
        }
      } else if (token.name.localName === "pos" && current.kind === "absoluteAnchor") {
        current.absoluteXEmu = parseSignedInteger(plainAttribute(token, "x"), "A drawing x position");
        current.absoluteYEmu = parseSignedInteger(plainAttribute(token, "y"), "A drawing y position");
      } else if (
        token.name.localName === "row"
        || token.name.localName === "col"
        || token.name.localName === "rowOff"
        || token.name.localName === "colOff"
      ) {
        const marker = isFrame(parent, "from", SPREADSHEET_DRAWING_NAMESPACE)
          ? current.from
          : isFrame(parent, "to", SPREADSHEET_DRAWING_NAMESPACE) ? current.to : null;
        if (marker) {
          capture = {
            field: token.name.localName === "rowOff" ? "rowOffsetEmu"
              : token.name.localName === "colOff" ? "colOffsetEmu"
                : token.name.localName,
            marker,
            text: "",
          };
        }
      }
    }
    if (
      current
      && token.name.namespaceUri === DRAWING_NAMESPACE
      && (token.name.localName === "hlinkClick" || token.name.localName === "hlinkHover")
    ) current.hasHyperlink = true;
    if (
      current
      && token.name.namespaceUri === DRAWING_NAMESPACE
      && token.name.localName === "graphicData"
      && plainAttribute(token, "uri") === CHART_GRAPHIC_DATA_URI
    ) current.chartGraphicData = true;
    if (
      current
      && token.name.namespaceUri === CHART_NAMESPACE
      && token.name.localName === "chart"
    ) {
      const relationshipId = relationshipAttribute(token, "id")?.trim();
      if (!relationshipId) invalidFile("A chart frame has no chart relationship id.");
      current.chartRelationshipId = relationshipId;
    }
    if (
      current?.objectKind === "image"
      && token.name.namespaceUri === DRAWING_NAMESPACE
      && token.name.localName === "blip"
    ) {
      const relationshipId = relationshipAttribute(token, "embed")?.trim();
      const linkedRelationshipId = relationshipAttribute(token, "link")?.trim();
      if (relationshipId && linkedRelationshipId) {
        invalidFile("A worksheet image cannot be both embedded and linked.");
      }
      if (relationshipId) current.imageRelationshipId = relationshipId;
      if (linkedRelationshipId) current.linkedImage = true;
    }
    if (current?.objectKind === "image" && token.name.namespaceUri === DRAWING_NAMESPACE) {
      const unsupportedImageAppearance = (
        token.name.localName === "srcRect" && token.attributes.length > 0
      ) || token.name.localName === "tile"
        || (
          token.name.localName === "xfrm"
          && ["rot", "flipH", "flipV"].some((name) => plainAttribute(token, name) !== undefined)
        )
        || (
          token.name.localName === "prstGeom"
          && plainAttribute(token, "prst") !== "rect"
        )
        || [
          "alphaBiLevel",
          "alphaCeiling",
          "alphaFloor",
          "alphaInv",
          "alphaMod",
          "alphaModFix",
          "alphaRepl",
          "biLevel",
          "blur",
          "clrChange",
          "clrRepl",
          "duotone",
          "fillOverlay",
          "grayscl",
          "hsl",
          "lum",
          "tint",
        ].includes(token.name.localName);
      if (unsupportedImageAppearance) current.imageAppearanceNormalized = true;
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }
  if (!rootSeen) invalidFile("A worksheet drawing part is empty.");
  if (current || capture) invalidFile("A worksheet drawing part ended unexpectedly.");
  return frames;
}

function node(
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

function attr(localName: string, value: string): XmlWriteAttribute {
  return { name: { localName }, value };
}

function relAttr(localName: string, value: string): XmlWriteAttribute {
  return {
    name: { prefix: "r", localName, namespaceUri: DOCUMENT_RELATIONSHIPS_NAMESPACE },
    value,
  };
}

function textNode(prefix: string, namespaceUri: string, localName: string, value: number): XmlElementNode {
  return node(prefix, namespaceUri, localName, [], [{ type: "text", value: String(value) }]);
}

function pixelsToEmus(value: number, label: string): string {
  if (!Number.isFinite(value) || value < 0) invalidFile(`${label} is invalid.`);
  return String(Math.round(value * EMUS_PER_PIXEL));
}

export type SpreadsheetMlDrawingObject =
  | {
      kind: "chart";
      record: XlsxCoreChartRecord;
      relationshipId: string;
    }
  | {
      kind: "image";
      record: XlsxCoreImageRecord;
      relationshipId: string;
    };

export function writeSpreadsheetMlDrawing(
  objects: readonly SpreadsheetMlDrawingObject[],
): Uint8Array {
  if (objects.length > MAX_DRAWING_OBJECTS_PER_SHEET) {
    invalidFile("A worksheet drawing has too many object assignments.");
  }
  const root = node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "wsDr", [], objects.map((object, index) => {
    const { relationshipId } = object;
    const anchor = object.record.anchor;
    if (
      !Number.isInteger(anchor.row)
      || !Number.isInteger(anchor.col)
      || anchor.row < 0
      || anchor.col < 0
      || anchor.row >= MAX_XLSX_ROWS
      || anchor.col >= MAX_XLSX_COLUMNS
      || !Number.isFinite(anchor.offsetX)
      || !Number.isFinite(anchor.offsetY)
      || anchor.offsetX < 0
      || anchor.offsetY < 0
      || !Number.isFinite(anchor.width)
      || !Number.isFinite(anchor.height)
      || anchor.width < 1
      || anchor.height < 1
    ) invalidFile("A sheet object has an invalid drawing anchor.");
    if (!relationshipId) invalidFile("A drawing object is missing its relationship id.");
    const drawingId = index + 2;
    return node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "oneCellAnchor", [], [
      node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "from", [], [
        textNode("xdr", SPREADSHEET_DRAWING_NAMESPACE, "col", anchor.col),
        textNode("xdr", SPREADSHEET_DRAWING_NAMESPACE, "colOff", Math.round(anchor.offsetX * EMUS_PER_PIXEL)),
        textNode("xdr", SPREADSHEET_DRAWING_NAMESPACE, "row", anchor.row),
        textNode("xdr", SPREADSHEET_DRAWING_NAMESPACE, "rowOff", Math.round(anchor.offsetY * EMUS_PER_PIXEL)),
      ]),
      node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "ext", [
        attr("cx", pixelsToEmus(anchor.width, "A drawing width")),
        attr("cy", pixelsToEmus(anchor.height, "A drawing height")),
      ]),
      object.kind === "chart"
        ? node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "graphicFrame", [attr("macro", "")], [
            node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "nvGraphicFramePr", [], [
              node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "cNvPr", [
                attr("id", String(drawingId)),
                attr("name", object.record.name),
              ]),
              node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "cNvGraphicFramePr"),
            ]),
            node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "xfrm", [], [
              node("a", DRAWING_NAMESPACE, "off", [attr("x", "0"), attr("y", "0")]),
              node("a", DRAWING_NAMESPACE, "ext", [attr("cx", "0"), attr("cy", "0")]),
            ]),
            node("a", DRAWING_NAMESPACE, "graphic", [], [
              node("a", DRAWING_NAMESPACE, "graphicData", [attr("uri", CHART_GRAPHIC_DATA_URI)], [
                node("c", CHART_NAMESPACE, "chart", [relAttr("id", relationshipId)]),
              ]),
            ]),
          ])
        : node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "pic", [], [
            node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "nvPicPr", [], [
              node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "cNvPr", [
                attr("id", String(drawingId)),
                attr("name", object.record.name),
                ...(object.record.description ? [attr("descr", object.record.description)] : []),
                ...(object.record.title ? [attr("title", object.record.title)] : []),
              ]),
              node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "cNvPicPr"),
            ]),
            node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "blipFill", [], [
              node("a", DRAWING_NAMESPACE, "blip", [relAttr("embed", relationshipId)]),
              node("a", DRAWING_NAMESPACE, "stretch", [], [
                node("a", DRAWING_NAMESPACE, "fillRect"),
              ]),
            ]),
            node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "spPr", [], [
              node("a", DRAWING_NAMESPACE, "xfrm", [], [
                node("a", DRAWING_NAMESPACE, "off", [attr("x", "0"), attr("y", "0")]),
                node("a", DRAWING_NAMESPACE, "ext", [
                  attr("cx", pixelsToEmus(anchor.width, "An image width")),
                  attr("cy", pixelsToEmus(anchor.height, "An image height")),
                ]),
              ]),
              node("a", DRAWING_NAMESPACE, "prstGeom", [attr("prst", "rect")], [
                node("a", DRAWING_NAMESPACE, "avLst"),
              ]),
            ]),
          ]),
      node("xdr", SPREADSHEET_DRAWING_NAMESPACE, "clientData"),
    ]);
  }));
  return writeXml({
    ...root,
    namespaces: [
      {prefix: "xdr", namespaceUri: SPREADSHEET_DRAWING_NAMESPACE},
      {prefix: "a", namespaceUri: DRAWING_NAMESPACE},
      {prefix: "c", namespaceUri: CHART_NAMESPACE},
      {prefix: "r", namespaceUri: DOCUMENT_RELATIONSHIPS_NAMESPACE},
    ],
  });
}
