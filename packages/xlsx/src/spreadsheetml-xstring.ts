import {writeXml, type XmlElementNode, type XmlNameInput, type XmlStartElementToken, type XmlWriteAttribute, type XmlWriteOptions} from "@msheet/ooxml";

/** ECMA-376 Part 1 sml.xsd (and dml-chart.xsd for c:*). ST_Formula
 * derives from ST_Xstring. Keep the reader and writer on this same registry.
 * Presentation fields absent from our records are still classified here when
 * readers inspect them for loss diagnostics. DrawingML, VML and threaded
 * comments deliberately have no entries.
 */
export const XSTRING_FIELDS = {
  "sml:t": ["#text"],
  "sml:v": ["#text"],
  "sml:f": ["#text"],
  "sml:sheet": ["name"],
  "sml:protectedRange": ["name", "algorithmName"],
  "sml:sheetProtection": ["algorithmName"],
  "sml:definedName": ["#text", "name", "comment", "description", "help", "customMenu", "statusBar"],
  "sml:table": ["name", "displayName", "comment"],
  "sml:tableColumn": ["name", "uniqueName", "totalsRowLabel"],
  "sml:calculatedColumnFormula": ["#text"],
  "sml:totalsRowFormula": ["#text"],
  "sml:author": ["#text"],
  "sml:hyperlink": ["location", "tooltip", "display"],
  "sml:dataValidation": ["promptTitle", "prompt", "errorTitle", "error"],
  "x14:dataValidation": ["promptTitle", "prompt", "errorTitle", "error"],
  "xm:f": ["#text"],
  "sml:formula1": ["#text"],
  "sml:formula2": ["#text"],
  "sml:formula": ["#text"],
  "sml:oddHeader": ["#text"],
  "sml:oddFooter": ["#text"],
  "sml:evenHeader": ["#text"],
  "sml:evenFooter": ["#text"],
  "sml:firstHeader": ["#text"],
  "sml:firstFooter": ["#text"],
  "sml:numFmt": ["formatCode"],
  "sml:name": ["val"],
  "sml:rFont": ["val"],
  "sml:cellStyle": ["name"],
  "sml:tableStyleInfo": ["name"],
  "sml:filter": ["val", "name", "description", "stringValue1", "stringValue2"],
  "sml:customFilter": ["val"],
  "sml:cacheField": ["name", "caption", "formula", "propertyName"],
  "sml:worksheetSource": ["sheet", "name"],
  "sml:s": ["v", "c"],
  "sml:pivotTableDefinition": ["name", "dataCaption", "grandTotalCaption", "errorCaption", "missingCaption", "pageStyle", "pivotTableStyle", "vacatedStyle", "tag", "rowHeaderCaption", "colHeaderCaption"],
  "sml:pivotField": ["name", "subtotalCaption", "uniqueMemberProperty"],
  "sml:dataField": ["name"],
  "sml:item": ["n"],
  "sml:pageField": ["name", "cap"],
  "c:name": ["#text"],
  "c:v": ["#text"],
  "c:formatCode": ["#text"],
  "c:numFmt": ["formatCode"],
} as const;

export function decodeXstring(value: string): string {
  // replace scans the original input exactly once; decoded underscores never
  // introduce another escape into the scan. UTF-16 units naturally join pairs.
  return value.replace(/_x([0-9a-fA-F]{4})_/g, (_, hex: string) => String.fromCharCode(Number.parseInt(hex, 16)));
}

function escapeUnit(unit: number): string {
  return `_x${unit.toString(16).toUpperCase().padStart(4, "0")}_`;
}

export function encodeXstring(value: string): string {
  let result = "";
  for (let index = 0; index < value.length; index++) {
    const unit = value.charCodeAt(index);
    if (unit === 0x5f && /^_x[0-9a-fA-F]{4}_/.test(value.slice(index, index + 7))) {
      result += "_x005F_";
    } else if (unit < 0x20 && unit !== 9 && unit !== 10 || unit === 0xfffe || unit === 0xffff) {
      result += escapeUnit(unit);
    } else if (unit >= 0xd800 && unit <= 0xdbff) {
      const next = value.charCodeAt(index + 1);
      if (next >= 0xdc00 && next <= 0xdfff) result += value[index]! + value[++index]!;
      else result += escapeUnit(unit);
    } else if (unit >= 0xdc00 && unit <= 0xdfff) result += escapeUnit(unit);
    else result += value[index];
  }
  return result;
}

type ElementName = Pick<XmlNameInput, "localName" | "namespaceUri">;

function fieldKind(name: ElementName, field: string): string {
  const namespace = name.namespaceUri;
  const prefix = namespace === "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    || namespace === "http://purl.oclc.org/ooxml/spreadsheetml/main" ? "sml"
    : namespace === "http://schemas.openxmlformats.org/drawingml/2006/chart"
      || namespace === "http://purl.oclc.org/ooxml/drawingml/chart" ? "c"
      : namespace === "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" ? "x14"
        : namespace === "http://schemas.microsoft.com/office/excel/2006/main" ? "xm"
      : namespace === "http://schemas.openxmlformats.org/drawingml/2006/main" ? "a"
        : namespace === "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments" ? "threadedComment"
          : `{${namespace ?? ""}}`;
  return `${prefix}:${name.localName}${field === "#text" ? "#text" : `@${field}`}`;
}

function isXstring(name: ElementName, field: string): boolean {
  const kind = fieldKind(name, field);
  const key = kind.slice(0, kind.indexOf(field === "#text" ? "#" : "@"));
  return (XSTRING_FIELDS[key as keyof typeof XSTRING_FIELDS] as readonly string[] | undefined)?.includes(field) ?? false;
}

export function readXstringAttribute(token: XmlStartElementToken, localName: string, namespaceUri: string | null = null): string | undefined {
  const value = token.attributes.find(attribute => attribute.name.localName === localName && attribute.name.namespaceUri === namespaceUri)?.value;
  return value !== undefined && namespaceUri === null && isXstring(token.name, localName) ? decodeXstring(value) : value;
}

/** Call only once the entire text of this element has been assembled. */
export function readXstringText(name: ElementName | undefined, value: string): string {
  return name && isXstring(name, "#text") ? decodeXstring(value) : value;
}

type UnsupportedFieldSink = (fieldKind: string) => void;

function writeField(name: ElementName, field: string, value: string, unsupported?: UnsupportedFieldSink): string {
  if (isXstring(name, field)) return encodeXstring(value);
  // Iterate code points so valid supplementary characters remain intact, while
  // each forbidden code point (including a lone surrogate) gets one replacement.
  let result = "", replaced = false;
  for (const character of value) {
    const point = character.codePointAt(0)!;
    if (point < 0x20 && point !== 9 && point !== 10 && point !== 13
      || point >= 0xd800 && point <= 0xdfff || point === 0xfffe || point === 0xffff) {
      result += "\uFFFD";
      replaced = true;
    } else result += character;
  }
  if (replaced) unsupported?.(fieldKind(name, field));
  return result;
}

export function writeXstringAttribute(name: ElementName, attribute: XmlWriteAttribute, unsupported?: UnsupportedFieldSink): XmlWriteAttribute {
  return {...attribute, value: writeField(name, attribute.name.namespaceUri ? `{${attribute.name.namespaceUri}}${attribute.name.localName}` : attribute.name.localName, attribute.value, unsupported)};
}

export function writeXstringText(name: ElementName, value: string, unsupported?: UnsupportedFieldSink): string {
  return writeField(name, "#text", value, unsupported);
}

// Part writers also work independently of the package writer. Retain their
// field diagnostics with their output bytes until package ownership is known.
const unsupportedFields = new WeakMap<Uint8Array, readonly string[]>();

export function xstringUnsupportedFields(bytes: Uint8Array): readonly string[] {
  return unsupportedFields.get(bytes) ?? [];
}

export function writeXstringXml(root: XmlElementNode, options: XmlWriteOptions = {}): Uint8Array {
  const fields = new Set<string>();
  const report: UnsupportedFieldSink = kind => {fields.add(kind);};
  function visit(node: XmlElementNode): XmlElementNode {
    return {...node,
      ...(node.attributes ? {attributes: node.attributes.map(attribute => writeXstringAttribute(node.name, attribute, report))} : {}),
      ...(node.children ? {children: node.children.map(child => child.type === "element" ? visit(child)
        : child.type === "text" ? {...child, value: writeXstringText(node.name, child.value, report)} : child)} : {}),
    };
  }
  const bytes = writeXml(visit(root), options);
  unsupportedFields.set(bytes, [...fields]);
  return bytes;
}
