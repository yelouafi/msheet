import {tokenizeXml} from "./spreadsheetml-xml";
import {
  writeXml,
  type XmlElementNode,
  type XmlStartElementToken,
  type XmlWriteAttribute,
  type XmlWriteNode,
} from "@msheet/ooxml";
import { XlsxWorkbookFormatError } from "./xlsx-workbook";

const SPREADSHEETML_NAMESPACE =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT_SPREADSHEETML_NAMESPACE =
  "http://purl.oclc.org/ooxml/spreadsheetml/main";
const DYNAMIC_ARRAY_NAMESPACE =
  "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";
const DYNAMIC_ARRAY_METADATA_NAME = "XLDAPR";
const DYNAMIC_ARRAY_EXTENSION_URI = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}";

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
}

interface MetadataRecord {
  typeIndex: number;
  valueIndex: number;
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
  return token.attributes.find((candidate) => (
    candidate.name.localName === localName && candidate.name.namespaceUri === null
  ))?.value;
}

function parseBoolean(value: string | undefined, fallback: boolean): boolean {
  if (value === undefined) return fallback;
  if (value === "1" || value === "true") return true;
  if (value === "0" || value === "false") return false;
  return invalidFile(`SpreadsheetML contains an invalid boolean: ${JSON.stringify(value)}.`);
}

function parseUnsignedInteger(
  value: string | undefined,
  label: string,
  minimum: number = 0,
): number {
  if (value === undefined || !/^[0-9]+$/.test(value)) {
    return invalidFile(`${label} must be an unsigned integer.`);
  }
  const parsed = Number(value);
  if (!Number.isSafeInteger(parsed) || parsed < minimum) {
    return invalidFile(`${label} is outside the supported range.`);
  }
  return parsed;
}

export function parseDynamicArrayMetadata(bytes: Uint8Array): ReadonlySet<number> {
  const stack: ElementFrame[] = [];
  const metadataTypeNames: string[] = [];
  const dynamicFutureRecords: boolean[] = [];
  const cellMetadataBlocks: MetadataRecord[][] = [];
  let rootSeen = false;
  let currentFutureMetadataName: string | null = null;
  let currentFutureBlockDynamic: boolean | null = null;
  let currentExtensionIsDynamic = false;
  let currentCellMetadataBlock: MetadataRecord[] | null = null;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "end-element") {
      const ended = stack.pop();
      const parent = stack[stack.length - 1];
      if (isParent(ended, "bk") && isParent(parent, "futureMetadata")) {
        if (currentFutureMetadataName === DYNAMIC_ARRAY_METADATA_NAME) {
          dynamicFutureRecords.push(currentFutureBlockDynamic === true);
        }
        currentFutureBlockDynamic = null;
      } else if (isParent(ended, "futureMetadata")) {
        currentFutureMetadataName = null;
      } else if (isParent(ended, "ext")) {
        currentExtensionIsDynamic = false;
      } else if (isParent(ended, "bk") && isParent(parent, "cellMetadata")) {
        cellMetadataBlocks.push(currentCellMetadataBlock ?? []);
        currentCellMetadataBlock = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "metadata"
        || !isSpreadsheetMlNamespace(token.name.namespaceUri)
      ) invalidFile("The workbook metadata part has an invalid root element.");
      rootSeen = true;
    } else if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      if (token.name.localName === "metadataType" && isParent(parent, "metadataTypes")) {
        const name = attribute(token, "name");
        if (!name) invalidFile("A workbook metadata type is missing its name.");
        if (metadataTypeNames.includes(name)) {
          invalidFile("The workbook metadata part contains duplicate metadata types.");
        }
        metadataTypeNames.push(name);
      } else if (token.name.localName === "futureMetadata" && isParent(parent, "metadata")) {
        currentFutureMetadataName = attribute(token, "name") ?? null;
      } else if (token.name.localName === "bk" && isParent(parent, "futureMetadata")) {
        currentFutureBlockDynamic = false;
      } else if (token.name.localName === "bk" && isParent(parent, "cellMetadata")) {
        currentCellMetadataBlock = [];
      } else if (token.name.localName === "ext" && isParent(parent, "extLst")) {
        currentExtensionIsDynamic = attribute(token, "uri")?.toLowerCase() === DYNAMIC_ARRAY_EXTENSION_URI;
      } else if (
        token.name.localName === "rc"
        && isParent(parent, "bk")
        && currentCellMetadataBlock
      ) {
        currentCellMetadataBlock.push({
          typeIndex: parseUnsignedInteger(attribute(token, "t"), "A cell metadata type index", 1),
          valueIndex: parseUnsignedInteger(attribute(token, "v"), "A cell metadata value index"),
        });
      }
    } else if (
      token.name.namespaceUri === DYNAMIC_ARRAY_NAMESPACE
      && token.name.localName === "dynamicArrayProperties"
      && currentFutureBlockDynamic !== null
      && currentExtensionIsDynamic
    ) {
      currentFutureBlockDynamic = parseBoolean(attribute(token, "fDynamic"), false);
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (!rootSeen) invalidFile("The workbook metadata part is empty.");
  const dynamicTypeIndex = metadataTypeNames.indexOf(DYNAMIC_ARRAY_METADATA_NAME) + 1;
  if (dynamicTypeIndex === 0) return new Set();
  const result = new Set<number>();
  cellMetadataBlocks.forEach((records, index) => {
    if (records.some((record) => (
      record.typeIndex === dynamicTypeIndex
      && dynamicFutureRecords[record.valueIndex] === true
    ))) result.add(index + 1);
  });
  return result;
}

function element(
  localName: string,
  attributes: readonly XmlWriteAttribute[] = [],
  children: readonly XmlWriteNode[] = [],
  namespaceUri: string = SPREADSHEETML_NAMESPACE,
): XmlElementNode {
  return {
    type: "element",
    name: { localName, namespaceUri, ...(namespaceUri === DYNAMIC_ARRAY_NAMESPACE ? {prefix: "xda"} : {}) },
    ...(attributes.length > 0 ? { attributes } : {}),
    ...(children.length > 0 ? { children } : {}),
  };
}

function plainAttribute(localName: string, value: string): XmlWriteAttribute {
  return { name: { localName }, value };
}

export function writeDynamicArrayMetadata(): Uint8Array {
  const enabled = [
    "copy",
    "pasteAll",
    "pasteValues",
    "merge",
    "splitFirst",
    "rowColShift",
    "clearFormats",
    "clearComments",
    "assign",
    "coerce",
    "cellMeta",
  ].map((name) => plainAttribute(name, "1"));
  const root = element("metadata", [], [
    element("metadataTypes", [plainAttribute("count", "1")], [
      element("metadataType", [
        plainAttribute("name", DYNAMIC_ARRAY_METADATA_NAME),
        plainAttribute("minSupportedVersion", "120000"),
        ...enabled,
      ]),
    ]),
    element("futureMetadata", [
      plainAttribute("name", DYNAMIC_ARRAY_METADATA_NAME),
      plainAttribute("count", "1"),
    ], [
      element("bk", [], [
        element("extLst", [], [
          element("ext", [plainAttribute("uri", DYNAMIC_ARRAY_EXTENSION_URI)], [
            element("dynamicArrayProperties", [
              plainAttribute("fDynamic", "1"),
              plainAttribute("fCollapsed", "0"),
            ], [], DYNAMIC_ARRAY_NAMESPACE),
          ]),
        ]),
      ]),
    ]),
    element("cellMetadata", [plainAttribute("count", "1")], [
      element("bk", [], [
        element("rc", [plainAttribute("t", "1"), plainAttribute("v", "0")]),
      ]),
    ]),
  ]);
  return writeXml({
    ...root,
    namespaces: [
      {prefix: "xda", namespaceUri: DYNAMIC_ARRAY_NAMESPACE},
    ],
  }, {standalone: true});
}
