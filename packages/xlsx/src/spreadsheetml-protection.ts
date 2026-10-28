import {tokenizeXml} from "./spreadsheetml-xml";
import { colToLetter, labelToCoord } from "./spreadsheet-primitives";
import type {
  XlsxCoreEditableRange as WorksheetEditableRange,
  XlsxCoreMergeRecord as SelectionRange,
  XlsxCoreProtectionPermissions as WorksheetProtectionPermissions,
  XlsxCoreProtectionRecord as WorksheetProtection,
  XlsxCoreProtectionVerifier as WorksheetProtectionVerifier,
} from "./xlsx-core-records";
import {
  type XmlElementNode,
  type XmlStartElementToken,
  type XmlWriteAttribute,
} from "@msheet/ooxml";
import {
  DEFAULT_XLSX_PROTECTION_PERMISSIONS as DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS,
  normalizeXlsxProtection as normalizeWorksheetProtection,
} from "./xlsx-record-normalization";
import {
  XlsxWorkbookFormatError,
  type XlsxCompatibilityWarningCode,
} from "./xlsx-workbook";

const SPREADSHEETML_NAMESPACE =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT_SPREADSHEETML_NAMESPACE =
  "http://purl.oclc.org/ooxml/spreadsheetml/main";
const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;
const MAX_PROTECTED_RANGES_PER_SHEET = 1_000;
const MAX_AREAS_PER_PROTECTED_RANGE = 1_000;
const MAX_PROTECTED_RANGE_NAME_LENGTH = 255;
const MAX_VERIFIER_TEXT_LENGTH = 4_096;
const MAX_ALGORITHM_NAME_LENGTH = 255;
const MAX_UNSIGNED_INT = 4_294_967_295;

const PERMISSION_ATTRIBUTES: ReadonlyArray<readonly [
  keyof WorksheetProtectionPermissions,
  string,
  boolean,
]> = [
  // The third item is the OOXML default for the lock flag when omitted.
  ["selectLockedCells", "selectLockedCells", false],
  ["selectUnlockedCells", "selectUnlockedCells", false],
  ["formatCells", "formatCells", true],
  ["formatColumns", "formatColumns", true],
  ["formatRows", "formatRows", true],
  ["insertColumns", "insertColumns", true],
  ["insertRows", "insertRows", true],
  ["insertHyperlinks", "insertHyperlinks", true],
  ["deleteColumns", "deleteColumns", true],
  ["deleteRows", "deleteRows", true],
  ["sort", "sort", true],
  ["autoFilter", "autoFilter", true],
  ["pivotTables", "pivotTables", true],
  ["editObjects", "objects", false],
  ["editScenarios", "scenarios", false],
];

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
}

export interface SpreadsheetMlProtectionWarningSink {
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
  return token.attributes.find((candidate) => (
    candidate.name.localName === localName && candidate.name.namespaceUri === null
  ))?.value;
}

function parseBoolean(value: string | undefined, fallback: boolean): boolean {
  if (value === undefined) return fallback;
  if (value === "1" || value === "true") return true;
  if (value === "0" || value === "false") return false;
  return invalidFile(`A worksheet-protection boolean is invalid: ${JSON.stringify(value)}.`);
}

function parseUnsignedInteger(value: string | undefined, label: string): number {
  if (value === undefined || !/^[0-9]+$/.test(value)) {
    return invalidFile(`${label} must be an unsigned integer.`);
  }
  const parsed = Number(value);
  if (!Number.isSafeInteger(parsed) || parsed > MAX_UNSIGNED_INT) {
    return invalidFile(`${label} is outside the supported range.`);
  }
  return parsed;
}

function isBase64(value: string): boolean {
  return value.length > 0
    && value.length <= MAX_VERIFIER_TEXT_LENGTH
    && value.length % 4 === 0
    && /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(value);
}

function parseVerifier(token: XmlStartElementToken): WorksheetProtectionVerifier | undefined {
  const legacy = attribute(token, "password");
  const algorithm = attribute(token, "algorithmName");
  const hashValue = attribute(token, "hashValue");
  const saltValue = attribute(token, "saltValue");
  const spinCount = attribute(token, "spinCount");
  const modernCount = [algorithm, hashValue, saltValue, spinCount]
    .filter((value) => value !== undefined).length;
  if (legacy !== undefined && modernCount > 0) {
    return invalidFile("Worksheet protection mixes legacy and modern password verifiers.");
  }
  if (legacy !== undefined) {
    if (!/^[0-9A-F]{4}$/i.test(legacy)) {
      return invalidFile("A legacy worksheet-protection verifier is invalid.");
    }
    return { kind: "legacy", hash: legacy.toUpperCase() };
  }
  if (modernCount === 0) return undefined;
  if (modernCount !== 4) {
    return invalidFile("A modern worksheet-protection verifier is incomplete.");
  }
  if (
    !algorithm
    || algorithm.length > MAX_ALGORITHM_NAME_LENGTH
    || !hashValue
    || !saltValue
    || !isBase64(hashValue)
    || !isBase64(saltValue)
  ) return invalidFile("A modern worksheet-protection verifier is invalid.");
  return {
    kind: "modern",
    algorithm,
    hashValue,
    saltValue,
    spinCount: parseUnsignedInteger(spinCount, "A worksheet-protection spin count"),
  };
}

function parseCellReference(value: string): { row: number; col: number } | null {
  if (value.includes("!")) return null;
  const coord = labelToCoord(value.replace(/\$/g, ""));
  if (
    !coord
    || coord.row < 0
    || coord.row >= MAX_XLSX_ROWS
    || coord.col < 0
    || coord.col >= MAX_XLSX_COLUMNS
  ) return null;
  return coord;
}

function parseProtectedRangeReference(value: string): SelectionRange {
  const [startText, endText = startText, extra] = value.split(":");
  const start = startText ? parseCellReference(startText) : null;
  const end = endText ? parseCellReference(endText) : null;
  if (
    extra !== undefined
    || !start
    || !end
    || start.row > end.row
    || start.col > end.col
  ) return invalidFile(`A protected-range reference is invalid: ${JSON.stringify(value)}.`);
  return { start, end };
}

function parseProtectedRange(token: XmlStartElementToken): WorksheetEditableRange {
  const name = attribute(token, "name");
  const sqref = attribute(token, "sqref");
  if (!name || name.trim() !== name || name.length > MAX_PROTECTED_RANGE_NAME_LENGTH) {
    return invalidFile("A protected range has an invalid name.");
  }
  const references = sqref?.trim().split(/\s+/).filter(Boolean) ?? [];
  if (references.length === 0 || references.length > MAX_AREAS_PER_PROTECTED_RANGE) {
    return invalidFile("A protected range has an invalid number of worksheet areas.");
  }
  const seen = new Set<string>();
  const ranges = references.map((reference) => {
    const range = parseProtectedRangeReference(reference);
    const key = `${range.start.row},${range.start.col}:${range.end.row},${range.end.col}`;
    if (seen.has(key)) invalidFile("A protected range contains duplicate worksheet areas.");
    seen.add(key);
    return range;
  });
  const verifier = parseVerifier(token);
  return {
    name,
    ranges,
    access: verifier
      ? { kind: "password", verifier }
      : { kind: "open" },
  };
}

export function parseSpreadsheetMlWorksheetProtection(
  bytes: Uint8Array,
  warnings: SpreadsheetMlProtectionWarningSink,
  sheetName: string,
): WorksheetProtection | undefined {
  const stack: ElementFrame[] = [];
  const editableRanges: WorksheetEditableRange[] = [];
  const editableRangeNames = new Set<string>();
  let protection: WorksheetProtection | undefined;
  let sheetProtectionSeen = false;
  let protectedRangesSeen = false;
  let securityDescriptorSeen = false;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "end-element") {
      stack.pop();
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      if (token.name.localName === "sheetProtection" && isParent(parent, "worksheet")) {
        if (sheetProtectionSeen) invalidFile("A worksheet contains duplicate sheetProtection elements.");
        sheetProtectionSeen = true;
        const verifier = parseVerifier(token);
        if (parseBoolean(attribute(token, "sheet"), false)) {
          const permissions = { ...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS };
          for (const [permission, xmlAttribute, lockedDefault] of PERMISSION_ATTRIBUTES) {
            permissions[permission] = !parseBoolean(
              attribute(token, xmlAttribute),
              lockedDefault,
            );
          }
          protection = { permissions, ...(verifier ? { verifier } : {}) };
        }
      } else if (token.name.localName === "protectedRanges" && isParent(parent, "worksheet")) {
        if (protectedRangesSeen) invalidFile("A worksheet contains duplicate protectedRanges elements.");
        protectedRangesSeen = true;
      } else if (token.name.localName === "protectedRange" && isParent(parent, "protectedRanges")) {
        if (editableRanges.length >= MAX_PROTECTED_RANGES_PER_SHEET) {
          throw new XlsxWorkbookFormatError(
            "file-too-large",
            "A worksheet contains too many protected ranges.",
          );
        }
        const editableRange = parseProtectedRange(token);
        const normalizedName = editableRange.name.normalize("NFC").toLowerCase();
        if (editableRangeNames.has(normalizedName)) {
          invalidFile("Protected-range names must be unique within a worksheet.");
        }
        editableRangeNames.add(normalizedName);
        editableRanges.push(editableRange);
        if (attribute(token, "securityDescriptor") !== undefined) securityDescriptorSeen = true;
      } else if (token.name.localName === "protectedRange" && isParent(parent, "worksheet")) {
        invalidFile("A protectedRange element must be inside protectedRanges.");
      } else if (
        token.name.localName === "securityDescriptor"
        && isParent(parent, "protectedRange")
      ) {
        securityDescriptorSeen = true;
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (securityDescriptorSeen) {
    warnings.add(
      "protection",
      "Identity-based protected-range security descriptors are not preserved.",
      sheetName,
    );
  }
  if (protectedRangesSeen && editableRanges.length === 0) {
    invalidFile("A protectedRanges element must contain at least one protected range.");
  }
  if (!protection) {
    if (editableRanges.length > 0) {
      warnings.add(
        "protection",
        "Inactive editable ranges were ignored because worksheet protection is off.",
        sheetName,
      );
    }
    return undefined;
  }
  return normalizeWorksheetProtection({
    ...protection,
    ...(editableRanges.length > 0 ? { editableRanges } : {}),
  });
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

function verifierAttributes(verifier: WorksheetProtectionVerifier | undefined): XmlWriteAttribute[] {
  if (!verifier) return [];
  if (verifier.kind === "legacy") {
    if (!/^[0-9A-F]{4}$/i.test(verifier.hash)) {
      invalidFile("A legacy worksheet-protection verifier is invalid.");
    }
    return [plainAttribute("password", verifier.hash.toUpperCase())];
  }
  if (
    !verifier.algorithm
    || verifier.algorithm.length > MAX_ALGORITHM_NAME_LENGTH
    || !isBase64(verifier.hashValue)
    || !isBase64(verifier.saltValue)
    || !Number.isSafeInteger(verifier.spinCount)
    || verifier.spinCount < 0
    || verifier.spinCount > MAX_UNSIGNED_INT
  ) invalidFile("A modern worksheet-protection verifier is invalid.");
  return [
    plainAttribute("algorithmName", verifier.algorithm),
    plainAttribute("hashValue", verifier.hashValue),
    plainAttribute("saltValue", verifier.saltValue),
    plainAttribute("spinCount", String(verifier.spinCount)),
  ];
}

function cellReference(row: number, col: number): string {
  if (
    !Number.isInteger(row)
    || !Number.isInteger(col)
    || row < 0
    || row >= MAX_XLSX_ROWS
    || col < 0
    || col >= MAX_XLSX_COLUMNS
  ) invalidFile("A protected-range coordinate is outside the XLSX grid.");
  return `${colToLetter(col)}${row + 1}`;
}

function rangeReference(range: SelectionRange): string {
  if (range.start.row > range.end.row || range.start.col > range.end.col) {
    invalidFile("A protected-range worksheet area is reversed.");
  }
  const start = cellReference(range.start.row, range.start.col);
  const end = cellReference(range.end.row, range.end.col);
  return start === end ? start : `${start}:${end}`;
}

export function writeSpreadsheetMlWorksheetProtection(
  source: WorksheetProtection,
): { sheetProtection: XmlElementNode; protectedRanges?: XmlElementNode } {
  const permissions = source.permissions;
  for (const [permission] of PERMISSION_ATTRIBUTES) {
    if (typeof permissions?.[permission] !== "boolean") {
      invalidFile(`Worksheet protection has an invalid ${permission} permission.`);
    }
  }
  const editableRanges = source.editableRanges ?? [];
  if (!Array.isArray(editableRanges) || editableRanges.length > MAX_PROTECTED_RANGES_PER_SHEET) {
    throw new XlsxWorkbookFormatError(
      "file-too-large",
      "A worksheet contains too many protected ranges.",
    );
  }
  const names = new Set<string>();
  const rangeNodes = editableRanges.map((editableRange) => {
    if (
      !editableRange.name
      || editableRange.name.trim() !== editableRange.name
      || editableRange.name.length > MAX_PROTECTED_RANGE_NAME_LENGTH
    ) invalidFile("A protected range has an invalid name.");
    const normalizedName = editableRange.name.normalize("NFC").toLowerCase();
    if (names.has(normalizedName)) invalidFile("Protected-range names must be unique within a worksheet.");
    names.add(normalizedName);
    if (
      !Array.isArray(editableRange.ranges)
      || editableRange.ranges.length === 0
      || editableRange.ranges.length > MAX_AREAS_PER_PROTECTED_RANGE
    ) invalidFile("A protected range has an invalid number of worksheet areas.");
    const references = editableRange.ranges.map(rangeReference);
    if (new Set(references).size !== references.length) {
      invalidFile("A protected range contains duplicate worksheet areas.");
    }
    const verifier = editableRange.access?.kind === "password"
      ? editableRange.access.verifier
      : editableRange.access?.kind === "open"
        ? undefined
        : invalidFile("A protected range has invalid access metadata.");
    return element("protectedRange", [
      plainAttribute("name", editableRange.name),
      plainAttribute("sqref", references.join(" ")),
      ...verifierAttributes(verifier),
    ]);
  });
  return {
    sheetProtection: element("sheetProtection", [
      plainAttribute("sheet", "1"),
      ...verifierAttributes(source.verifier),
      ...PERMISSION_ATTRIBUTES.map(([permission, xmlAttribute]) => (
        plainAttribute(xmlAttribute, permissions[permission] ? "0" : "1")
      )),
    ]),
    ...(rangeNodes.length > 0
      ? { protectedRanges: element("protectedRanges", [], rangeNodes) }
      : {}),
  };
}
