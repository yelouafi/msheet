import {writeXstringXml as writeXml} from "./spreadsheetml-xstring";
import {tokenizeXml} from "./spreadsheetml-xml";
import {
  colToLetter,
  labelToCoord,
  MAX_XLSX_THREADED_COMMENT_MENTIONS as MAX_THREADED_COMMENT_MENTIONS,
  MAX_XLSX_THREADED_COMMENT_PERSONS as MAX_THREADED_COMMENT_PERSONS,
  MAX_XLSX_THREADED_COMMENTS_PER_SHEET as MAX_THREADED_COMMENTS_PER_SHEET,
  MAX_XLSX_THREADED_COMMENT_TEXT_LENGTH as MAX_THREADED_COMMENT_TEXT_LENGTH,
  normalizeXlsxTimestamp as normalizeThreadedCommentTimestamp,
  normalizeXlsxUuid as normalizeThreadedCommentUuid,
} from "./spreadsheet-primitives";
import {
  type XmlElementNode,
  type XmlStartElementToken,
  type XmlWriteAttribute,
  type XmlWriteNode,
} from "@msheet/ooxml";
import type {
  XlsxCoreCommentPersonRecord,
  XlsxCoreThreadedCommentMentionRecord,
  XlsxCoreThreadedCommentRecord,
} from "./xlsx-core-records";
import {
  XlsxWorkbookFormatError,
  type XlsxCompatibilityWarningCode,
} from "./xlsx-workbook";

export const THREADED_COMMENTS_NAMESPACE =
  "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";

const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
}

interface MutableThreadedComment {
  row: number;
  col: number;
  id: string;
  parentId?: string;
  personId: string;
  createdAt: string;
  done?: boolean;
  text: string;
  textSeen: boolean;
  mentionsSeen: boolean;
  mentions: XlsxCoreThreadedCommentMentionRecord[];
}

export interface SpreadsheetMlThreadedCommentWarningSink {
  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void;
}

function invalidFile(message: string): never {
  throw new XlsxWorkbookFormatError("invalid-file", message);
}

function isThreadedCommentNamespace(namespaceUri: string | null): boolean {
  return namespaceUri === THREADED_COMMENTS_NAMESPACE;
}

function isParent(frame: ElementFrame | undefined, localName: string): boolean {
  return frame?.localName === localName && isThreadedCommentNamespace(frame.namespaceUri);
}

function attribute(token: XmlStartElementToken, localName: string): string | undefined {
  return token.attributes.find((candidate) => (
    candidate.name.localName === localName && candidate.name.namespaceUri === null
  ))?.value;
}

function requiredStringAttribute(token: XmlStartElementToken, localName: string, label: string): string {
  const value = attribute(token, localName)?.trim();
  if (!value) invalidFile(`${label} is missing.`);
  return value;
}

function parseUuid(value: string | undefined, label: string): string {
  const normalized = normalizeThreadedCommentUuid(value);
  if (!normalized) invalidFile(`${label} must be a GUID.`);
  return normalized;
}

function parseTimestamp(value: string | undefined): string {
  const normalized = normalizeThreadedCommentTimestamp(value);
  if (!normalized) invalidFile("A threaded-comment timestamp must be a valid ISO-8601 date-time.");
  return normalized;
}

function parseBoolean(value: string | undefined): boolean | undefined {
  if (value === undefined) return undefined;
  if (value === "1" || value === "true") return true;
  if (value === "0" || value === "false") return false;
  return invalidFile(`A threaded-comment boolean is invalid: ${JSON.stringify(value)}.`);
}

function parseUnsignedInteger(value: string | undefined, label: string): number {
  if (value === undefined || !/^[0-9]+$/.test(value)) {
    invalidFile(`${label} must be an unsigned integer.`);
  }
  const parsed = Number(value);
  if (!Number.isSafeInteger(parsed)) invalidFile(`${label} is outside the supported range.`);
  return parsed;
}

function parseCellReference(reference: string): { row: number; col: number } {
  if (!/^\$?[A-Z]{1,3}\$?[1-9]\d*$/i.test(reference)) {
    invalidFile(`A threaded-comment reference is invalid: ${JSON.stringify(reference)}.`);
  }
  const coord = labelToCoord(reference.replace(/\$/g, ""));
  if (
    !coord
    || coord.row < 0
    || coord.col < 0
    || coord.row >= MAX_XLSX_ROWS
    || coord.col >= MAX_XLSX_COLUMNS
  ) invalidFile(`A threaded-comment reference is invalid: ${JSON.stringify(reference)}.`);
  return coord;
}

function cellReference(row: number, col: number): string {
  if (
    !Number.isInteger(row)
    || !Number.isInteger(col)
    || row < 0
    || col < 0
    || row >= MAX_XLSX_ROWS
    || col >= MAX_XLSX_COLUMNS
  ) invalidFile("A threaded comment has an invalid cell coordinate.");
  return `${colToLetter(col)}${row + 1}`;
}

function validatePersons(
  persons: readonly XlsxCoreCommentPersonRecord[],
): Map<string, XlsxCoreCommentPersonRecord> {
  if (persons.length > MAX_THREADED_COMMENT_PERSONS) {
    throw new XlsxWorkbookFormatError("file-too-large", "A workbook contains too many comment participants.");
  }
  const byId = new Map<string, XlsxCoreCommentPersonRecord>();
  for (const person of persons) {
    const id = normalizeThreadedCommentUuid(person.id);
    if (!id || id !== person.id || byId.has(id)) {
      invalidFile("Comment participant IDs must be unique canonical UUIDs.");
    }
    if (!person.displayName || person.displayName.trim() !== person.displayName) {
      invalidFile("A comment participant has an invalid display name.");
    }
    if (
      (person.userId !== undefined && (!person.userId || person.userId.trim() !== person.userId))
      || (person.providerId !== undefined && (!person.providerId || person.providerId.trim() !== person.providerId))
    ) invalidFile("A comment participant has invalid identity metadata.");
    byId.set(id, person);
  }
  return byId;
}

export function validateThreadedCommentRecords(
  records: readonly XlsxCoreThreadedCommentRecord[],
  persons: readonly XlsxCoreCommentPersonRecord[],
): void {
  if (records.length === 0) invalidFile("A threaded-comments part must contain at least one comment.");
  if (records.length > MAX_THREADED_COMMENTS_PER_SHEET) {
    throw new XlsxWorkbookFormatError("file-too-large", "A worksheet contains too many threaded comments.");
  }
  const personsById = validatePersons(persons);
  const commentCellById = new Map<string, string>();
  const rootCountByCell = new Map<string, number>();
  const mentionIds = new Set<string>();
  for (const record of records) {
    cellReference(record.row, record.col);
    const cell = `${record.row},${record.col}`;
    const id = normalizeThreadedCommentUuid(record.id);
    const personId = normalizeThreadedCommentUuid(record.personId);
    const parentId = record.parentId === undefined
      ? undefined
      : normalizeThreadedCommentUuid(record.parentId);
    if (!id || id !== record.id || commentCellById.has(id)) {
      invalidFile("Threaded-comment IDs must be unique canonical UUIDs.");
    }
    if (!personId || personId !== record.personId || !personsById.has(personId)) {
      invalidFile("A threaded comment references a missing participant.");
    }
    if (
      record.parentId !== undefined
      && (!parentId || parentId !== record.parentId || commentCellById.get(parentId) !== cell)
    ) invalidFile("A threaded-comment reply references a missing parent in another thread.");
    if (!parentId) rootCountByCell.set(cell, (rootCountByCell.get(cell) ?? 0) + 1);
    if (
      normalizeThreadedCommentTimestamp(record.createdAt) !== record.createdAt
      || typeof record.text !== "string"
      || record.text.length > MAX_THREADED_COMMENT_TEXT_LENGTH
      || (record.done !== undefined && typeof record.done !== "boolean")
    ) invalidFile("A threaded comment contains invalid text, timestamp, or resolved state.");
    if ((record.mentions?.length ?? 0) > MAX_THREADED_COMMENT_MENTIONS) {
      throw new XlsxWorkbookFormatError("file-too-large", "A threaded comment contains too many mentions.");
    }
    for (const mention of record.mentions ?? []) {
      const mentionId = normalizeThreadedCommentUuid(mention.id);
      const mentionPersonId = normalizeThreadedCommentUuid(mention.personId);
      if (
        !mentionId
        || mentionId !== mention.id
        || mentionIds.has(mentionId)
        || !mentionPersonId
        || mentionPersonId !== mention.personId
        || !personsById.has(mentionPersonId)
        || !Number.isInteger(mention.startIndex)
        || !Number.isInteger(mention.length)
        || mention.startIndex < 0
        || mention.length < 1
        || mention.startIndex + mention.length > record.text.length
      ) invalidFile("A threaded-comment mention is invalid.");
      mentionIds.add(mentionId);
    }
    commentCellById.set(id, cell);
  }
  if ([...rootCountByCell.values()].some((count) => count !== 1)) {
    invalidFile("Every cell comment thread must contain exactly one root comment.");
  }
}

export function parseSpreadsheetMlCommentPersons(
  bytes: Uint8Array,
  warnings: SpreadsheetMlThreadedCommentWarningSink,
): XlsxCoreCommentPersonRecord[] {
  const persons: XlsxCoreCommentPersonRecord[] = [];
  const seenIds = new Set<string>();
  const stack: ElementFrame[] = [];
  let rootSeen = false;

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
        || token.name.localName !== "personList"
        || !isThreadedCommentNamespace(token.name.namespaceUri)
      ) invalidFile("The workbook comment-person part has an invalid root element.");
      rootSeen = true;
    } else if (isThreadedCommentNamespace(token.name.namespaceUri)) {
      if (token.name.localName === "person" && isParent(parent, "personList")) {
        const id = parseUuid(attribute(token, "id"), "A comment participant ID");
        const displayName = requiredStringAttribute(token, "displayName", "A comment participant display name");
        if (seenIds.has(id)) invalidFile("The workbook contains duplicate comment participant IDs.");
        seenIds.add(id);
        const userId = attribute(token, "userId")?.trim();
        const providerId = attribute(token, "providerId")?.trim();
        if (attribute(token, "userId") !== undefined && !userId) {
          invalidFile("A comment participant has an empty user ID.");
        }
        if (attribute(token, "providerId") !== undefined && !providerId) {
          invalidFile("A comment participant has an empty provider ID.");
        }
        persons.push({
          id,
          displayName,
          ...(userId ? { userId } : {}),
          ...(providerId ? { providerId } : {}),
        });
        if (persons.length > MAX_THREADED_COMMENT_PERSONS) {
          throw new XlsxWorkbookFormatError("file-too-large", "A workbook contains too many comment participants.");
        }
      } else if (token.name.localName === "extLst") {
        warnings.add("notes", "Extended comment-participant metadata was not retained.");
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }
  if (!rootSeen) invalidFile("The workbook comment-person part is empty.");
  return persons;
}

export function parseSpreadsheetMlThreadedComments(
  bytes: Uint8Array,
  persons: readonly XlsxCoreCommentPersonRecord[],
  warnings: SpreadsheetMlThreadedCommentWarningSink,
  sheetName: string,
): XlsxCoreThreadedCommentRecord[] {
  const records: XlsxCoreThreadedCommentRecord[] = [];
  const stack: ElementFrame[] = [];
  let rootSeen = false;
  let current: MutableThreadedComment | null = null;
  let captureText = false;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (captureText && current) current.text += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (isParent(ended, "text")) captureText = false;
      if (isParent(ended, "threadedComment")) {
        if (!current || !current.textSeen) invalidFile("A threaded comment is missing its text.");
        records.push({
          row: current.row,
          col: current.col,
          id: current.id,
          ...(current.parentId ? { parentId: current.parentId } : {}),
          personId: current.personId,
          createdAt: current.createdAt,
          text: current.text,
          ...(current.done !== undefined ? { done: current.done } : {}),
          ...(current.mentions.length > 0 ? { mentions: current.mentions } : {}),
        });
        current = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "ThreadedComments"
        || !isThreadedCommentNamespace(token.name.namespaceUri)
      ) invalidFile("A worksheet threaded-comments part has an invalid root element.");
      rootSeen = true;
    } else if (isThreadedCommentNamespace(token.name.namespaceUri)) {
      if (token.name.localName === "threadedComment" && isParent(parent, "ThreadedComments")) {
        if (current) invalidFile("Threaded comments cannot be nested.");
        const coord = parseCellReference(requiredStringAttribute(token, "ref", "A threaded-comment reference"));
        const parentText = attribute(token, "parentId");
        current = {
          row: coord.row,
          col: coord.col,
          id: parseUuid(attribute(token, "id"), "A threaded-comment ID"),
          ...(parentText !== undefined
            ? { parentId: parseUuid(parentText, "A threaded-comment parent ID") }
            : {}),
          personId: parseUuid(attribute(token, "personId"), "A threaded-comment participant ID"),
          createdAt: parseTimestamp(attribute(token, "dT")),
          ...(attribute(token, "done") !== undefined
            ? { done: parseBoolean(attribute(token, "done"))! }
            : {}),
          text: "",
          textSeen: false,
          mentionsSeen: false,
          mentions: [],
        };
      } else if (token.name.localName === "text" && isParent(parent, "threadedComment")) {
        if (!current || current.textSeen) invalidFile("A threaded comment contains duplicate text elements.");
        current.textSeen = true;
        captureText = true;
      } else if (token.name.localName === "mentions" && isParent(parent, "threadedComment")) {
        if (!current || current.mentionsSeen) invalidFile("A threaded comment contains duplicate mention collections.");
        current.mentionsSeen = true;
      } else if (token.name.localName === "mention" && isParent(parent, "mentions")) {
        if (!current) invalidFile("A threaded-comment mention is outside a comment.");
        current.mentions.push({
          id: parseUuid(attribute(token, "mentionId"), "A threaded-comment mention ID"),
          personId: parseUuid(attribute(token, "mentionpersonId"), "A mentioned participant ID"),
          startIndex: parseUnsignedInteger(attribute(token, "startIndex"), "A mention start index"),
          length: parseUnsignedInteger(attribute(token, "length"), "A mention length"),
        });
        if (current.mentions.length > MAX_THREADED_COMMENT_MENTIONS) {
          throw new XlsxWorkbookFormatError("file-too-large", "A threaded comment contains too many mentions.");
        }
      } else if (token.name.localName === "extLst") {
        warnings.add("notes", "Extended threaded-comment metadata was not retained.", sheetName);
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }
  if (!rootSeen) invalidFile("A worksheet threaded-comments part is empty.");
  if (current) invalidFile("A worksheet threaded-comments part ended unexpectedly.");
  validateThreadedCommentRecords(records, persons);
  return records;
}

function threadedElement(
  localName: string,
  attributes: readonly XmlWriteAttribute[] = [],
  children: readonly XmlWriteNode[] = [],
): XmlElementNode {
  return {
    type: "element",
    name: { localName, namespaceUri: THREADED_COMMENTS_NAMESPACE },
    ...(attributes.length > 0 ? { attributes } : {}),
    ...(children.length > 0 ? { children } : {}),
  };
}

function plainAttribute(localName: string, value: string): XmlWriteAttribute {
  return { name: { localName }, value };
}

function writeUuid(value: string): string {
  const normalized = normalizeThreadedCommentUuid(value);
  if (!normalized || normalized !== value) invalidFile("A comment identifier is not a canonical UUID.");
  return `{${normalized.toUpperCase()}}`;
}

export function writeSpreadsheetMlCommentPersons(
  persons: readonly XlsxCoreCommentPersonRecord[],
): Uint8Array {
  validatePersons(persons);
  return writeXml(threadedElement("personList", [], persons.map((person) => (
    threadedElement("person", [
      plainAttribute("displayName", person.displayName),
      plainAttribute("id", writeUuid(person.id)),
      ...(person.userId ? [plainAttribute("userId", person.userId)] : []),
      ...(person.providerId ? [plainAttribute("providerId", person.providerId)] : []),
    ])
  ))));
}

export function writeSpreadsheetMlThreadedComments(
  records: readonly XlsxCoreThreadedCommentRecord[],
  persons: readonly XlsxCoreCommentPersonRecord[],
): Uint8Array {
  validateThreadedCommentRecords(records, persons);
  return writeXml(threadedElement("ThreadedComments", [], records.map((record) => (
    threadedElement("threadedComment", [
      plainAttribute("ref", cellReference(record.row, record.col)),
      plainAttribute("dT", record.createdAt),
      plainAttribute("personId", writeUuid(record.personId)),
      plainAttribute("id", writeUuid(record.id)),
      ...(record.parentId ? [plainAttribute("parentId", writeUuid(record.parentId))] : []),
      ...(record.done !== undefined ? [plainAttribute("done", record.done ? "1" : "0")] : []),
    ], [
      threadedElement("text", [], [{ type: "text", value: record.text }]),
      ...(record.mentions?.length
        ? [threadedElement("mentions", [], record.mentions.map((mention) => (
            threadedElement("mention", [
              plainAttribute("mentionpersonId", writeUuid(mention.personId)),
              plainAttribute("mentionId", writeUuid(mention.id)),
              plainAttribute("startIndex", String(mention.startIndex)),
              plainAttribute("length", String(mention.length)),
            ])
          )))]
        : []),
    ])
  ))));
}
