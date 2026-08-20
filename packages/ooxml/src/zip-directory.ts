import {
  OoxmlArchiveError,
  type ResolvedOoxmlLimits,
} from "./archive-types";
import { decodeText } from "./text-encoding";

const END_OF_CENTRAL_DIRECTORY_SIGNATURE = 0x06054b50;
const CENTRAL_DIRECTORY_ENTRY_SIGNATURE = 0x02014b50;
const LOCAL_FILE_HEADER_SIGNATURE = 0x04034b50;
const DATA_DESCRIPTOR_SIGNATURE = 0x08074b50;
const MIN_END_OF_CENTRAL_DIRECTORY_BYTES = 22;
const MIN_LOCAL_FILE_HEADER_BYTES = 30;
const DATA_DESCRIPTOR_BYTES = 12;
const SIGNED_DATA_DESCRIPTOR_BYTES = 16;
const MAX_ZIP_COMMENT_BYTES = 0xffff;
const ZIP64_U16_SENTINEL = 0xffff;
const ZIP64_U32_SENTINEL = 0xffffffff;
const UTF8_FILENAME_FLAG = 0x0800;
const ENCRYPTED_ENTRY_FLAG = 0x0001;
const DATA_DESCRIPTOR_FLAG = 0x0008;
const STORED_COMPRESSION = 0;
const DEFLATE_COMPRESSION = 8;

export interface ZipDirectoryEntry {
  name: string;
  crc32: number;
  compressedSize: number;
  uncompressedSize: number;
  compressionMethod: number;
  flags: number;
  dataOffset: number;
  isDirectory: boolean;
}

function invalidArchive(message: string): never {
  throw new OoxmlArchiveError("invalid-archive", message);
}

function findEndOfCentralDirectory(view: DataView): number {
  const start = Math.max(
    0,
    view.byteLength - MIN_END_OF_CENTRAL_DIRECTORY_BYTES - MAX_ZIP_COMMENT_BYTES,
  );

  for (
    let offset = view.byteLength - MIN_END_OF_CENTRAL_DIRECTORY_BYTES;
    offset >= start;
    offset -= 1
  ) {
    if (view.getUint32(offset, true) !== END_OF_CENTRAL_DIRECTORY_SIGNATURE) {
      continue;
    }
    const commentLength = view.getUint16(offset + 20, true);
    if (offset + MIN_END_OF_CENTRAL_DIRECTORY_BYTES + commentLength === view.byteLength) {
      return offset;
    }
  }

  return invalidArchive("The ZIP end-of-central-directory record is missing.");
}

function decodeEntryName(bytes: Uint8Array, flags: number): string {
  if (bytes.every((value) => value <= 0x7f)) {
    return String.fromCharCode(...bytes);
  }
  if ((flags & UTF8_FILENAME_FLAG) === 0) {
    throw new OoxmlArchiveError(
      "unsupported-archive",
      "OOXML ZIP entry names must be ASCII or explicitly UTF-8 encoded.",
    );
  }

  try {
    return decodeText(bytes, "utf-8", { fatal: true });
  } catch {
    return invalidArchive("A ZIP entry contains an invalid UTF-8 name.");
  }
}

function decodedSegmentIsUnsafe(segment: string): boolean {
  let decoded: string;
  try {
    decoded = decodeURIComponent(segment);
  } catch {
    return true;
  }
  return decoded === "."
    || decoded === ".."
    || decoded.includes("/")
    || decoded.includes("\\")
    || decoded.includes("\0");
}

export function assertSafePartName(
  name: string,
  options: { allowDirectory?: boolean } = {},
): void {
  const isDirectory = name.endsWith("/");
  const path = isDirectory ? name.slice(0, -1) : name;
  const segments = path.split("/");
  const unsafe = name.length === 0
    || (isDirectory && !options.allowDirectory)
    || path.length === 0
    || name.startsWith("/")
    || name.includes("\\")
    || name.includes("\0")
    || /[\u0000-\u001f]/.test(name)
    || /^[A-Za-z]:/.test(path)
    || segments.some((segment) => segment.length === 0 || decodedSegmentIsUnsafe(segment));

  if (unsafe) {
    throw new OoxmlArchiveError(
      "unsafe-part-name",
      `The ZIP entry name is unsafe: ${JSON.stringify(name)}.`,
      name,
    );
  }
}

function assertUniqueEntryName(
  name: string,
  exactNames: Set<string>,
  foldedNames: Map<string, string>,
): void {
  const folded = name.normalize("NFC").toLowerCase();
  const existing = foldedNames.get(folded);
  if (exactNames.has(name) || existing !== undefined) {
    throw new OoxmlArchiveError(
      "duplicate-part",
      `The ZIP archive contains duplicate part names: ${JSON.stringify(existing ?? name)} and ${JSON.stringify(name)}.`,
      name,
    );
  }
  exactNames.add(name);
  foldedNames.set(folded, name);
}

function inspectDataDescriptor(
  view: DataView,
  offset: number,
  limit: number,
  entry: ZipDirectoryEntry,
): number {
  const signedDescriptorFits = SIGNED_DATA_DESCRIPTOR_BYTES <= limit - offset;
  if (
    signedDescriptorFits
    && view.getUint32(offset, true) === DATA_DESCRIPTOR_SIGNATURE
    && view.getUint32(offset + 4, true) === entry.crc32
    && view.getUint32(offset + 8, true) === entry.compressedSize
    && view.getUint32(offset + 12, true) === entry.uncompressedSize
  ) {
    return offset + SIGNED_DATA_DESCRIPTOR_BYTES;
  }

  const descriptorFits = DATA_DESCRIPTOR_BYTES <= limit - offset;
  if (
    descriptorFits
    && view.getUint32(offset, true) === entry.crc32
    && view.getUint32(offset + 4, true) === entry.compressedSize
    && view.getUint32(offset + 8, true) === entry.uncompressedSize
  ) {
    return offset + DATA_DESCRIPTOR_BYTES;
  }

  return invalidArchive(
    `The ZIP data descriptor is missing or inconsistent for ${JSON.stringify(entry.name)}.`,
  );
}

export function inspectZipCentralDirectory(
  bytes: Uint8Array,
  limits: ResolvedOoxmlLimits,
): ZipDirectoryEntry[] {
  if (bytes.byteLength === 0) {
    return invalidArchive("The OOXML archive is empty.");
  }
  if (bytes.byteLength > limits.maxCompressedBytes) {
    throw new OoxmlArchiveError(
      "file-too-large",
      "The OOXML archive exceeds the compressed size limit.",
    );
  }

  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const endOffset = findEndOfCentralDirectory(view);
  const diskNumber = view.getUint16(endOffset + 4, true);
  const centralDirectoryDisk = view.getUint16(endOffset + 6, true);
  const entriesOnDisk = view.getUint16(endOffset + 8, true);
  const entryCount = view.getUint16(endOffset + 10, true);
  const centralDirectorySize = view.getUint32(endOffset + 12, true);
  const centralDirectoryOffset = view.getUint32(endOffset + 16, true);

  if (diskNumber !== 0 || centralDirectoryDisk !== 0 || entriesOnDisk !== entryCount) {
    throw new OoxmlArchiveError(
      "unsupported-archive",
      "Multi-disk ZIP archives are not supported.",
    );
  }
  if (
    entryCount === ZIP64_U16_SENTINEL
    || centralDirectorySize === ZIP64_U32_SENTINEL
    || centralDirectoryOffset === ZIP64_U32_SENTINEL
  ) {
    throw new OoxmlArchiveError(
      "unsupported-archive",
      "ZIP64 archives are not supported by this archive adapter.",
    );
  }
  if (entryCount > limits.maxEntries) {
    throw new OoxmlArchiveError(
      "too-many-entries",
      "The OOXML archive exceeds the entry-count limit.",
    );
  }
  if (
    centralDirectoryOffset > endOffset
    || centralDirectorySize > endOffset - centralDirectoryOffset
  ) {
    return invalidArchive("The ZIP central directory points outside the archive.");
  }

  const centralDirectoryEnd = centralDirectoryOffset + centralDirectorySize;
  const entries: ZipDirectoryEntry[] = [];
  const exactNames = new Set<string>();
  const foldedNames = new Map<string, string>();
  let totalUncompressedBytes = 0;
  let cursor = centralDirectoryOffset;

  for (let index = 0; index < entryCount; index += 1) {
    if (cursor + 46 > centralDirectoryEnd) {
      return invalidArchive("A ZIP central-directory entry is truncated.");
    }
    if (view.getUint32(cursor, true) !== CENTRAL_DIRECTORY_ENTRY_SIGNATURE) {
      return invalidArchive("A ZIP central-directory entry has an invalid signature.");
    }

    const flags = view.getUint16(cursor + 8, true);
    const compressionMethod = view.getUint16(cursor + 10, true);
    const crc32 = view.getUint32(cursor + 16, true);
    const compressedSize = view.getUint32(cursor + 20, true);
    const uncompressedSize = view.getUint32(cursor + 24, true);
    const nameLength = view.getUint16(cursor + 28, true);
    const extraLength = view.getUint16(cursor + 30, true);
    const commentLength = view.getUint16(cursor + 32, true);
    const entryDisk = view.getUint16(cursor + 34, true);
    const localHeaderOffset = view.getUint32(cursor + 42, true);
    const recordLength = 46 + nameLength + extraLength + commentLength;

    if (nameLength === 0 || cursor + recordLength > centralDirectoryEnd) {
      return invalidArchive("A ZIP central-directory entry is malformed.");
    }
    if (
      compressedSize === ZIP64_U32_SENTINEL
      || uncompressedSize === ZIP64_U32_SENTINEL
      || entryDisk === ZIP64_U16_SENTINEL
    ) {
      throw new OoxmlArchiveError(
        "unsupported-archive",
        "ZIP64 entries are not supported by this archive adapter.",
      );
    }
    if (entryDisk !== 0) {
      throw new OoxmlArchiveError(
        "unsupported-archive",
        "Multi-disk ZIP entries are not supported.",
      );
    }

    const nameStart = cursor + 46;
    const name = decodeEntryName(
      bytes.subarray(nameStart, nameStart + nameLength),
      flags,
    );
    const isDirectory = name.endsWith("/");
    assertSafePartName(name, { allowDirectory: true });
    assertUniqueEntryName(name, exactNames, foldedNames);

    if ((flags & ENCRYPTED_ENTRY_FLAG) !== 0) {
      throw new OoxmlArchiveError(
        "encrypted-entry",
        `Encrypted ZIP entries are not supported: ${JSON.stringify(name)}.`,
        name,
      );
    }
    if (
      compressionMethod !== STORED_COMPRESSION
      && compressionMethod !== DEFLATE_COMPRESSION
    ) {
      throw new OoxmlArchiveError(
        "unsupported-archive",
        `ZIP compression method ${compressionMethod} is not supported.`,
        name,
      );
    }
    if (uncompressedSize > limits.maxPartBytes) {
      throw new OoxmlArchiveError(
        "file-too-large",
        `The OOXML part exceeds the per-part size limit: ${JSON.stringify(name)}.`,
        name,
      );
    }

    totalUncompressedBytes += uncompressedSize;
    if (totalUncompressedBytes > limits.maxUncompressedBytes) {
      throw new OoxmlArchiveError(
        "file-too-large",
        "The OOXML archive exceeds the expanded size limit.",
      );
    }

    entries.push({
      name,
      crc32,
      compressedSize,
      uncompressedSize,
      compressionMethod,
      flags,
      dataOffset: localHeaderOffset,
      isDirectory,
    });
    cursor += recordLength;
  }

  if (cursor !== centralDirectoryEnd) {
    return invalidArchive("The ZIP central-directory size does not match its entries.");
  }

  const occupiedRanges: Array<{ start: number; end: number; name: string }> = [];
  for (const entry of entries) {
    const localHeaderOffset = entry.dataOffset;
    if (
      localHeaderOffset > centralDirectoryOffset
      || MIN_LOCAL_FILE_HEADER_BYTES > centralDirectoryOffset - localHeaderOffset
      || view.getUint32(localHeaderOffset, true) !== LOCAL_FILE_HEADER_SIGNATURE
    ) {
      return invalidArchive(
        `The ZIP local header is missing or invalid for ${JSON.stringify(entry.name)}.`,
      );
    }

    const localFlags = view.getUint16(localHeaderOffset + 6, true);
    const localCompressionMethod = view.getUint16(localHeaderOffset + 8, true);
    const localCrc32 = view.getUint32(localHeaderOffset + 14, true);
    const localCompressedSize = view.getUint32(localHeaderOffset + 18, true);
    const localUncompressedSize = view.getUint32(localHeaderOffset + 22, true);
    const localNameLength = view.getUint16(localHeaderOffset + 26, true);
    const localExtraLength = view.getUint16(localHeaderOffset + 28, true);
    const localNameOffset = localHeaderOffset + MIN_LOCAL_FILE_HEADER_BYTES;
    const dataOffset = localNameOffset + localNameLength + localExtraLength;

    if (
      localNameLength === 0
      || dataOffset > centralDirectoryOffset
      || entry.compressedSize > centralDirectoryOffset - dataOffset
    ) {
      return invalidArchive(
        `The ZIP local record is malformed for ${JSON.stringify(entry.name)}.`,
      );
    }

    const localName = decodeEntryName(
      bytes.subarray(localNameOffset, localNameOffset + localNameLength),
      localFlags,
    );
    if (
      localName !== entry.name
      || localFlags !== entry.flags
      || localCompressionMethod !== entry.compressionMethod
    ) {
      return invalidArchive(
        `The ZIP local record does not match the central directory for ${JSON.stringify(entry.name)}.`,
      );
    }

    if ((entry.flags & DATA_DESCRIPTOR_FLAG) === 0) {
      if (
        localCrc32 !== entry.crc32
        || localCompressedSize !== entry.compressedSize
        || localUncompressedSize !== entry.uncompressedSize
      ) {
        return invalidArchive(
          `The ZIP local sizes or CRC do not match the central directory for ${JSON.stringify(entry.name)}.`,
        );
      }
    } else if (
      (localCrc32 !== 0 && localCrc32 !== entry.crc32)
      || (localCompressedSize !== 0 && localCompressedSize !== entry.compressedSize)
      || (localUncompressedSize !== 0 && localUncompressedSize !== entry.uncompressedSize)
    ) {
      return invalidArchive(
        `The ZIP local data-descriptor metadata is inconsistent for ${JSON.stringify(entry.name)}.`,
      );
    }

    const dataEnd = dataOffset + entry.compressedSize;
    const recordEnd = (entry.flags & DATA_DESCRIPTOR_FLAG) !== 0
      ? inspectDataDescriptor(view, dataEnd, centralDirectoryOffset, entry)
      : dataEnd;
    occupiedRanges.push({ start: localHeaderOffset, end: recordEnd, name: entry.name });
    entry.dataOffset = dataOffset;
  }

  occupiedRanges.sort((left, right) => left.start - right.start);
  for (let index = 1; index < occupiedRanges.length; index += 1) {
    const previous = occupiedRanges[index - 1];
    const current = occupiedRanges[index];
    if (previous && current && current.start < previous.end) {
      return invalidArchive(
        `ZIP local records overlap for ${JSON.stringify(previous.name)} and ${JSON.stringify(current.name)}.`,
      );
    }
  }

  return entries;
}
