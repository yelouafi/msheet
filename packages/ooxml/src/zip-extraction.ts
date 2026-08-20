/// <reference path="./pako.d.ts" />

import { Inflate } from "pako";
import { OoxmlArchiveError, type ResolvedOoxmlLimits } from "./archive-types";
import type { ZipDirectoryEntry } from "./zip-directory";

const STORED_COMPRESSION = 0;
const DEFLATE_COMPRESSION = 8;
const MAX_INFLATE_CHUNK_BYTES = 16 * 1024;

const CRC32_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let index = 0; index < table.length; index += 1) {
    let value = index;
    for (let bit = 0; bit < 8; bit += 1) {
      value = (value & 1) !== 0
        ? 0xedb88320 ^ (value >>> 1)
        : value >>> 1;
    }
    table[index] = value >>> 0;
  }
  return table;
})();

function updateCrc32(crc: number, bytes: Uint8Array): number {
  let value = crc;
  for (const byte of bytes) {
    value = (CRC32_TABLE[(value ^ byte) & 0xff] ?? 0) ^ (value >>> 8);
  }
  return value >>> 0;
}

function invalidPart(entry: ZipDirectoryEntry, message: string, cause?: unknown): never {
  throw new OoxmlArchiveError(
    "invalid-archive",
    `${message}: ${JSON.stringify(entry.name)}.`,
    entry.name,
    cause === undefined ? undefined : { cause },
  );
}

function expandedLimitError(
  entry: ZipDirectoryEntry,
  limits: ResolvedOoxmlLimits,
  totalBytes: number,
): OoxmlArchiveError {
  if (limits.maxPartBytes <= limits.maxUncompressedBytes - totalBytes) {
    return new OoxmlArchiveError(
      "file-too-large",
      `The OOXML part exceeds the per-part size limit: ${JSON.stringify(entry.name)}.`,
      entry.name,
    );
  }
  return new OoxmlArchiveError(
    "file-too-large",
    "The OOXML archive exceeds the expanded size limit.",
    entry.name,
  );
}

function verifyCrc32(entry: ZipDirectoryEntry, crc: number): void {
  const actual = (crc ^ 0xffffffff) >>> 0;
  if (actual !== entry.crc32) {
    invalidPart(entry, "The OOXML part failed its ZIP CRC-32 integrity check");
  }
}

function extractStoredEntry(
  compressed: Uint8Array,
  entry: ZipDirectoryEntry,
): Uint8Array {
  if (compressed.byteLength !== entry.uncompressedSize) {
    invalidPart(entry, "The OOXML part size does not match the ZIP directory");
  }
  verifyCrc32(entry, updateCrc32(0xffffffff, compressed));
  return Uint8Array.from(compressed);
}

function extractDeflatedEntry(
  compressed: Uint8Array,
  entry: ZipDirectoryEntry,
  hardLimit: number,
  limitError: OoxmlArchiveError,
): Uint8Array {
  const output = new Uint8Array(entry.uncompressedSize);
  const detectionLimit = Math.min(hardLimit, entry.uncompressedSize);
  const inflater = new Inflate({
    raw: true,
    chunkSize: Math.max(
      1,
      Math.min(MAX_INFLATE_CHUNK_BYTES, detectionLimit + 1),
    ),
  });
  let outputOffset = 0;
  let crc = 0xffffffff;
  const declaredSizeError = new OoxmlArchiveError(
    "invalid-archive",
    `The OOXML part size does not match the ZIP directory: ${JSON.stringify(entry.name)}.`,
    entry.name,
  );

  inflater.onData = (chunk) => {
    const nextOffset = outputOffset + chunk.byteLength;
    if (nextOffset > hardLimit) throw limitError;
    if (nextOffset > output.byteLength) throw declaredSizeError;
    output.set(chunk, outputOffset);
    outputOffset = nextOffset;
    crc = updateCrc32(crc, chunk);
  };

  let succeeded: boolean;
  try {
    succeeded = inflater.push(compressed, true);
  } catch (error) {
    if (error === limitError || error === declaredSizeError) throw error;
    return invalidPart(entry, "The OOXML part could not be expanded", error);
  }

  if (!succeeded || inflater.err !== 0 || !inflater.ended || inflater.strm.avail_in !== 0) {
    return invalidPart(
      entry,
      "The OOXML part contains an invalid or non-canonical DEFLATE stream",
      inflater.msg ? new Error(inflater.msg) : undefined,
    );
  }
  if (outputOffset !== entry.uncompressedSize) {
    return invalidPart(entry, "The OOXML part size does not match the ZIP directory");
  }
  verifyCrc32(entry, crc);
  return output;
}

export function extractZipEntry(
  archiveBytes: Uint8Array,
  entry: ZipDirectoryEntry,
  limits: ResolvedOoxmlLimits,
  totalBytes: number,
): Uint8Array {
  const remainingArchiveBytes = limits.maxUncompressedBytes - totalBytes;
  const hardLimit = Math.min(limits.maxPartBytes, remainingArchiveBytes);
  const limitError = expandedLimitError(entry, limits, totalBytes);
  const compressed = archiveBytes.subarray(
    entry.dataOffset,
    entry.dataOffset + entry.compressedSize,
  );

  if (entry.compressionMethod === STORED_COMPRESSION) {
    if (compressed.byteLength > hardLimit) throw limitError;
    return extractStoredEntry(compressed, entry);
  }
  if (entry.compressionMethod === DEFLATE_COMPRESSION) {
    return extractDeflatedEntry(compressed, entry, hardLimit, limitError);
  }
  return invalidPart(entry, `ZIP compression method ${entry.compressionMethod} is not supported`);
}
