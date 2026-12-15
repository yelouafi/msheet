import type JSZip from "jszip";
import {
  OoxmlArchiveError,
  resolveOoxmlLimits,
  type OoxmlLimits,
  type OoxmlPackage,
  type ResolvedOoxmlLimits,
} from "./archive-types";
import {
  assertSafePartName,
  inspectZipCentralDirectory,
} from "./zip-directory";
import { extractZipEntry } from "./zip-extraction";

const DETERMINISTIC_ZIP_DATE = new Date(1980, 0, 1, 0, 0, 0, 0);

function comparePartNames(left: string, right: string): number {
  return left < right ? -1 : left > right ? 1 : 0;
}

function asUint8Array(bytes: ArrayBuffer | Uint8Array): Uint8Array {
  return bytes instanceof Uint8Array
    ? bytes
    : new Uint8Array(bytes);
}

function cloneBytes(bytes: ArrayBuffer | Uint8Array): Uint8Array {
  return Uint8Array.from(asUint8Array(bytes));
}

function validatePartEntries(
  parts: Iterable<readonly [string, Uint8Array]>,
  limits?: ResolvedOoxmlLimits,
): Array<readonly [string, Uint8Array]> {
  const entries: Array<readonly [string, Uint8Array]> = [];
  const foldedNames = new Map<string, string>();
  let totalBytes = 0;

  for (const [name, bytes] of parts) {
    assertSafePartName(name);
    if (!(bytes instanceof Uint8Array)) {
      throw new TypeError(`OOXML part ${JSON.stringify(name)} must be a Uint8Array.`);
    }

    const folded = name.normalize("NFC").toLowerCase();
    const duplicate = foldedNames.get(folded);
    if (duplicate !== undefined) {
      throw new OoxmlArchiveError(
        "duplicate-part",
        `The package contains duplicate part names: ${JSON.stringify(duplicate)} and ${JSON.stringify(name)}.`,
        name,
      );
    }
    foldedNames.set(folded, name);

    if (limits) {
      if (bytes.byteLength > limits.maxPartBytes) {
        throw new OoxmlArchiveError(
          "file-too-large",
          `The OOXML part exceeds the per-part size limit: ${JSON.stringify(name)}.`,
          name,
        );
      }
      totalBytes += bytes.byteLength;
      if (totalBytes > limits.maxUncompressedBytes) {
        throw new OoxmlArchiveError(
          "file-too-large",
          "The OOXML package exceeds the expanded size limit.",
        );
      }
    }

    entries.push([name, bytes]);
  }

  if (limits && entries.length > limits.maxEntries) {
    throw new OoxmlArchiveError(
      "too-many-entries",
      "The OOXML package exceeds the entry-count limit.",
    );
  }

  return entries.sort(([left], [right]) => comparePartNames(left, right));
}

async function loadJsZip(): Promise<JSZip> {
  const module = await import("jszip");
  return new module.default();
}

export function createOoxmlPackage(
  parts: Iterable<readonly [string, ArrayBuffer | Uint8Array]> = [],
): OoxmlPackage {
  const clonedParts = new Map<string, Uint8Array>();
  const normalizedEntries = [...parts].map(([name, bytes]) => (
    [name, cloneBytes(bytes)] as const
  ));
  for (const [name, bytes] of validatePartEntries(normalizedEntries)) {
    clonedParts.set(name, bytes);
  }
  return { parts: clonedParts };
}

export async function readOoxmlArchive(
  input: ArrayBuffer | Uint8Array,
  limits?: OoxmlLimits,
  yieldControl?: () => Promise<void>,
): Promise<OoxmlPackage> {
  const resolvedLimits = resolveOoxmlLimits(limits);
  const sourceBytes = asUint8Array(input);
  if (sourceBytes.byteLength > resolvedLimits.maxCompressedBytes) {
    throw new OoxmlArchiveError(
      "file-too-large",
      "The OOXML archive exceeds the compressed size limit.",
    );
  }
  const bytes = Uint8Array.from(sourceBytes);
  const directory = inspectZipCentralDirectory(bytes, resolvedLimits);
  const parts = new Map<string, Uint8Array>();
  let totalBytes = 0;

  for (const entry of directory.sort(
    (left, right) => comparePartNames(left.name, right.name),
  )) {
    if (yieldControl) await yieldControl();
    const partBytes = extractZipEntry(bytes, entry, resolvedLimits, totalBytes);
    totalBytes += partBytes.byteLength;
    if (!entry.isDirectory) parts.set(entry.name, partBytes);
  }

  return { parts };
}

export async function writeOoxmlArchive(
  pkg: OoxmlPackage,
  limits?: OoxmlLimits,
): Promise<Uint8Array> {
  const resolvedLimits = resolveOoxmlLimits(limits);
  const entries = validatePartEntries(pkg.parts, resolvedLimits)
    .map(([name, bytes]) => [name, Uint8Array.from(bytes)] as const);
  const archive = await loadJsZip();

  for (const [name, bytes] of entries) {
    archive.file(name, bytes, {
      binary: true,
      createFolders: false,
      date: DETERMINISTIC_ZIP_DATE,
      compression: "DEFLATE",
      compressionOptions: { level: 6 },
    });
  }

  const output = await archive.generateAsync({
    type: "uint8array",
    platform: "DOS",
    streamFiles: false,
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
  if (output.byteLength > resolvedLimits.maxCompressedBytes) {
    throw new OoxmlArchiveError(
      "file-too-large",
      "The generated OOXML archive exceeds the compressed size limit.",
    );
  }

  inspectZipCentralDirectory(output, resolvedLimits);
  return output;
}
