import { describe, expect, it } from "vitest";
import {
  createOoxmlPackage,
  OoxmlArchiveError,
  readOoxmlArchive,
  resolveOoxmlLimits,
  writeOoxmlArchive,
} from "../index";

interface RawZipEntry {
  name: string;
  flags?: number;
  compressionMethod?: number;
  compressedSize?: number;
  uncompressedSize?: number;
}

function concatBytes(chunks: readonly Uint8Array[]): Uint8Array {
  const output = new Uint8Array(
    chunks.reduce((total, chunk) => total + chunk.byteLength, 0),
  );
  let offset = 0;
  for (const chunk of chunks) {
    output.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return output;
}

function createRawZip(entries: readonly RawZipEntry[]): Uint8Array {
  const encoder = new TextEncoder();
  const localRecords: Uint8Array[] = [];
  const centralRecords: Uint8Array[] = [];
  let localOffset = 0;

  for (const entry of entries) {
    const name = encoder.encode(entry.name);
    const flags = entry.flags ?? 0;
    const method = entry.compressionMethod ?? 0;
    const compressedSize = entry.compressedSize ?? 0;
    const uncompressedSize = entry.uncompressedSize ?? 0;
    const local = new Uint8Array(30 + name.byteLength);
    const localView = new DataView(local.buffer);
    localView.setUint32(0, 0x04034b50, true);
    localView.setUint16(4, 20, true);
    localView.setUint16(6, flags, true);
    localView.setUint16(8, method, true);
    localView.setUint32(18, compressedSize, true);
    localView.setUint32(22, uncompressedSize, true);
    localView.setUint16(26, name.byteLength, true);
    local.set(name, 30);
    localRecords.push(local);

    const central = new Uint8Array(46 + name.byteLength);
    const centralView = new DataView(central.buffer);
    centralView.setUint32(0, 0x02014b50, true);
    centralView.setUint16(4, 20, true);
    centralView.setUint16(6, 20, true);
    centralView.setUint16(8, flags, true);
    centralView.setUint16(10, method, true);
    centralView.setUint32(20, compressedSize, true);
    centralView.setUint32(24, uncompressedSize, true);
    centralView.setUint16(28, name.byteLength, true);
    centralView.setUint32(42, localOffset, true);
    central.set(name, 46);
    centralRecords.push(central);
    localOffset += local.byteLength + compressedSize;
  }

  const localBytes = concatBytes(localRecords);
  const centralBytes = concatBytes(centralRecords);
  const end = new Uint8Array(22);
  const endView = new DataView(end.buffer);
  endView.setUint32(0, 0x06054b50, true);
  endView.setUint16(8, entries.length, true);
  endView.setUint16(10, entries.length, true);
  endView.setUint32(12, centralBytes.byteLength, true);
  endView.setUint32(16, localBytes.byteLength, true);
  return concatBytes([localBytes, centralBytes, end]);
}

function signatureOffsets(bytes: Uint8Array, signature: number): number[] {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const offsets: number[] = [];
  for (let offset = 0; offset <= bytes.byteLength - 4; offset += 1) {
    if (view.getUint32(offset, true) === signature) offsets.push(offset);
  }
  return offsets;
}

function forgeDeclaredSizes(
  archive: Uint8Array,
  sizes: readonly number[],
): Uint8Array {
  const forged = Uint8Array.from(archive);
  const view = new DataView(forged.buffer);
  const localOffsets = signatureOffsets(forged, 0x04034b50);
  const centralOffsets = signatureOffsets(forged, 0x02014b50);
  expect(localOffsets).toHaveLength(sizes.length);
  expect(centralOffsets).toHaveLength(sizes.length);
  sizes.forEach((size, index) => {
    view.setUint32((localOffsets[index] ?? 0) + 22, size, true);
    view.setUint32((centralOffsets[index] ?? 0) + 24, size, true);
  });
  return forged;
}

function corruptDeclaredCrc32(archive: Uint8Array): Uint8Array {
  const corrupted = Uint8Array.from(archive);
  const view = new DataView(corrupted.buffer);
  const localOffset = signatureOffsets(corrupted, 0x04034b50)[0] ?? 0;
  const centralOffset = signatureOffsets(corrupted, 0x02014b50)[0] ?? 0;
  const corruptedCrc = (view.getUint32(centralOffset + 16, true) ^ 0xffffffff) >>> 0;
  view.setUint32(localOffset + 14, corruptedCrc, true);
  view.setUint32(centralOffset + 16, corruptedCrc, true);
  return corrupted;
}

describe("OOXML archive transport", () => {
  it("round-trips part bytes in stable name order", async () => {
    const first = createOoxmlPackage([
      ["xl/workbook.xml", new TextEncoder().encode("<workbook/>")],
      ["[Content_Types].xml", new TextEncoder().encode("<Types/>")],
      ["_rels/.rels", Uint8Array.from([1, 2, 3])],
    ]);
    const second = createOoxmlPackage([...first.parts].reverse());

    const firstBytes = await writeOoxmlArchive(first);
    const secondBytes = await writeOoxmlArchive(second);
    const restored = await readOoxmlArchive(firstBytes);

    expect(secondBytes).toEqual(firstBytes);
    expect([...restored.parts.keys()]).toEqual([
      "[Content_Types].xml",
      "_rels/.rels",
      "xl/workbook.xml",
    ]);
    expect(new TextDecoder().decode(restored.parts.get("xl/workbook.xml")))
      .toBe("<workbook/>");
    expect(restored.parts.get("_rels/.rels")).toEqual(Uint8Array.from([1, 2, 3]));
  });

  it("copies caller-owned bytes when creating a package", () => {
    const bytes = Uint8Array.from([1, 2, 3]);
    const pkg = createOoxmlPackage([["xl/workbook.xml", bytes]]);
    bytes[0] = 9;
    expect(pkg.parts.get("xl/workbook.xml")).toEqual(Uint8Array.from([1, 2, 3]));
  });

  it("snapshots caller-owned archive and part bytes before asynchronous work", async () => {
    const sourcePart = Uint8Array.from([1, 2, 3]);
    const pendingWrite = writeOoxmlArchive({
      parts: new Map([["xl/workbook.xml", sourcePart]]),
    });
    sourcePart.fill(9);
    const archive = await pendingWrite;

    const pendingRead = readOoxmlArchive(archive);
    archive.fill(0);
    const restored = await pendingRead;

    expect(restored.parts.get("xl/workbook.xml"))
      .toEqual(Uint8Array.from([1, 2, 3]));
  });

  it("rejects malformed archives with typed errors", async () => {
    await expect(readOoxmlArchive(new Uint8Array())).rejects.toMatchObject({
      code: "invalid-archive",
    });
    await expect(readOoxmlArchive(new TextEncoder().encode("not a zip"))).rejects
      .toBeInstanceOf(OoxmlArchiveError);
  });

  it.each([
    "../xl/workbook.xml",
    "/xl/workbook.xml",
    "xl\\workbook.xml",
    "xl//workbook.xml",
    "xl/%2e%2e/workbook.xml",
    "C:/xl/workbook.xml",
  ])("rejects unsafe ZIP entry name %s", async (name) => {
    await expect(readOoxmlArchive(createRawZip([{ name }]))).rejects.toMatchObject({
      code: "unsafe-part-name",
      partName: name,
    });
  });

  it("rejects exact and case-folded duplicate part names", async () => {
    await expect(readOoxmlArchive(createRawZip([
      { name: "xl/workbook.xml" },
      { name: "xl/workbook.xml" },
    ]))).rejects.toMatchObject({ code: "duplicate-part" });

    await expect(readOoxmlArchive(createRawZip([
      { name: "xl/workbook.xml" },
      { name: "xl/Workbook.xml" },
    ]))).rejects.toMatchObject({ code: "duplicate-part" });
  });

  it("rejects encrypted entries and unsupported compression before expansion", async () => {
    await expect(readOoxmlArchive(createRawZip([{
      name: "xl/workbook.xml",
      flags: 1,
    }]))).rejects.toMatchObject({ code: "encrypted-entry" });

    await expect(readOoxmlArchive(createRawZip([{
      name: "xl/workbook.xml",
      compressionMethod: 99,
    }]))).rejects.toMatchObject({ code: "unsupported-archive" });
  });

  it("rejects multi-disk and ZIP64 archives before expansion", async () => {
    const multiDisk = createRawZip([{ name: "xl/workbook.xml" }]);
    new DataView(multiDisk.buffer).setUint16(multiDisk.byteLength - 18, 1, true);
    await expect(readOoxmlArchive(multiDisk)).rejects.toMatchObject({
      code: "unsupported-archive",
      message: expect.stringContaining("Multi-disk"),
    });

    const zip64 = createRawZip([{ name: "xl/workbook.xml" }]);
    const zip64View = new DataView(zip64.buffer);
    zip64View.setUint16(zip64.byteLength - 14, 0xffff, true);
    zip64View.setUint16(zip64.byteLength - 12, 0xffff, true);
    await expect(readOoxmlArchive(zip64)).rejects.toMatchObject({
      code: "unsupported-archive",
      message: expect.stringContaining("ZIP64"),
    });
  });

  it("enforces compressed, expanded, part, and entry-count limits", async () => {
    const pkg = createOoxmlPackage([
      ["xl/workbook.xml", Uint8Array.from([1, 2, 3])],
      ["xl/styles.xml", Uint8Array.from([4, 5, 6])],
    ]);
    const archive = await writeOoxmlArchive(pkg);

    await expect(readOoxmlArchive(archive, {
      maxCompressedBytes: archive.byteLength - 1,
    })).rejects.toMatchObject({ code: "file-too-large" });
    await expect(readOoxmlArchive(archive, {
      maxUncompressedBytes: 5,
    })).rejects.toMatchObject({ code: "file-too-large" });
    await expect(readOoxmlArchive(archive, {
      maxPartBytes: 2,
    })).rejects.toMatchObject({ code: "file-too-large" });
    await expect(readOoxmlArchive(archive, {
      maxEntries: 1,
    })).rejects.toMatchObject({ code: "too-many-entries" });
    await expect(writeOoxmlArchive(pkg, {
      maxPartBytes: 2,
    })).rejects.toMatchObject({ code: "file-too-large" });
  });

  it("checks the compressed limit before cloning caller bytes", async () => {
    const oversized = Uint8Array.from([1, 2]);
    Object.defineProperty(oversized, Symbol.iterator, {
      value: () => {
        throw new Error("archive bytes were cloned");
      },
    });

    await expect(readOoxmlArchive(oversized, { maxCompressedBytes: 1 }))
      .rejects.toMatchObject({ code: "file-too-large" });
  });

  it("bounds expansion even when ZIP headers forge a small expanded size", async () => {
    const archive = await writeOoxmlArchive(createOoxmlPackage([
      ["xl/workbook.xml", new Uint8Array(1024 * 1024)],
    ]));
    const forged = forgeDeclaredSizes(archive, [64]);

    await expect(readOoxmlArchive(forged, { maxPartBytes: 64 })).rejects.toMatchObject({
      code: "file-too-large",
      partName: "xl/workbook.xml",
    });
  });

  it("enforces the actual aggregate expansion limit against forged headers", async () => {
    const archive = await writeOoxmlArchive(createOoxmlPackage([
      ["xl/styles.xml", new Uint8Array(80)],
      ["xl/workbook.xml", new Uint8Array(80)],
    ]));
    const forged = forgeDeclaredSizes(archive, [80, 48]);

    await expect(readOoxmlArchive(forged, {
      maxPartBytes: 128,
      maxUncompressedBytes: 128,
    })).rejects.toMatchObject({
      code: "file-too-large",
      message: expect.stringContaining("expanded size limit"),
    });
  });

  it("validates CRC-32 while extracting each entry", async () => {
    const archive = await writeOoxmlArchive(createOoxmlPackage([
      ["xl/workbook.xml", new TextEncoder().encode("integrity")],
    ]));

    await expect(readOoxmlArchive(corruptDeclaredCrc32(archive))).rejects.toMatchObject({
      code: "invalid-archive",
      partName: "xl/workbook.xml",
      message: expect.stringContaining("CRC-32"),
    });
  });

  it("rejects invalid limit configuration", () => {
    expect(() => resolveOoxmlLimits({ maxEntries: 0 })).toThrow(RangeError);
    expect(() => resolveOoxmlLimits({ maxPartBytes: Number.NaN })).toThrow(RangeError);
  });
});
