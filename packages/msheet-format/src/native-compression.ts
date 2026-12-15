import {NativeWorkbookFormatError} from "./native-envelope";

/** Stop reading as soon as a chunk crosses the limit, before concatenating. */
export async function readLimitedStream(stream: ReadableStream<Uint8Array>, maxBytes: number): Promise<Uint8Array> {
  const reader = stream.getReader(), chunks: Uint8Array[] = [];
  let length = 0;
  try {
    while (true) {
      const {done, value} = await reader.read();
      if (done) break;
      length += value.byteLength;
      if (length > maxBytes) {
        await reader.cancel();
        throw new NativeWorkbookFormatError("too-large", "Native workbook exceeds the byte limit.");
      }
      chunks.push(value);
    }
    const bytes = new Uint8Array(length);
    let offset = 0;
    for (const chunk of chunks) {bytes.set(chunk, offset); offset += chunk.byteLength;}
    return bytes;
  } finally {reader.releaseLock();}
}

/** Drain while writing: waiting for write/close first deadlocks on backpressure.
 * Settle both sides even on cancellation so rejected writes never go unhandled. */
async function transformBytes(bytes: Uint8Array, stream: CompressionStream | DecompressionStream, maxBytes: number) {
  const writer = stream.writable.getWriter();
  const writing = (async () => {
    try {await writer.write(bytes as Uint8Array<ArrayBuffer>); await writer.close();}
    catch (error) {await writer.abort(error).catch(() => {}); throw error;}
    finally {writer.releaseLock();}
  })();
  const [reading, written] = await Promise.allSettled([readLimitedStream(stream.readable, maxBytes), writing]);
  if (reading.status === "rejected") throw reading.reason;
  if (written.status === "rejected") throw written.reason;
  return reading.value;
}

export async function gzipNativeBytes(bytes: Uint8Array, maxFileBytes: number): Promise<Uint8Array> {
  const compressed = await transformBytes(bytes, new CompressionStream("gzip"), Infinity);
  if (compressed.byteLength > maxFileBytes) throw new NativeWorkbookFormatError("too-large", "Native workbook exceeds the file byte limit.");
  return compressed;
}
export async function gunzipNativeBytes(bytes: Uint8Array, maxDocumentBytes: number): Promise<Uint8Array> {
  if (bytes[0] !== 0x1f || bytes[1] !== 0x8b || bytes[2] !== 0x08)
    throw new NativeWorkbookFormatError("invalid-compression", "Expected a gzip-compressed native workbook.");
  try {
    const document = await transformBytes(bytes, new DecompressionStream("gzip"), maxDocumentBytes);
    // Single-member files end with ISIZE. Some engines accept zero padding;
    // require the actual final trailer to agree with the expanded byte count.
    const size = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(bytes.byteLength - 4, true);
    if (size !== (document.byteLength >>> 0)) throw new NativeWorkbookFormatError("invalid-compression", "The native workbook gzip size is invalid.");
    return document;
  }
  catch (error) {
    if (error instanceof NativeWorkbookFormatError && error.code === "too-large") throw error;
    throw new NativeWorkbookFormatError("invalid-compression", "The native workbook gzip stream is invalid.");
  }
}
