/** Independent native-file transport for envelope and semantic test fixtures. */
async function transform(bytes: Uint8Array, stream: CompressionStream | DecompressionStream): Promise<Uint8Array<ArrayBuffer>> {
  const writer = stream.writable.getWriter(), reader = stream.readable.getReader();
  const reading = (async () => {
    const chunks: Uint8Array[] = [];
    let length = 0;
    while (true) {const {done, value} = await reader.read(); if (done) break; chunks.push(value); length += value.length;}
    const result = new Uint8Array(length);
    let offset = 0;
    for (const chunk of chunks) {result.set(chunk, offset); offset += chunk.length;}
    return result;
  })();
  const writing = (async () => {await writer.write(bytes as Uint8Array<ArrayBuffer>); await writer.close();})();
  const [result] = await Promise.all([reading, writing]);
  return result;
}
export async function gzipNativeTestFile(envelopeJson: string | Uint8Array): Promise<Uint8Array<ArrayBuffer>> {
  return transform(typeof envelopeJson === "string" ? new TextEncoder().encode(envelopeJson) : envelopeJson, new CompressionStream("gzip"));
}
export async function readNativeTestFile(bytes: Uint8Array): Promise<string> {
  return new TextDecoder("utf-8", {fatal: true}).decode(await transform(bytes, new DecompressionStream("gzip")));
}
