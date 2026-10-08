export interface OoxmlTextEncoder {
  encode(input?: string): Uint8Array;
}

interface OoxmlTextDecoder {
  decode(input?: ArrayBuffer | Uint8Array): string;
}

interface EncodingGlobals {
  TextEncoder?: new () => OoxmlTextEncoder;
  TextDecoder?: new (
    label?: string,
    options?: { fatal?: boolean; ignoreBOM?: boolean },
  ) => OoxmlTextDecoder;
}

const encodingGlobals = globalThis as unknown as EncodingGlobals;

export function createUtf8Encoder(): OoxmlTextEncoder {
  const Constructor = encodingGlobals.TextEncoder;
  if (!Constructor) throw new Error("This runtime does not provide UTF-8 encoding.");
  return new Constructor();
}

export function decodeText(
  input: Uint8Array,
  label: string,
  options: { fatal?: boolean; ignoreBOM?: boolean } = {},
): string {
  const Constructor = encodingGlobals.TextDecoder;
  if (!Constructor) throw new Error("This runtime does not provide text decoding.");
  return new Constructor(label, options).decode(input);
}
