import {expect, it} from "vitest";
import {encodeWorkbookClipboardDocument, decodeWorkbookClipboardDocument} from "../clipboard";
it("versions portable envelopes and requires their original companion text", () => {
  const documents = [{range: "semantic decoding happens at the runtime boundary"}];
  const encoded = encodeWorkbookClipboardDocument(documents, "copied")!;
  expect(decodeWorkbookClipboardDocument(encoded, "copied")).toEqual(documents);
  expect(decodeWorkbookClipboardDocument(encoded, "changed")).toBeNull();
  expect(decodeWorkbookClipboardDocument(encoded.replace('"version":1', '"version":2'), "copied")).toBeNull();
  expect(decodeWorkbookClipboardDocument('{', "copied")).toBeNull();
  expect(decodeWorkbookClipboardDocument('x'.repeat(8_000_001), "copied")).toBeNull();
  expect(encodeWorkbookClipboardDocument([], "copied")).toBeNull();
});
