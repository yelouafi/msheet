import {expect, it} from "vitest";
import {encodeWorkbookClipboardDocument, decodeWorkbookClipboardDocument, decodeLegacyWorkbookClipboard} from "../clipboard";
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
it("maps legacy plus-prefixed formulas and refuses noncanonical border keys", () => {
  const clipboard = {sourceSheetId: "s", sourceSheetName: "Source", bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}},
    cells: {"0,0": {input: "  +1+2", calculatedValue: {kind: "number", value: 3}}}};
  expect(decodeLegacyWorkbookClipboard(JSON.stringify({clipboardMode: "copy", clipboard}))).toMatchObject([
    {sheet: {cells: [{data: {content: {kind: "formula", formula: "=1+2"}}}]}}
  ]);
  expect(decodeLegacyWorkbookClipboard(JSON.stringify({clipboardMode: "copy", clipboard: {...clipboard,
    borderEdges: {"v:1garbage:0": {start: {order: 1, style: {color: "#ff0000", width: 1, lineStyle: "solid"}}}}}}))).toBeNull();
});
