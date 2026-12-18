import {expect, it} from "vitest";
import {resolveCanvasCellTextSegments} from "../sheet-canvas-cell-style";
import {getCanvasRichTextLines} from "../sheet-canvas-rich-text";
import {getWorkbookTextMeasurementSegments} from "../workbook-text-measurement";

it("projects inherited and overridden fonts, nominal script metrics and colours through the shared run resolver", () => {
  const segments = resolveCanvasCellTextSegments({input: "ab", value: "ab", hyperlink: {},
    format: {fontFamily: "Arial", fontSize: 20, bold: true, italic: true}}, [
    {text: "a", font: {fontFamily: "Georgia", fontSize: 18, bold: false, italic: false, underline: false, strikethrough: true, textColor: "#ff0000", vertAlign: "subscript"}},
    {text: "b"},
  ], "#123456", true, 2);
  expect(segments).toEqual([
    {text: "a", fontFamily: "Georgia", fontWeight: 400, fontStyle: "normal", nominalSize: 36, font: "400 24px Georgia", fontSize: 24, lineHeight: 56, textColor: "#ff0000", baselineShift: -6, underline: false, strikethrough: true},
    {text: "b", fontFamily: "Arial", fontWeight: 700, fontStyle: "italic", nominalSize: 40, font: "italic 700 40px Arial", fontSize: 40, lineHeight: 62, textColor: "#123456", baselineShift: 0, underline: true, strikethrough: false},
  ]);
  expect(getWorkbookTextMeasurementSegments(segments)).toEqual([
    {text: "a", style: {fontFamily: "Georgia", fontWeight: "400", fontStyle: "normal", fontSize: "24px", lineHeight: "56px", verticalAlign: "top"}},
    {text: "b", style: {fontFamily: "Arial", fontWeight: "700", fontStyle: "italic", fontSize: "40px", lineHeight: "62px", verticalAlign: "top"}},
  ]);
});
it("shares explicit line ranges, pieces and maxima without measuring non-wrapped text", () => {
  const lines = getCanvasRichTextLines("ab\r\n\r\nc", [{text: "a", lineHeight: 31}, {text: "b\r\n\r\n", lineHeight: 15}, {text: "c", lineHeight: 28}], 20, 0, false,
    () => {throw Error("Non-wrapped ranges must not measure");});
  expect(lines).toHaveLength(3);
  expect(lines.map(line => ({start: line.start, end: line.end, text: line.text, height: line.lineHeight, pieces: line.pieces.map(piece => [piece.text, piece.index])}))).toEqual([
    {start: 0, end: 2, text: "ab", height: 31, pieces: [["a", 0], ["b", 1]]},
    {start: 4, end: 4, text: "", height: 20, pieces: []},
    {start: 6, end: 7, text: "c", height: 28, pieces: [["c", 2]]},
  ]);
});
