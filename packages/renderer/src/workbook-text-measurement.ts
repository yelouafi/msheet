import type {resolveCanvasCellTextSegments} from "./sheet-canvas-cell-style";

/** Browser line boxes use nominal line heights even for reduced script glyphs.
 * Known mismatch: an empty line inside a large run retains that run's height in
 * the DOM, whereas canvas uses the base cell line height for an empty line. */
export function getWorkbookTextMeasurementSegments(segments: ReturnType<typeof resolveCanvasCellTextSegments>) {
  return segments.map(segment => ({text: segment.text, style: {
    fontFamily: segment.fontFamily, fontWeight: `${segment.fontWeight}`, fontStyle: segment.fontStyle,
    fontSize: `${segment.fontSize}px`, lineHeight: `${segment.lineHeight}px`, verticalAlign: "top",
  }}));
}
