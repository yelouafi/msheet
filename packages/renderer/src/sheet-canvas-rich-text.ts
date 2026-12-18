import {getRichTextLineRanges} from "./sheet-canvas-text";

/** One line-box rule for paint and non-wrapped measurement. No raster is needed
 * unless wrapping is requested. Empty explicit lines use the base cell height. */
export function getCanvasRichTextLines<Segment extends {readonly text: string; readonly lineHeight: number}>(
  text: string, segments: readonly Segment[], lineHeight: number, maxWidth = 0, wrap = false,
  measure: (start: number, end: number) => number = () => 0,
) {
  let offset = 0;
  const runs = segments.map((segment, index) => {
    const start = offset; offset += segment.text.length;
    return {segment, index, start, end: offset};
  });
  let pieceIndex = 0;
  return getRichTextLineRanges(text, maxWidth, wrap, measure).map(range => {
    const pieces: Array<{segment: Segment; index: number; start: number; end: number; text: string}> = [];
    while (pieceIndex < runs.length && runs[pieceIndex]!.end <= range.start) pieceIndex++;
    for (let index = pieceIndex; index < runs.length && runs[index]!.start < range.end; index++) {
      const run = runs[index]!, start = Math.max(range.start, run.start), end = Math.min(range.end, run.end);
      if (start < end) pieces.push({...run, start, end, text: run.segment.text.slice(start - run.start, end - run.start)});
    }
    return {...range, text: text.slice(range.start, range.end), pieces,
      lineHeight: pieces.length ? Math.max(...pieces.map(piece => piece.segment.lineHeight)) : lineHeight};
  });
}
