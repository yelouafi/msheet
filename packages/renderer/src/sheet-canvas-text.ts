import type { GridCanvasContext2D } from "./canvas";
import type { CanvasCellWrapStyle } from "./sheet-canvas-types";

export interface FontVerticalMetrics {
  ascent: number;
  descent: number;
}

const MAX_TEXT_WIDTH_CACHE_SIZE = 4_000;

export function getTextWidth(
  ctx: GridCanvasContext2D,
  cache: Map<string, number>,
  font: string,
  text: string,
): number {
  const key = `${font}:${text}`;
  const cached = cache.get(key);
  if (cached !== undefined) return cached;

  // Set the font only on a miss: a cache hit costs no context font read/write.
  ctx.font = font;
  const width = ctx.measureText(text).width;
  if (cache.size >= MAX_TEXT_WIDTH_CACHE_SIZE) cache.clear();
  cache.set(key, width);
  return width;
}

function wrapCanvasLine(
  ctx: GridCanvasContext2D,
  line: string,
  maxWidth: number,
): string[] {
  if (line === "") return [""];
  if (maxWidth <= 0) return [line];
  if (ctx.measureText(line).width <= maxWidth) return [line];

  const words = line.split(/(\s+)/);
  const wrapped: string[] = [];
  let current = "";

  const pushCurrent = () => {
    if (current !== "") {
      wrapped.push(current);
      current = "";
    }
  };

  for (const word of words) {
    const candidate = current + word;
    if (current !== "" && ctx.measureText(candidate).width > maxWidth) {
      pushCurrent();
    }

    if (ctx.measureText(word).width <= maxWidth) {
      current += word;
      continue;
    }

    for (const char of word) {
      const charCandidate = current + char;
      if (current !== "" && ctx.measureText(charCandidate).width > maxWidth) {
        pushCurrent();
      }
      current += char;
    }
  }

  pushCurrent();
  return wrapped.length > 0 ? wrapped : [line];
}

function getWrappedLines(
  ctx: GridCanvasContext2D,
  cache: Map<string, string[]>,
  font: string,
  text: string,
  maxWidth: number,
): string[] {
  const cacheKey = `${font}:${maxWidth}:${text}`;
  const cached = cache.get(cacheKey);
  if (cached) return cached;

  ctx.font = font;
  const wrapped = splitCanvasTextLines(text)
    .flatMap((line) => wrapCanvasLine(ctx, line, maxWidth));

  if (cache.size > 2_000) {
    cache.clear();
  }
  cache.set(cacheKey, wrapped);
  return wrapped;
}

export function splitCanvasTextLines(text: string): string[] {
  return text.split(/\r\n|[\r\n]/);
}

export function getDisplayLines(
  ctx: GridCanvasContext2D,
  cache: Map<string, string[]>,
  font: string,
  text: string,
  maxWidth: number,
  wrapStyle: CanvasCellWrapStyle,
): string[] {
  return wrapStyle === "wrap"
    ? getWrappedLines(ctx, cache, font, text, maxWidth)
    : splitCanvasTextLines(text);
}

export function getFontVerticalMetrics(
  ctx: GridCanvasContext2D,
  cache: Map<string, FontVerticalMetrics>,
  font: string,
  fontSize: number,
): FontVerticalMetrics {
  const cached = cache.get(font);
  if (cached) return cached;

  ctx.font = font;
  const sample = ctx.measureText("Hg");
  const metrics = {
    ascent: sample.fontBoundingBoxAscent || sample.actualBoundingBoxAscent || fontSize,
    descent: sample.fontBoundingBoxDescent || sample.actualBoundingBoxDescent || 0,
  };
  cache.set(font, metrics);
  return metrics;
}

/** UTF-16 line ranges preserve words across style boundaries. Rich lines bypass the plain layout cache. */
export function getRichTextLineRanges(text: string, maxWidth: number, wrap: boolean,
  measure: (start: number, end: number) => number): {start: number; end: number}[] {
  const result: {start: number; end: number}[] = [];
  let offset = 0;
  for (const line of splitCanvasTextLines(text)) {
    const end = offset + line.length;
    if (!wrap || maxWidth <= 0 || measure(offset, end) <= maxWidth) result.push({start: offset, end});
    else {
      let start = offset, cursor = offset;
      for (const word of line.split(/(\s+)/)) {
        const wordEnd = cursor + word.length;
        if (cursor > start && measure(start, wordEnd) > maxWidth) {result.push({start, end: cursor}); start = cursor;}
        if (measure(cursor, wordEnd) <= maxWidth) cursor = wordEnd;
        else for (const char of word) {
          if (cursor > start && measure(start, cursor + char.length) > maxWidth) {result.push({start, end: cursor}); start = cursor;}
          cursor += char.length;
        }
      }
      if (cursor > start) result.push({start, end: cursor});
    }
    offset = end + (text.slice(end, end + 2) === "\r\n" ? 2 : 1);
  }
  return result;
}
