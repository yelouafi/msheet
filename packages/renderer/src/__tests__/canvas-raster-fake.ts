import type { GridCanvasContext2D, GridCanvasSurface, GridCanvasTextAlign, GridCanvasTextBaseline } from "../canvas";

type Rect = { left: number; top: number; width: number; height: number };
type State = { tx: number; ty: number; scale: number; clips: Rect[][]; font: string; fillStyle: unknown; textAlign: GridCanvasTextAlign; globalCompositeOperation: string };
export type RasterPaint = Rect & { color: unknown };

/** Deterministic, pixel-centre rasterizer; text is a measured box, not glyphs. */
export class CanvasRasterFake implements GridCanvasContext2D, GridCanvasSurface {
  width = 0;
  height = 0;
  fillStyle: unknown = "#000";
  globalCompositeOperation = "source-over";
  font = "";
  lineWidth = 1;
  strokeStyle: unknown = "#000";
  textAlign: GridCanvasTextAlign = "left";
  textBaseline: GridCanvasTextBaseline = "alphabetic";
  pixels: string[] = [];
  paints: RasterPaint[] = [];
  texts: { text: string; x: number; align: GridCanvasTextAlign }[] = [];
  measurements = 0;
  textPaints: {text: string; x: number; y: number; font: string; color: unknown; align: GridCanvasTextAlign}[] = [];
  constructor(private readonly referenceFontSize = 12) {}
  private textMetrics(text: string) {
    const size = Number(/([\d.]+)px/.exec(this.font)?.[1] ?? this.referenceFontSize);
    const scale = size / this.referenceFontSize;
    return {width: text.length * (/\b700\b/.test(this.font) ? 12 : 8) * scale,
      fontBoundingBoxAscent: 10 * scale, fontBoundingBoxDescent: 2 * scale};
  }
  private tx = 0;
  private ty = 0;
  private scale = 1;
  private clips: Rect[][] = [];
  private path: Rect[] = [];
  private stack: State[] = [];
  getContext() { return this; }
  measureText(text: string) {
    this.measurements++;
    return this.textMetrics(text);
  }
  private transformed(x: number, y: number, width: number, height: number): Rect {
    return { left: x * this.scale + this.tx, top: y * this.scale + this.ty, width: width * this.scale, height: height * this.scale };
  }
  private contains(rect: Rect, x: number, y: number) {
    return x >= rect.left && x < rect.left + rect.width && y >= rect.top && y < rect.top + rect.height;
  }
  private raster(rect: Rect, value: (x: number, y: number) => string | undefined) {
    for (let y = Math.max(0, Math.ceil(rect.top - 0.5)); y < Math.min(this.height, rect.top + rect.height - 0.5); y++) {
      for (let x = Math.max(0, Math.ceil(rect.left - 0.5)); x < Math.min(this.width, rect.left + rect.width - 0.5); x++) {
        if (this.clips.every(group => group.some(clip => this.contains(clip, x + 0.5, y + 0.5)))) {
          const color = value(x, y);
          if (color !== undefined) this.pixels[y * this.width + x] = color;
        }
      }
    }
  }
  fillRect(x: number, y: number, width: number, height: number) {
    const rect = this.transformed(x, y, width, height);
    this.paints.push({ ...rect, color: this.fillStyle });
    this.raster(rect, (px, py) => this.globalCompositeOperation === "multiply"
      ? multiplyHex(String(this.fillStyle), this.pixels[py * this.width + px])
      : String(this.fillStyle));
  }
  clearRect(x: number, y: number, width: number, height: number) {
    if (this.pixels.length !== this.width * this.height) this.pixels = Array(this.width * this.height).fill("");
    this.raster(this.transformed(x, y, width, height), () => "");
  }
  fillText(text: string, x: number, y: number) {
    this.texts.push({text, x, align: this.textAlign});
    this.textPaints.push({text, x, y, font: this.font, color: this.fillStyle, align: this.textAlign});
    // Do not count rasterization itself as a layout measurement.
    const {width, fontBoundingBoxAscent: ascent, fontBoundingBoxDescent: descent} = this.textMetrics(text);
    const left = this.textAlign === "right" ? x - width : this.textAlign === "center" ? x - width / 2 : x;
    this.fillRect(left, y - ascent, width, ascent + descent);
  }
  drawImage(image: unknown, dx: number, dy: number, dWidth?: number, dHeight?: number) {
    const source = image as CanvasRasterFake;
    const pixels = source.pixels.slice(); // Includes same-canvas scroll copies.
    const rect = this.transformed(dx, dy, dWidth ?? source.width, dHeight ?? source.height);
    this.raster(rect, (x, y) => pixels[Math.floor((y + 0.5 - rect.top) * source.height / rect.height) * source.width
      + Math.floor((x + 0.5 - rect.left) * source.width / rect.width)] || undefined);
  }
  beginPath() { this.path = []; }
  rect(x: number, y: number, width: number, height: number) { this.path.push(this.transformed(x, y, width, height)); }
  clip() { this.clips.push(this.path.slice()); }
  save() { this.stack.push({tx: this.tx, ty: this.ty, scale: this.scale, clips: this.clips.slice(), font: this.font, fillStyle: this.fillStyle, textAlign: this.textAlign, globalCompositeOperation: this.globalCompositeOperation}); }
  restore() {
    const state = this.stack.pop()!;
    this.tx = state.tx; this.ty = state.ty; this.scale = state.scale; this.clips = state.clips;
    this.font = state.font; this.fillStyle = state.fillStyle; this.textAlign = state.textAlign;
    this.globalCompositeOperation = state.globalCompositeOperation;
  }
  translate(x: number, y: number) { this.tx += x * this.scale; this.ty += y * this.scale; }
  setTransform(a: number, _b: number, _c: number, _d: number, e: number, f: number) { this.scale = a; this.tx = e; this.ty = f; }
  arc() {} closePath() {} fill() {} lineTo() {} moveTo() {} quadraticCurveTo() {} setLineDash() {} stroke() {}
}

// Test-only RGB raster compositing; production delegates colour handling to Canvas.
function multiplyHex(source: string, destination: string) {
  if (!destination) return source;
  const expand = (color: string) => color.length === 4
    ? `#${color[1]}${color[1]}${color[2]}${color[2]}${color[3]}${color[3]}` : color;
  const a = expand(source), b = expand(destination);
  if (!/^#[\da-f]{6}$/i.test(a) || !/^#[\da-f]{6}$/i.test(b)) throw new Error(`Unsupported raster multiply: ${source}, ${destination}`);
  return "#" + [1, 3, 5].map(offset => Math.round(
    parseInt(a.slice(offset, offset + 2), 16) * parseInt(b.slice(offset, offset + 2), 16) / 255,
  ).toString(16).padStart(2, "0")).join("");
}
