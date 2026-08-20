export type GridCanvasTextAlign = "center" | "end" | "left" | "right" | "start";
export type GridCanvasTextBaseline =
  | "alphabetic"
  | "bottom"
  | "hanging"
  | "ideographic"
  | "middle"
  | "top";

export interface GridCanvasTextMetrics {
  actualBoundingBoxAscent?: number;
  actualBoundingBoxDescent?: number;
  fontBoundingBoxAscent?: number;
  fontBoundingBoxDescent?: number;
  width: number;
}

export interface GridCanvasContext2D {
  fillStyle: unknown;
  font: string;
  globalCompositeOperation?: string;
  lineWidth: number;
  strokeStyle: unknown;
  textAlign: GridCanvasTextAlign;
  textBaseline: GridCanvasTextBaseline;
  arc(
    x: number,
    y: number,
    radius: number,
    startAngle: number,
    endAngle: number,
  ): void;
  beginPath(): void;
  clearRect(x: number, y: number, width: number, height: number): void;
  clip(): void;
  closePath(): void;
  drawImage?(
    image: unknown,
    dx: number,
    dy: number,
    dWidth?: number,
    dHeight?: number,
  ): void;
  fill(): void;
  fillRect(x: number, y: number, width: number, height: number): void;
  fillText(text: string, x: number, y: number): void;
  lineTo(x: number, y: number): void;
  measureText(text: string): GridCanvasTextMetrics;
  moveTo(x: number, y: number): void;
  quadraticCurveTo(cpx: number, cpy: number, x: number, y: number): void;
  rect(x: number, y: number, width: number, height: number): void;
  restore(): void;
  save(): void;
  setLineDash(segments: number[]): void;
  setTransform(
    a: number,
    b: number,
    c: number,
    d: number,
    e: number,
    f: number,
  ): void;
  stroke(): void;
  translate(x: number, y: number): void;
}

export interface GridCanvasSurface {
  height: number;
  width: number;
  getContext(contextId: "2d"): GridCanvasContext2D | null;
}

export interface PrepareGridCanvasContextOptions {
  canvas: GridCanvasSurface;
  height: number;
  pixelRatio?: number;
  width: number;
}

export function prepareGridCanvasContext({
  canvas,
  height,
  pixelRatio = 1,
  width,
}: PrepareGridCanvasContextOptions): GridCanvasContext2D | null {
  const ctx = canvas.getContext("2d");
  if (!ctx) return null;

  const dpr = normalizePixelRatio(pixelRatio);
  const pixelWidth = Math.max(1, Math.round(width * dpr));
  const pixelHeight = Math.max(1, Math.round(height * dpr));

  if (canvas.width !== pixelWidth) {
    canvas.width = pixelWidth;
  }
  if (canvas.height !== pixelHeight) {
    canvas.height = pixelHeight;
  }

  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  ctx.clearRect(0, 0, width, height);
  return ctx;
}

export function normalizePixelRatio(pixelRatio: number): number {
  return Number.isFinite(pixelRatio) && pixelRatio > 0 ? pixelRatio : 1;
}
