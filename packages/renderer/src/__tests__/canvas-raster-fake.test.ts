import {expect, it} from "vitest";
import {CanvasRasterFake} from "./canvas-raster-fake";

it("rasterizes literal clipped text-box pixels with alignment and translation", () => {
  const canvas = new CanvasRasterFake(); canvas.width = 5; canvas.height = 4;
  canvas.clearRect(0, 0, 5, 4);
  canvas.fillStyle = "white"; canvas.fillRect(0, 0, 5, 4);
  canvas.save(); canvas.translate(1, 1);
  canvas.beginPath(); canvas.rect(0, 0, 3, 2); canvas.clip();
  canvas.fillStyle = "text"; canvas.textAlign = "right";
  // One regular character is 8px wide, baseline 10 => box [-6, 0, 8, 12].
  canvas.fillText("A", 2, 10);
  canvas.restore();
  expect(canvas.texts).toEqual([{text: "A", x: 2, align: "right"}]);
  expect(canvas.pixels).toEqual([
    "white", "white", "white", "white", "white",
    "white", "text", "text", "white", "white",
    "white", "text", "text", "white", "white",
    "white", "white", "white", "white", "white",
  ]);
});

it("rasterizes transformed clipped rectangles and overlapping image copies with restored state", () => {
  const canvas = new CanvasRasterFake(); canvas.width = 4; canvas.height = 3;
  canvas.clearRect(0, 0, 4, 3);
  canvas.fillStyle = "white"; canvas.fillRect(0, 0, 4, 3);
  canvas.save(); canvas.translate(1, 0);
  canvas.beginPath(); canvas.rect(0, 0, 1, 1); canvas.rect(0, 2, 1, 1); canvas.clip();
  canvas.fillStyle = "black"; canvas.fillRect(-1, 0, 4, 3);
  canvas.restore();
  canvas.drawImage(canvas, 1, 0);
  expect(canvas.pixels).toEqual([
    "white", "white", "black", "white",
    "white", "white", "white", "white",
    "white", "white", "black", "white",
  ]);
  canvas.setTransform(2, 0, 0, 2, 0, 0);
  canvas.fillStyle = "red"; canvas.fillRect(0, 0, 1, 1);
  expect(canvas.pixels).toEqual([
    "red", "red", "black", "white",
    "red", "red", "white", "white",
    "white", "white", "black", "white",
  ]);
});
