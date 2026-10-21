import {expect} from "bun:test";
import {readdir} from "node:fs/promises";
import {resolve} from "node:path";

/** Actual Chrome print output, rasterized independently by Poppler. */
export async function assertColorThemePdf(view: Bun.WebView, directory: string, name: string,
  expected: readonly [number, number, number][]) {
  const pdf = await view.cdp("Page.printToPDF", {displayHeaderFooter: false, preferCSSPageSize: true,
    printBackground: true, transferMode: "ReturnAsBase64"});
  const path = resolve(directory, name + ".pdf");
  await Bun.write(path, Buffer.from(pdf.data, "base64"));
  const executable = Bun.which("pdftoppm") ?? "/opt/homebrew/bin/pdftoppm";
  const process = Bun.spawn([executable, "-r", "96", path, resolve(directory, name)], {stdout: "pipe", stderr: "pipe"});
  const stderr = new Response(process.stderr).text();
  expect(await process.exited, await stderr).toBe(0);
  const files = (await readdir(directory)).filter(file => file.startsWith(name + "-") && file.endsWith(".ppm"));
  expect(files.length).toBeGreaterThan(0);
  const counts = expected.map(() => 0);
  for (const file of files) {
    const bytes = new Uint8Array(await Bun.file(resolve(directory, file)).arrayBuffer());
    let offset = 0;
    const token = () => {
      while (bytes[offset] <= 32 || bytes[offset] === 35) {
        if (bytes[offset] === 35) while (bytes[offset] !== 10) offset++;
        else offset++;
      }
      const start = offset; while (bytes[offset] > 32) offset++;
      return new TextDecoder().decode(bytes.subarray(start, offset));
    };
    expect(token()).toBe("P6"); const width = Number(token()), height = Number(token()); expect(token()).toBe("255");
    offset++; // PPM header delimiter; following bytes are binary pixel values.
    expect(bytes.length - offset).toBe(width * height * 3);
    for (let i = offset; i < bytes.length; i += 3) for (let c = 0; c < expected.length; c++) {
      const [r, g, b] = expected[c]; if (bytes[i] === r && bytes[i + 1] === g && bytes[i + 2] === b) counts[c]++;
    }
  }
  expect(counts).toHaveLength(expected.length);
  for (const count of counts) expect(count).toBeGreaterThan(100);
}
