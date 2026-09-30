import fs from "node:fs";
import {createHash} from "node:crypto";

// Original paths remain evidence identities, even after their package is retired.
export function decodeRetiredWorkbookSources(archive) {
  if (archive.version !== 1 || archive.encoding !== "base64" || !Array.isArray(archive.files)) throw Error("Invalid retired workbook archive");
  const sources = new Map();
  for (const entry of archive.files) {
    if (typeof entry.path !== "string" || !entry.path.startsWith("packages/workbook/") || entry.path.split("/").includes("..") || sources.has(entry.path)) throw Error("Invalid or duplicate archived workbook path");
    const bytes = Buffer.from(entry.base64, "base64");
    if (bytes.toString("base64") !== entry.base64 || createHash("sha256").update(bytes).digest("hex") !== entry.sha256) throw Error(`Corrupt retired workbook source: ${entry.path}`);
    sources.set(entry.path, bytes.toString("utf8"));
  }
  return sources;
}
export const retiredWorkbookSources = decodeRetiredWorkbookSources(JSON.parse(fs.readFileSync(
  new URL("../docs/workbook-package-retirement-1031.json", import.meta.url), "utf8")));
