import { readdirSync, readFileSync } from "node:fs";
import { extname, join, relative } from "node:path";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { readOoxmlArchive, readOoxmlPackageGraph } from "../src/index";

const corpusRoot = fileURLToPath(new URL(
  "../../workbook/src/__tests__/fixtures/xlsx-corpus/",
  import.meta.url,
));

function collectXlsxFiles(directory: string): string[] {
  return readdirSync(directory, { withFileTypes: true })
    .flatMap((entry) => {
      const path = join(directory, entry.name);
      return entry.isDirectory()
        ? collectXlsxFiles(path)
        : extname(entry.name) === ".xlsx" ? [path] : [];
    })
    .sort();
}

const fixturePaths = collectXlsxFiles(corpusRoot);

describe("OPC graph reader against the pinned XLSX corpus", () => {
  it("keeps the fixture inventory pinned", () => {
    expect(fixturePaths).toHaveLength(19);
  });

  it("keeps the relationship inventory pinned", async () => {
    let relationshipCount = 0;
    for (const fixturePath of fixturePaths) {
      const pkg = await readOoxmlArchive(readFileSync(fixturePath));
      const graph = readOoxmlPackageGraph(pkg);
      relationshipCount += [...graph.relationshipsBySource.values()]
        .reduce((count, set) => count + set.relationships.length, 0);
    }
    expect(relationshipCount).toBe(162);
  });

  for (const fixturePath of fixturePaths) {
    it(`validates the complete graph in ${relative(corpusRoot, fixturePath)}`, async () => {
      const pkg = await readOoxmlArchive(readFileSync(fixturePath));
      const graph = readOoxmlPackageGraph(pkg);

      expect(graph.contentTypeByPart.size).toBe(pkg.parts.size - 1);
      expect(graph.relationshipsBySource.get(null)?.relationships.length)
        .toBeGreaterThan(0);
    });
  }
});
