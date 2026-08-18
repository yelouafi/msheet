import { readdirSync, readFileSync } from "node:fs";
import { extname, join, relative } from "node:path";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { readOoxmlArchive, tokenizeXml } from "../src/index";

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

describe("OOXML XML tokenizer against the pinned XLSX corpus", () => {
  it("keeps the fixture inventory pinned", () => {
    expect(fixturePaths).toHaveLength(19);
  });

  for (const fixturePath of fixturePaths) {
    it(`tokenizes every XML part in ${relative(corpusRoot, fixturePath)}`, async () => {
      const pkg = await readOoxmlArchive(readFileSync(fixturePath));
      let xmlPartCount = 0;

      for (const [partName, bytes] of pkg.parts) {
        if (!partName.endsWith(".xml") && !partName.endsWith(".rels")) continue;
        xmlPartCount += 1;
        expect(
          () => [...tokenizeXml(bytes)],
          `${relative(corpusRoot, fixturePath)}:${partName}`,
        ).not.toThrow();
      }

      expect(xmlPartCount).toBeGreaterThan(0);
    });
  }
});
