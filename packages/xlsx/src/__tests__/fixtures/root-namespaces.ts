import {tokenizeXml, type OoxmlPackage} from "@msheet/ooxml";
import {expect} from "vitest";

export function assertRootNamespaces(pkg: OoxmlPackage): void {
  expect(pkg.parts.size).toBeGreaterThan(0);
  for (const [part, bytes] of pkg.parts) {
    if (!/\.(xml|rels|vml)$/.test(part)) continue;
    let depth = 0, roots = 0;
    for (const token of tokenizeXml(bytes)) {
      if (token.type === "start-element") {
        if (depth === 0) roots++;
        else expect(token.namespaceDeclarations, `${part}: ${token.name.qualifiedName}` ).toEqual([]);
        depth++;
      } else if (token.type === "end-element") depth--;
    }
    expect(roots, part).toBe(1);
    expect(depth, part).toBe(0);
  }
}
