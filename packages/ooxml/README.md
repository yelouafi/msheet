# @msheet/ooxml

Headless OOXML package mechanics for `msheet`. This package sits below the
workbook semantic adapter and must not know what spreadsheet cells, formulas,
tables, or charts mean.

## Implemented slices

### Slice 1: archive transport

The current public API provides:

- an in-memory part store (`OoxmlPackage`);
- deterministic ZIP writing with stable part ordering and timestamps;
- ZIP central-directory preflight before decompression;
- explicit compressed, expanded, per-part, and entry-count limits;
- rejection of unsafe or duplicate names, encrypted entries, unsupported
  compression, multi-disk archives, and ZIP64 archives;
- typed `OoxmlArchiveError` failures.

JSZip is an internal archive backend. No JSZip type appears in the public API,
so it can be replaced without changing workbook code.

```ts
import {
  createOoxmlPackage,
  readOoxmlArchive,
  writeOoxmlArchive,
} from "@msheet/ooxml";

const pkg = createOoxmlPackage([
  ["[Content_Types].xml", new TextEncoder().encode("<Types/>")],
]);
const archive = await writeOoxmlArchive(pkg);
const restored = await readOoxmlArchive(archive);
```

### Slice 2: secure XML foundation

`tokenizeXml` exposes a pull-style token stream with resolved namespace URIs,
QNames, attributes, namespace declarations, comments, CDATA, and processing
instructions. It accepts strings plus UTF-8 and UTF-16 bytes, decodes fatally,
normalizes XML line endings, and enforces explicit byte, depth, attribute, and
token limits.

The parser never processes DTDs or custom entities. Only XML's five predefined
entities and valid numeric character references are decoded.

`serializeXml` and `writeXml` produce compact deterministic XML with stable
namespace and attribute ordering, automatic namespace declarations, and safe
text/attribute escaping.

```ts
import { serializeXml, tokenizeXml } from "@msheet/ooxml";

const xml = serializeXml({
  type: "element",
  name: { localName: "Types", namespaceUri: "urn:content-types" },
  children: [{ type: "text", value: "safe & escaped" }],
});
const tokens = [...tokenizeXml(xml)];
```

### Slice 3: OPC package graph

The package now owns the schema-neutral OPC layer above ZIP and XML:

- strict `[Content_Types].xml` parsing, deterministic writing, registration,
  and per-part lookup;
- relationship-part/source naming, strict relationship parsing, deterministic
  `rId` allocation, and deterministic writing;
- safe internal target resolution with relative paths and fragments, plus
  explicit external targets;
- rejection of traversal, encoded dot segments and separators, malformed
  targets, duplicate IDs, orphan relationship parts, missing content types,
  and dangling or metadata-directed relationships;
- whole-package graph validation without interpreting workbook semantics.

The permanent package suite reads and validates the complete graph of all 19
pinned XLSX fixtures, currently covering 162 relationships.

```ts
import { readOoxmlArchive, readOoxmlPackageGraph } from "@msheet/ooxml";

const pkg = await readOoxmlArchive(xlsxBytes);
const graph = readOoxmlPackageGraph(pkg);
const workbookRelationships = graph.relationshipsBySource.get("xl/workbook.xml");
```

### Unknown XML policy

Tokenization is semantic, not a byte-preserving XML rewrite. A part containing
unknown schema content stays as its original `Uint8Array` and is copied through
the archive unchanged. Schema-aware code may generate a known part with the
deterministic writer; it must not parse and reserialize an unknown part merely
to preserve it. If a future edit requires changing unknown schema content, the
containing part remains opaque until that schema has an explicit codec.

The first workbook-owned semantic vertical slice now lives in
`@msheet/workbook`, using this package through explicit first-party XLSX APIs.
ExcelJS remains the active app codec and differential oracle while semantic
coverage expands. That adapter now owns core cells, formulas, styles, number
formats, dimensions, hidden axes, borders, and 1900/1904 date conversion. It
also resolves shared formulas, maps array formulas to workbook spill state,
reads/writes Office dynamic-array metadata, resolves workbook themes/indexed
palettes to concrete colors, applies cell-style inheritance, and maps workbook
defined names to durable workbook/worksheet-scoped range or formula semantics.
Those remain workbook semantics; they do not move into `@msheet/ooxml`.
