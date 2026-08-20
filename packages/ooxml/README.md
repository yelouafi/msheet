# `@msheet/ooxml`

Safe, deterministic building blocks for Open Packaging Conventions (OPC) and
Office Open XML (OOXML) documents.

OOXML files such as `.docx`, `.xlsx`, and `.pptx` are ZIP archives containing
XML parts connected by content types and relationships. `@msheet/ooxml`
implements that schema-neutral packaging layer: it opens and creates archives,
parses and writes XML, resolves relationships, and validates the package graph
without interpreting document, spreadsheet, or presentation semantics.

The package is headless and independent of the msheet application. Its public
API uses `Uint8Array`, `ArrayBuffer`, strings, iterables, and plain TypeScript
types—no React, DOM, workbook engine, or browser-only API is required.

## Why `@msheet/ooxml`?

- **Defensive archive reading.** ZIP metadata is checked before decompression,
  with limits for compressed size, expanded size, part size, and entry count.
- **Secure XML defaults.** DTDs and custom entities are disabled, text decoding
  is fatal, namespaces are resolved, and parser resource limits are explicit.
- **OPC-aware navigation.** Content types, relationship parts, relative targets,
  external targets, and package-level graph validation are first-class APIs.
- **Deterministic output.** Stable ZIP metadata and ordering, plus canonical
  namespace, attribute, content-type, and relationship ordering, make generated
  artifacts reproducible.
- **Schema neutral.** Build support for any OPC-based format without taking a
  dependency on an application model or a particular OOXML vocabulary.

If you need a SpreadsheetML model and an XLSX reader/writer, use
`@msheet/xlsx`. This package intentionally stays at the ZIP, XML, and OPC
layers.

## Installation

```sh
npm install @msheet/ooxml
```

The package is ESM and includes TypeScript types.

## Quick start: inspect an OOXML document

The archive reader returns an in-memory map from OPC part names to bytes. The
graph reader then validates `[Content_Types].xml`, all relationship parts, and
every internal target.

```ts
import { readFile } from "node:fs/promises";
import {
  readOoxmlArchive,
  readOoxmlPackageGraph,
} from "@msheet/ooxml";

const bytes = await readFile("report.docx");
const pkg = await readOoxmlArchive(bytes);
const graph = readOoxmlPackageGraph(pkg);

for (const [partName, contentType] of graph.contentTypeByPart) {
  console.log(partName, contentType);
}

const rootRelationships = graph.relationshipsBySource.get(null);
for (const relationship of rootRelationships?.relationships ?? []) {
  console.log({
    id: relationship.id,
    type: relationship.type,
    targetMode: relationship.targetMode,
    resolvedTarget: relationship.resolvedTarget,
  });
}
```

`null` is the source key for package-level relationships. A part such as
`word/document.xml` or `xl/workbook.xml` is used as the key for relationships
owned by that part.

## Create an OPC package

This example creates a complete, schema-neutral OPC document with one custom
XML part and one package relationship.

```ts
import { writeFile } from "node:fs/promises";
import {
  CONTENT_TYPES_PART_NAME,
  PACKAGE_RELATIONSHIPS_PART_NAME,
  RELATIONSHIPS_CONTENT_TYPE,
  createContentTypeRegistry,
  createOoxmlPackage,
  createRelationshipSet,
  readOoxmlPackageGraph,
  writeContentTypes,
  writeOoxmlArchive,
  writeRelationships,
  writeXml,
} from "@msheet/ooxml";

const documentPartName = "document.xml";
const documentContentType = "application/vnd.example.document+xml";
const documentRelationship = "https://example.com/relationships/document";

const contentTypes = createContentTypeRegistry({
  defaults: [["rels", RELATIONSHIPS_CONTENT_TYPE]],
  overrides: [[documentPartName, documentContentType]],
});

const rootRelationships = createRelationshipSet(null, [
  {
    type: documentRelationship,
    target: documentPartName,
  },
]);

const documentXml = writeXml({
  type: "element",
  name: {
    localName: "document",
    namespaceUri: "https://example.com/document/2026",
  },
  children: [
    { type: "text", value: "Hello from OPC & OOXML" },
  ],
});

const pkg = createOoxmlPackage([
  [CONTENT_TYPES_PART_NAME, writeContentTypes(contentTypes)],
  [PACKAGE_RELATIONSHIPS_PART_NAME, writeRelationships(rootRelationships)],
  [documentPartName, documentXml],
]);

// Optional but recommended: validate the complete graph before writing.
readOoxmlPackageGraph(pkg);

const archive = await writeOoxmlArchive(pkg);
await writeFile("example.opc", archive);
```

Relationship IDs are optional when creating a set. The first available
`rId<number>` is assigned deterministically.

## Read XML as a token stream

`tokenizeXml` returns an iterable of namespace-aware tokens. It accepts a
string, `Uint8Array`, or `ArrayBuffer`, recognizes UTF-8 and UTF-16 input, and
reports resolved names rather than making callers reconstruct namespace scope.

```ts
import {
  readOoxmlArchive,
  tokenizeXml,
  type XmlStartElementToken,
} from "@msheet/ooxml";

const pkg = await readOoxmlArchive(bytes);
const documentXml = pkg.parts.get("word/document.xml");

if (documentXml) {
  for (const token of tokenizeXml(documentXml)) {
    if (token.type !== "start-element") continue;

    const element: XmlStartElementToken = token;
    console.log(element.name.localName, element.name.namespaceUri);

    for (const attribute of element.attributes) {
      console.log(attribute.name.qualifiedName, attribute.value);
    }
  }
}
```

The token stream includes XML declarations, start and end elements, text,
CDATA, comments, and processing instructions. DTD declarations and custom
entities are rejected; only XML's five predefined entities and valid numeric
character references are decoded.

## Write deterministic XML

`serializeXml` returns a string. `writeXml` returns UTF-8 bytes. Both use the
same namespace-aware node model and produce compact, deterministic XML.

```ts
import { serializeXml } from "@msheet/ooxml";

const xml = serializeXml({
  type: "element",
  name: {
    prefix: "d",
    localName: "document",
    namespaceUri: "https://example.com/document/2026",
  },
  attributes: [
    { name: { localName: "version" }, value: "1" },
  ],
  children: [
    { type: "text", value: "Escaped automatically: < & >" },
  ],
});
```

Namespace declarations are added when required. Declarations and attributes
are sorted by stable rules, text and attribute values are escaped, duplicate
expanded attributes are rejected, and XML output limits are enforced while
writing.

## Work with content types

The content-type helpers treat registries as immutable values: registration
returns a new registry, returns the original when the same mapping already
exists, and throws on conflicting registrations.

```ts
import {
  parseContentTypes,
  registerOverrideContentType,
  resolvePartContentType,
  writeContentTypes,
} from "@msheet/ooxml";

const registry = parseContentTypes(contentTypesBytes);
const updated = registerOverrideContentType(
  registry,
  "custom/item.xml",
  "application/vnd.example.item+xml",
);

console.log(resolvePartContentType(updated, "custom/item.xml"));
const updatedBytes = writeContentTypes(updated);
```

Part names stored in `OoxmlPackage.parts` do not begin with `/`. Content-type
overrides may be supplied with or without the leading slash and are normalized
to the package storage form.

## Work with relationships

Relationship helpers derive relationship-part names, allocate IDs, parse and
write `.rels` parts, and resolve internal targets relative to their source.

```ts
import {
  addRelationship,
  createRelationshipSet,
  relationshipPartNameForSource,
  resolveRelationshipTarget,
  writeRelationships,
} from "@msheet/ooxml";

let relationships = createRelationshipSet("word/document.xml");
relationships = addRelationship(relationships, {
  type: "https://example.com/relationships/metadata",
  target: "../custom/metadata.xml",
});

console.log(relationshipPartNameForSource("word/document.xml"));
// word/_rels/document.xml.rels

console.log(resolveRelationshipTarget(
  "word/document.xml",
  "../custom/metadata.xml",
));
// { partName: "custom/metadata.xml", fragment: null }

const relationshipBytes = writeRelationships(relationships);
```

Internal target resolution rejects root escapes, absolute URIs, encoded
traversal, and encoded path separators. Whole-package validation additionally
rejects relationships that target package metadata or a relationships part.
External targets are represented explicitly with `targetMode: "external"` and
have `resolvedTarget: null`.

## Resource limits and errors

Archive and XML limits are enabled by default and can be tightened for a
particular workload.

| Limit | Default |
| --- | ---: |
| Compressed archive size | 50 MiB |
| Total expanded size | 250 MiB |
| Part count | 10,000 |
| Expanded size of one part | 64 MiB |
| XML input/output size | 16 MiB |
| XML nesting depth | 256 |
| Attributes per element | 1,024 |
| XML tokens | 1,000,000 |

```ts
const pkg = await readOoxmlArchive(bytes, {
  maxCompressedBytes: 10 * 1024 * 1024,
  maxUncompressedBytes: 40 * 1024 * 1024,
  maxEntries: 2_000,
  maxPartBytes: 8 * 1024 * 1024,
});

const graph = readOoxmlPackageGraph(pkg, {
  xmlLimits: {
    maxXmlBytes: 4 * 1024 * 1024,
    maxDepth: 128,
  },
});
```

Failures use typed errors with stable machine-readable codes:

- `OoxmlArchiveError` includes `code`, optional `partName`, and `cause`.
- `OoxmlXmlError` includes `code`, optional `offset`, `line`, `column`, and
  `cause`.
- `OoxmlPackageError` includes `code`, optional `partName`,
  `relationshipId`, and `cause`.

```ts
import { OoxmlArchiveError, readOoxmlArchive } from "@msheet/ooxml";

try {
  await readOoxmlArchive(untrustedBytes);
} catch (error) {
  if (error instanceof OoxmlArchiveError) {
    console.error(error.code, error.partName, error.message);
  }
  throw error;
}
```

## Archive profile

The reader accepts standard single-disk ZIP archives using stored or DEFLATE
compression. It validates central- and local-directory agreement, sizes, data
descriptors, and CRC-32 values. It rejects encrypted entries, unsafe or
case-folded duplicate part names, unsupported compression methods, multi-disk
archives, and ZIP64 archives.

The writer uses DEFLATE compression with stable part ordering and timestamps.
Archive creation and writing snapshot caller-owned bytes so later mutations do
not race asynchronous work.

## Unknown parts and round trips

`OoxmlPackage` carries every part as bytes and does not reinterpret ordinary or
unknown parts. If an untouched part is copied into a new package, its part
bytes remain unchanged.

XML tokenization is semantic, not byte preserving. Parsing and reserializing an
unknown XML vocabulary can change prefixes, declaration details, attribute
order, comments, or other lexical choices. Use the deterministic writer for
parts whose schema you own; preserve unknown parts as bytes when lossless
retention matters.

## API overview

| Area | Main exports |
| --- | --- |
| Archives | `createOoxmlPackage`, `readOoxmlArchive`, `writeOoxmlArchive` |
| Archive policy | `DEFAULT_OOXML_LIMITS`, `resolveOoxmlLimits`, `OoxmlArchiveError` |
| XML reading | `tokenizeXml`, `OoxmlXmlError` |
| XML writing | `serializeXml`, `writeXml`, `escapeXmlText`, `escapeXmlAttribute` |
| XML policy | `DEFAULT_OOXML_XML_LIMITS`, `resolveOoxmlXmlLimits` |
| Content types | `createContentTypeRegistry`, `parseContentTypes`, `writeContentTypes`, `registerDefaultContentType`, `registerOverrideContentType`, `resolvePartContentType` |
| Relationships | `createRelationshipSet`, `addRelationship`, `nextRelationshipId`, `parseRelationships`, `writeRelationships`, `resolveRelationshipTarget` |
| Part naming | `isRelationshipPartName`, `relationshipPartNameForSource`, `sourcePartNameForRelationshipPart` |
| Package graph | `readOoxmlPackageGraph`, `validateOoxmlPackageGraph` |

The package also exports the corresponding TypeScript types, error-code unions,
namespace URIs, content-type constants, and standard metadata part names.

## Scope

`@msheet/ooxml` owns format-neutral infrastructure only. It does not interpret:

- WordprocessingML paragraphs, runs, styles, or revisions;
- SpreadsheetML cells, formulas, tables, charts, or PivotTables;
- PresentationML slides, layouts, themes, or animations;
- application-specific extension elements.

Schema-specific packages can build on this layer while keeping their own model,
compatibility policy, and unknown-content behavior.

## Development

From the msheet repository root:

```sh
npm --workspace @msheet/ooxml run build
npm --workspace @msheet/ooxml run test
```

The focused suite covers archive hardening, XML parsing and writing, content
types, relationships, and package-graph validation. The external corpus lane
also tokenizes and validates the complete OPC graph of pinned XLSX fixtures
produced by LibreOffice, Microsoft Excel/Apache POI, and Google Sheets.
