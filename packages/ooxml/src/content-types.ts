import { assertOpcPartName, getPartExtension } from "./opc-part-names";
import {
  CONTENT_TYPES_NAMESPACE_URI,
  CONTENT_TYPES_PART_NAME,
  OoxmlPackageError,
  type CreateContentTypeRegistryOptions,
  type OoxmlContentTypeRegistry,
} from "./opc-types";
import { tokenizeXml } from "./xml-parser";
import { writeXml } from "./xml-writer";
import { OoxmlXmlError, type OoxmlXmlLimits, type XmlStartElementToken } from "./xml-types";

const MEDIA_TYPE_TOKEN = /^[!#$%&'*+.^_`|~0-9A-Za-z-]+$/;
const EXTENSION = /^[A-Za-z0-9][A-Za-z0-9_-]*$/;

function normalizeExtension(extension: string): string {
  if (!EXTENSION.test(extension)) {
    throw new OoxmlPackageError(
      "invalid-content-types",
      `The content-type extension is invalid: ${JSON.stringify(extension)}.`,
      CONTENT_TYPES_PART_NAME,
    );
  }
  return extension.toLowerCase();
}

function assertContentType(contentType: string): void {
  if (contentType.trim() !== contentType) {
    throw new OoxmlPackageError(
      "invalid-content-types",
      `The content type is invalid: ${JSON.stringify(contentType)}.`,
      CONTENT_TYPES_PART_NAME,
    );
  }
  const [mediaType, ...parameters] = contentType.split(";");
  const pieces = mediaType.split("/");
  const validMediaType = pieces.length === 2
    && pieces.every((piece) => MEDIA_TYPE_TOKEN.test(piece));
  const validParameters = parameters.every((parameter) => {
    const equals = parameter.indexOf("=");
    if (equals < 1) return false;
    const name = parameter.slice(0, equals).trim();
    const value = parameter.slice(equals + 1).trim();
    return MEDIA_TYPE_TOKEN.test(name)
      && (
        MEDIA_TYPE_TOKEN.test(value)
        || (/^"[^"\r\n]*"$/).test(value)
      );
  });
  if (!validMediaType || !validParameters) {
    throw new OoxmlPackageError(
      "invalid-content-types",
      `The content type is invalid: ${JSON.stringify(contentType)}.`,
      CONTENT_TYPES_PART_NAME,
    );
  }
}

function normalizeOverridePartName(partName: string): string {
  const storageName = partName.startsWith("/") ? partName.slice(1) : partName;
  assertOpcPartName(storageName);
  if (storageName === CONTENT_TYPES_PART_NAME) {
    throw new OoxmlPackageError(
      "invalid-content-types",
      "The content-types stream is not an addressable package part.",
      CONTENT_TYPES_PART_NAME,
    );
  }
  return storageName;
}

function findCaseFoldedKey(
  map: ReadonlyMap<string, string>,
  key: string,
): string | undefined {
  const folded = key.normalize("NFC").toLowerCase();
  for (const candidate of map.keys()) {
    if (candidate.normalize("NFC").toLowerCase() === folded) return candidate;
  }
  return undefined;
}

function addDefault(
  defaults: Map<string, string>,
  extension: string,
  contentType: string,
): void {
  const normalized = normalizeExtension(extension);
  assertContentType(contentType);
  const existing = defaults.get(normalized);
  if (existing !== undefined) {
    throw new OoxmlPackageError(
      "duplicate-content-type",
      `The extension ${JSON.stringify(extension)} is registered more than once.`,
      CONTENT_TYPES_PART_NAME,
    );
  }
  defaults.set(normalized, contentType);
}

function addOverride(
  overrides: Map<string, string>,
  partName: string,
  contentType: string,
): void {
  const normalized = normalizeOverridePartName(partName);
  assertContentType(contentType);
  const existing = findCaseFoldedKey(overrides, normalized);
  if (existing !== undefined) {
    throw new OoxmlPackageError(
      "duplicate-content-type",
      `The part ${JSON.stringify(partName)} is registered more than once.`,
      CONTENT_TYPES_PART_NAME,
    );
  }
  overrides.set(normalized, contentType);
}

export function createContentTypeRegistry(
  options: CreateContentTypeRegistryOptions = {},
): OoxmlContentTypeRegistry {
  const defaults = new Map<string, string>();
  const overrides = new Map<string, string>();
  for (const [extension, contentType] of options.defaults ?? []) {
    addDefault(defaults, extension, contentType);
  }
  for (const [partName, contentType] of options.overrides ?? []) {
    addOverride(overrides, partName, contentType);
  }
  return { defaults, overrides };
}

export function registerDefaultContentType(
  registry: OoxmlContentTypeRegistry,
  extension: string,
  contentType: string,
): OoxmlContentTypeRegistry {
  const normalized = normalizeExtension(extension);
  assertContentType(contentType);
  const existing = registry.defaults.get(normalized);
  if (existing === contentType) return registry;
  if (existing !== undefined) {
    throw new OoxmlPackageError(
      "duplicate-content-type",
      `The extension ${JSON.stringify(extension)} already has a different content type.`,
      CONTENT_TYPES_PART_NAME,
    );
  }
  return createContentTypeRegistry({
    defaults: [...registry.defaults, [normalized, contentType]],
    overrides: registry.overrides,
  });
}

export function registerOverrideContentType(
  registry: OoxmlContentTypeRegistry,
  partName: string,
  contentType: string,
): OoxmlContentTypeRegistry {
  const normalized = normalizeOverridePartName(partName);
  assertContentType(contentType);
  const existingKey = findCaseFoldedKey(registry.overrides, normalized);
  if (existingKey !== undefined && registry.overrides.get(existingKey) === contentType) {
    return registry;
  }
  if (existingKey !== undefined) {
    throw new OoxmlPackageError(
      "duplicate-content-type",
      `The part ${JSON.stringify(partName)} already has a different content type.`,
      CONTENT_TYPES_PART_NAME,
    );
  }
  return createContentTypeRegistry({
    defaults: registry.defaults,
    overrides: [...registry.overrides, [normalized, contentType]],
  });
}

export function resolvePartContentType(
  registry: OoxmlContentTypeRegistry,
  partName: string,
): string | undefined {
  assertOpcPartName(partName);
  const exact = registry.overrides.get(partName);
  if (exact !== undefined) return exact;
  const foldedOverride = findCaseFoldedKey(registry.overrides, partName);
  if (foldedOverride !== undefined) return registry.overrides.get(foldedOverride);
  const extension = getPartExtension(partName);
  return extension === null ? undefined : registry.defaults.get(extension);
}

function exactAttributes(
  token: XmlStartElementToken,
  requiredNames: readonly string[],
): ReadonlyMap<string, string> {
  const required = new Set(requiredNames);
  const values = new Map<string, string>();
  for (const attribute of token.attributes) {
    if (attribute.name.namespaceUri !== null || !required.has(attribute.name.localName)) {
      throw new OoxmlPackageError(
        "invalid-content-types",
        `Unexpected attribute ${JSON.stringify(attribute.name.qualifiedName)}.`,
        CONTENT_TYPES_PART_NAME,
      );
    }
    values.set(attribute.name.localName, attribute.value);
  }
  if (values.size !== required.size) {
    throw new OoxmlPackageError(
      "invalid-content-types",
      `The ${token.name.localName} element is missing a required attribute.`,
      CONTENT_TYPES_PART_NAME,
    );
  }
  return values;
}

function requiredAttribute(
  attributes: ReadonlyMap<string, string>,
  name: string,
): string {
  const value = attributes.get(name);
  if (value === undefined) {
    throw new OoxmlPackageError(
      "invalid-content-types",
      `The content-types element is missing ${JSON.stringify(name)}.`,
      CONTENT_TYPES_PART_NAME,
    );
  }
  return value;
}

export function parseContentTypes(
  input: string | ArrayBuffer | Uint8Array,
  xmlLimits?: OoxmlXmlLimits,
): OoxmlContentTypeRegistry {
  const defaults: Array<readonly [string, string]> = [];
  const overrides: Array<readonly [string, string]> = [];
  let depth = 0;
  let rootSeen = false;

  try {
    for (const token of tokenizeXml(input, xmlLimits)) {
      if (
        token.type === "declaration"
        || token.type === "comment"
        || token.type === "processing-instruction"
      ) {
        continue;
      }
      if (token.type === "text") {
        if (token.value.trim().length > 0 || depth >= 2) {
          throw new OoxmlPackageError(
            "invalid-content-types",
            "The content-types stream contains unexpected text.",
            CONTENT_TYPES_PART_NAME,
          );
        }
        continue;
      }
      if (token.type === "cdata") {
        throw new OoxmlPackageError(
          "invalid-content-types",
          "CDATA is not allowed in the content-types stream.",
          CONTENT_TYPES_PART_NAME,
        );
      }
      if (token.type === "end-element") {
        depth -= 1;
        continue;
      }

      if (depth === 0) {
        if (
          rootSeen
          || token.name.localName !== "Types"
          || token.name.namespaceUri !== CONTENT_TYPES_NAMESPACE_URI
          || token.attributes.length > 0
        ) {
          throw new OoxmlPackageError(
            "invalid-content-types",
            "The content-types stream has an invalid root element.",
            CONTENT_TYPES_PART_NAME,
          );
        }
        rootSeen = true;
      } else if (depth === 1) {
        if (token.name.namespaceUri !== CONTENT_TYPES_NAMESPACE_URI) {
          throw new OoxmlPackageError(
            "invalid-content-types",
            "A content-type registration uses the wrong namespace.",
            CONTENT_TYPES_PART_NAME,
          );
        }
        if (token.name.localName === "Default") {
          const attributes = exactAttributes(token, ["Extension", "ContentType"]);
          defaults.push([
            requiredAttribute(attributes, "Extension"),
            requiredAttribute(attributes, "ContentType"),
          ]);
        } else if (token.name.localName === "Override") {
          const attributes = exactAttributes(token, ["PartName", "ContentType"]);
          const partName = requiredAttribute(attributes, "PartName");
          if (!partName.startsWith("/") || partName.startsWith("//")) {
            throw new OoxmlPackageError(
              "invalid-content-types",
              "Override PartName values must be absolute package part names.",
              CONTENT_TYPES_PART_NAME,
            );
          }
          overrides.push([partName, requiredAttribute(attributes, "ContentType")]);
        } else {
          throw new OoxmlPackageError(
            "invalid-content-types",
            `Unexpected content-types element ${JSON.stringify(token.name.qualifiedName)}.`,
            CONTENT_TYPES_PART_NAME,
          );
        }
      } else {
        throw new OoxmlPackageError(
          "invalid-content-types",
          "Content-type registration elements cannot contain child elements.",
          CONTENT_TYPES_PART_NAME,
        );
      }
      depth += 1;
    }
    if (!rootSeen) {
      throw new OoxmlPackageError(
        "invalid-content-types",
        "The content-types stream does not contain a Types root element.",
        CONTENT_TYPES_PART_NAME,
      );
    }
  } catch (cause) {
    if (cause instanceof OoxmlPackageError) throw cause;
    if (cause instanceof OoxmlXmlError) {
      throw new OoxmlPackageError(
        "invalid-content-types",
        `The content-types stream is not valid XML: ${cause.message}`,
        CONTENT_TYPES_PART_NAME,
        undefined,
        { cause },
      );
    }
    throw cause;
  }

  return createContentTypeRegistry({ defaults, overrides });
}

export function writeContentTypes(
  registry: OoxmlContentTypeRegistry,
  xmlLimits?: OoxmlXmlLimits,
): Uint8Array {
  const normalized = createContentTypeRegistry({
    defaults: registry.defaults,
    overrides: registry.overrides,
  });
  const children = [
    ...[...normalized.defaults]
      .sort(([left], [right]) => left < right ? -1 : left > right ? 1 : 0)
      .map(([extension, contentType]) => ({
        type: "element" as const,
        name: { localName: "Default", namespaceUri: CONTENT_TYPES_NAMESPACE_URI },
        attributes: [
          { name: { localName: "Extension" }, value: extension },
          { name: { localName: "ContentType" }, value: contentType },
        ],
      })),
    ...[...normalized.overrides]
      .sort(([left], [right]) => left < right ? -1 : left > right ? 1 : 0)
      .map(([partName, contentType]) => ({
        type: "element" as const,
        name: { localName: "Override", namespaceUri: CONTENT_TYPES_NAMESPACE_URI },
        attributes: [
          { name: { localName: "PartName" }, value: `/${partName}` },
          { name: { localName: "ContentType" }, value: contentType },
        ],
      })),
  ];

  return writeXml({
    type: "element",
    name: { localName: "Types", namespaceUri: CONTENT_TYPES_NAMESPACE_URI },
    children,
  }, { limits: xmlLimits });
}
