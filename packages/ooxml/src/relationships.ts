import { assertOpcPartName, relationshipPartNameForSource } from "./opc-part-names";
import {
  OoxmlPackageError,
  RELATIONSHIPS_NAMESPACE_URI,
  type OoxmlIgnoredRelationship,
  type OoxmlRelationship,
  type OoxmlRelationshipInput,
  type OoxmlRelationshipSet,
  type OoxmlResolvedRelationshipTarget,
} from "./opc-types";
import { isValidXmlNcName, tokenizeXml } from "./xml-parser";
import { writeXml } from "./xml-writer";
import { OoxmlXmlError, type OoxmlXmlLimits, type XmlStartElementToken } from "./xml-types";

function assertValidPercentEncoding(value: string, relationshipId?: string): void {
  for (let index = value.indexOf("%"); index >= 0; index = value.indexOf("%", index + 1)) {
    if (!/^[0-9A-Fa-f]{2}$/.test(value.slice(index + 1, index + 3))) {
      throw new OoxmlPackageError(
        "unsafe-relationship-target",
        "A relationship target contains invalid percent encoding.",
        undefined,
        relationshipId,
      );
    }
  }
}

function assertRelationshipType(type: string, relationshipId?: string): void {
  if (
    !/^[A-Za-z][A-Za-z0-9+.-]*:.+$/.test(type)
    || /[\u0000-\u0020\\]/.test(type)
  ) {
    throw new OoxmlPackageError(
      "invalid-relationship",
      `The relationship type must be an absolute URI: ${JSON.stringify(type)}.`,
      undefined,
      relationshipId,
    );
  }
  assertValidPercentEncoding(type, relationshipId);
}

function assertExternalTarget(target: string, relationshipId?: string): void {
  if (target.length === 0 || /[\u0000-\u001f]/.test(target)) {
    throw new OoxmlPackageError(
      "unsafe-relationship-target",
      `The external relationship target is invalid: ${JSON.stringify(target)}.`,
      undefined,
      relationshipId,
    );
  }
}

function splitInternalTarget(target: string, relationshipId?: string): {
  path: string;
  fragment: string | null;
} {
  const hash = target.indexOf("#");
  const path = hash < 0 ? target : target.slice(0, hash);
  const fragment = hash < 0 ? null : target.slice(hash + 1);
  if (fragment?.includes("#")) {
    throw new OoxmlPackageError(
      "unsafe-relationship-target",
      "An internal relationship target contains more than one fragment delimiter.",
      undefined,
      relationshipId,
    );
  }
  if (path.includes("?")) {
    throw new OoxmlPackageError(
      "unsafe-relationship-target",
      "Internal relationship targets cannot contain a query component.",
      undefined,
      relationshipId,
    );
  }
  if (fragment !== null) {
    if (/[\u0000-\u001f]/.test(fragment)) {
      throw new OoxmlPackageError(
        "unsafe-relationship-target",
        "The relationship fragment is invalid.",
        undefined,
        relationshipId,
      );
    }
  }
  return { path, fragment };
}

export function resolveRelationshipTarget(
  sourcePartName: string | null,
  target: string,
  relationshipId?: string,
): OoxmlResolvedRelationshipTarget {
  if (sourcePartName !== null) assertOpcPartName(sourcePartName);
  const { path, fragment } = splitInternalTarget(target, relationshipId);
  if (path === "") {
    if (sourcePartName === null || fragment === null) {
      throw new OoxmlPackageError(
        "unsafe-relationship-target",
        "An internal relationship target must resolve to a package part.",
        sourcePartName ?? undefined,
        relationshipId,
      );
    }
    return { partName: sourcePartName, fragment };
  }
  if (
    path.startsWith("//")
    || /^[A-Za-z][A-Za-z0-9+.-]*:/.test(path)
    || /[\u0000-\u0020\\]/.test(path)
  ) {
    throw new OoxmlPackageError(
      "unsafe-relationship-target",
      `The internal relationship target is unsafe: ${JSON.stringify(target)}.`,
      sourcePartName ?? undefined,
      relationshipId,
    );
  }
  assertValidPercentEncoding(path, relationshipId);

  const segments = path.startsWith("/")
    ? []
    : sourcePartName === null
      ? []
      : sourcePartName.slice(0, sourcePartName.lastIndexOf("/") + 1)
        .split("/")
        .filter((segment) => segment.length > 0);
  const targetSegments = (path.startsWith("/") ? path.slice(1) : path).split("/");
  for (const rawSegment of targetSegments) {
    if (rawSegment.length === 0) {
      throw new OoxmlPackageError(
        "unsafe-relationship-target",
        "An internal relationship target contains an empty path segment.",
        sourcePartName ?? undefined,
        relationshipId,
      );
    }
    let decoded: string;
    try {
      decoded = decodeURIComponent(rawSegment);
    } catch (cause) {
      throw new OoxmlPackageError(
        "unsafe-relationship-target",
        "An internal relationship target contains invalid encoding.",
        sourcePartName ?? undefined,
        relationshipId,
        { cause },
      );
    }
    if ((decoded === "." || decoded === "..") && rawSegment !== decoded) {
      throw new OoxmlPackageError(
        "unsafe-relationship-target",
        "An internal relationship target contains an encoded dot segment.",
        sourcePartName ?? undefined,
        relationshipId,
      );
    }
    if (decoded === ".") continue;
    if (decoded === "..") {
      if (segments.length === 0) {
        throw new OoxmlPackageError(
          "unsafe-relationship-target",
          "An internal relationship target escapes the package root.",
          sourcePartName ?? undefined,
          relationshipId,
        );
      }
      segments.pop();
      continue;
    }
    if (decoded.includes("/") || decoded.includes("\\") || /[\u0000-\u001f]/.test(decoded)) {
      throw new OoxmlPackageError(
        "unsafe-relationship-target",
        "An internal relationship target contains an encoded path separator.",
        sourcePartName ?? undefined,
        relationshipId,
      );
    }
    segments.push(rawSegment);
  }

  const partName = segments.join("/");
  assertOpcPartName(partName);
  return { partName, fragment };
}

function assertRelationshipId(id: string): void {
  if (!isValidXmlNcName(id)) {
    throw new OoxmlPackageError(
      "invalid-relationship",
      `The relationship ID is not a valid XML ID: ${JSON.stringify(id)}.`,
      undefined,
      id,
    );
  }
}

function normalizeRelationship(
  sourcePartName: string | null,
  input: OoxmlRelationshipInput,
  id: string,
): OoxmlRelationship {
  assertRelationshipId(id);
  assertRelationshipType(input.type, id);
  const targetMode = input.targetMode ?? "internal";
  if (targetMode === "external") {
    assertExternalTarget(input.target, id);
    return {
      id,
      type: input.type,
      target: input.target,
      targetMode,
      resolvedTarget: null,
    };
  }
  if (targetMode !== "internal") {
    throw new OoxmlPackageError(
      "invalid-relationship",
      `Unknown relationship target mode: ${JSON.stringify(targetMode)}.`,
      sourcePartName ?? undefined,
      id,
    );
  }
  return {
    id,
    type: input.type,
    target: input.target,
    targetMode,
    resolvedTarget: resolveRelationshipTarget(sourcePartName, input.target, id),
  };
}

export function nextRelationshipId(
  relationships: Iterable<Pick<OoxmlRelationship, "id">>,
): string {
  const used = new Set(Array.from(relationships, (relationship) => relationship.id));
  for (let candidate = 1; candidate <= used.size + 1; candidate += 1) {
    const id = `rId${candidate}`;
    if (!used.has(id)) return id;
  }
  return `rId${used.size + 1}`;
}

export function createRelationshipSet(
  sourcePartName: string | null,
  relationships: Iterable<OoxmlRelationshipInput> = [],
): OoxmlRelationshipSet {
  if (sourcePartName !== null) {
    assertOpcPartName(sourcePartName);
    relationshipPartNameForSource(sourcePartName);
  }
  let set: OoxmlRelationshipSet = { sourcePartName, relationships: [] };
  for (const relationship of relationships) {
    set = addRelationship(set, relationship);
  }
  return set;
}

export function addRelationship(
  set: OoxmlRelationshipSet,
  input: OoxmlRelationshipInput,
): OoxmlRelationshipSet {
  const id = input.id ?? nextRelationshipId(set.relationships);
  if (set.relationships.some((relationship) => relationship.id === id)) {
    throw new OoxmlPackageError(
      "duplicate-relationship-id",
      `The relationship ID ${JSON.stringify(id)} is already in use.`,
      set.sourcePartName ?? undefined,
      id,
    );
  }
  const relationship = normalizeRelationship(set.sourcePartName, input, id);
  return {
    sourcePartName: set.sourcePartName,
    relationships: [...set.relationships, relationship],
  };
}

function exactRelationshipAttributes(
  token: XmlStartElementToken,
  onIgnored: (missingAttributes: readonly string[]) => void,
): OoxmlRelationshipInput | null {
  const allowed = new Set(["Id", "Type", "Target", "TargetMode"]);
  const values = new Map<string, string>();
  for (const attribute of token.attributes) {
    if (attribute.name.namespaceUri !== null || !allowed.has(attribute.name.localName)) {
      throw new OoxmlPackageError(
        "invalid-relationship",
        `Unexpected relationship attribute ${JSON.stringify(attribute.name.qualifiedName)}.`,
      );
    }
    values.set(attribute.name.localName, attribute.value);
  }
  const id = values.get("Id");
  const type = values.get("Type");
  const target = values.get("Target");
  if (id === undefined || type === undefined || target === undefined) {
    onIgnored(["Id", "Type", "Target"].filter(name => !values.has(name)));
    return null;
  }
  const serializedMode = values.get("TargetMode");
  if (
    serializedMode !== undefined
    && serializedMode !== "Internal"
    && serializedMode !== "External"
  ) {
    throw new OoxmlPackageError(
      "invalid-relationship",
      `The relationship TargetMode is invalid: ${JSON.stringify(serializedMode)}.`,
      undefined,
      id,
    );
  }
  return {
    id,
    type,
    target,
    ...(serializedMode === undefined
      ? {}
      : { targetMode: serializedMode === "External" ? "external" : "internal" }),
  };
}

export function parseRelationships(
  input: string | ArrayBuffer | Uint8Array,
  sourcePartName: string | null,
  xmlLimits?: OoxmlXmlLimits,
): OoxmlRelationshipSet & { readonly ignoredRelationships: readonly OoxmlIgnoredRelationship[] } {
  const relationships: OoxmlRelationshipInput[] = [];
  const ignoredRelationships: OoxmlIgnoredRelationship[] = [];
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
            "invalid-relationship",
            "A relationships part contains unexpected text.",
          );
        }
        continue;
      }
      if (token.type === "cdata") {
        throw new OoxmlPackageError(
          "invalid-relationship",
          "CDATA is not allowed in a relationships part.",
        );
      }
      if (token.type === "end-element") {
        depth -= 1;
        continue;
      }

      if (depth === 0) {
        if (
          rootSeen
          || token.name.localName !== "Relationships"
          || token.name.namespaceUri !== RELATIONSHIPS_NAMESPACE_URI
          || token.attributes.length > 0
        ) {
          throw new OoxmlPackageError(
            "invalid-relationship",
            "The relationships part has an invalid root element.",
          );
        }
        rootSeen = true;
      } else if (depth === 1) {
        if (
          token.name.localName !== "Relationship"
          || token.name.namespaceUri !== RELATIONSHIPS_NAMESPACE_URI
        ) {
          throw new OoxmlPackageError(
            "invalid-relationship",
            `Unexpected relationships element ${JSON.stringify(token.name.qualifiedName)}.`,
          );
        }
        const relationship = exactRelationshipAttributes(token, missingAttributes => {
          ignoredRelationships.push({sourcePartName, missingAttributes});
        });
        if (relationship) relationships.push(relationship);
      } else {
        throw new OoxmlPackageError(
          "invalid-relationship",
          "Relationship elements cannot contain child elements.",
        );
      }
      depth += 1;
    }
    if (!rootSeen) {
      throw new OoxmlPackageError(
        "invalid-relationship",
        "The relationships part does not contain a Relationships root element.",
      );
    }
  } catch (cause) {
    if (cause instanceof OoxmlPackageError) {
      if (cause.partName !== undefined || sourcePartName === null) throw cause;
      throw new OoxmlPackageError(
        cause.code,
        cause.message,
        sourcePartName,
        cause.relationshipId,
        { cause },
      );
    }
    if (cause instanceof OoxmlXmlError) {
      throw new OoxmlPackageError(
        "invalid-relationship",
        `The relationships part is not valid XML: ${cause.message}`,
        sourcePartName ?? undefined,
        undefined,
        { cause },
      );
    }
    throw cause;
  }

  return {...createRelationshipSet(sourcePartName, relationships), ignoredRelationships};
}

function compareRelationshipIds(left: string, right: string): number {
  const leftMatch = /^rId([1-9][0-9]*)$/.exec(left);
  const rightMatch = /^rId([1-9][0-9]*)$/.exec(right);
  if (leftMatch && rightMatch) {
    const difference = Number(leftMatch[1]) - Number(rightMatch[1]);
    if (Number.isSafeInteger(difference) && difference !== 0) return difference;
  }
  return left < right ? -1 : left > right ? 1 : 0;
}

export function writeRelationships(
  set: OoxmlRelationshipSet,
  xmlLimits?: OoxmlXmlLimits,
): Uint8Array {
  const normalized = createRelationshipSet(
    set.sourcePartName,
    set.relationships.map((relationship) => ({
      id: relationship.id,
      type: relationship.type,
      target: relationship.target,
      targetMode: relationship.targetMode,
    })),
  );
  const children = [...normalized.relationships]
    .sort((left, right) => compareRelationshipIds(left.id, right.id))
    .map((relationship) => ({
      type: "element" as const,
      name: { localName: "Relationship", namespaceUri: RELATIONSHIPS_NAMESPACE_URI },
      attributes: [
        { name: { localName: "Id" }, value: relationship.id },
        { name: { localName: "Type" }, value: relationship.type },
        { name: { localName: "Target" }, value: relationship.target },
        ...(relationship.targetMode === "external"
          ? [{ name: { localName: "TargetMode" }, value: "External" }]
          : []),
      ],
    }));

  return writeXml({
    type: "element",
    name: { localName: "Relationships", namespaceUri: RELATIONSHIPS_NAMESPACE_URI },
    children,
  }, { limits: xmlLimits });
}
