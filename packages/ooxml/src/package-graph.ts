import type { OoxmlPackage } from "./archive-types";
import {
  createContentTypeRegistry,
  parseContentTypes,
  resolvePartContentType,
} from "./content-types";
import {
  assertOpcPartName,
  isRelationshipPartName,
  relationshipPartNameForSource,
  sourcePartNameForRelationshipPart,
} from "./opc-part-names";
import {
  CONTENT_TYPES_PART_NAME,
  OoxmlPackageError,
  RELATIONSHIPS_CONTENT_TYPE,
  type OoxmlPackageGraph,
  type OoxmlPackageGraphOptions,
} from "./opc-types";
import {
  createRelationshipSet,
  parseRelationships,
  resolveRelationshipTarget,
} from "./relationships";

export function validateOoxmlPackageGraph(
  pkg: OoxmlPackage,
  graph: OoxmlPackageGraph,
): void {
  if (!pkg.parts.has(CONTENT_TYPES_PART_NAME)) {
    throw new OoxmlPackageError(
      "missing-content-types",
      "The package does not contain [Content_Types].xml.",
      CONTENT_TYPES_PART_NAME,
    );
  }

  const normalizedContentTypes = createContentTypeRegistry({
    defaults: graph.contentTypes.defaults,
    overrides: graph.contentTypes.overrides,
  });
  if (
    normalizedContentTypes.defaults.size !== graph.contentTypes.defaults.size
    || normalizedContentTypes.overrides.size !== graph.contentTypes.overrides.size
    || [...normalizedContentTypes.defaults].some(
      ([extension, contentType]) => graph.contentTypes.defaults.get(extension) !== contentType,
    )
    || [...normalizedContentTypes.overrides].some(
      ([partName, contentType]) => graph.contentTypes.overrides.get(partName) !== contentType,
    )
  ) {
    throw new OoxmlPackageError(
      "invalid-content-types",
      "The package graph contains non-normalized content-type registrations.",
      CONTENT_TYPES_PART_NAME,
    );
  }

  for (const partName of pkg.parts.keys()) assertOpcPartName(partName);
  for (const partName of graph.contentTypeByPart.keys()) {
    if (partName === CONTENT_TYPES_PART_NAME || !pkg.parts.has(partName)) {
      throw new OoxmlPackageError(
        "invalid-content-types",
        `The package graph contains a content type for an unknown part: ${JSON.stringify(partName)}.`,
        partName,
      );
    }
  }
  for (const overridePartName of graph.contentTypes.overrides.keys()) {
    if (!pkg.parts.has(overridePartName)) {
      throw new OoxmlPackageError(
        "invalid-content-types",
        `A content-type override references a missing part: ${JSON.stringify(overridePartName)}.`,
        CONTENT_TYPES_PART_NAME,
      );
    }
  }

  for (const [partName] of pkg.parts) {
    if (partName === CONTENT_TYPES_PART_NAME) continue;
    const contentType = resolvePartContentType(graph.contentTypes, partName);
    if (contentType === undefined) {
      throw new OoxmlPackageError(
        "missing-content-type",
        `No content type is registered for ${JSON.stringify(partName)}.`,
        partName,
      );
    }
    if (graph.contentTypeByPart.get(partName) !== contentType) {
      throw new OoxmlPackageError(
        "invalid-content-types",
        `The package graph has a stale content type for ${JSON.stringify(partName)}.`,
        partName,
      );
    }
    if (isRelationshipPartName(partName) && contentType !== RELATIONSHIPS_CONTENT_TYPE) {
      throw new OoxmlPackageError(
        "invalid-content-types",
        `The relationships part has an invalid content type: ${JSON.stringify(partName)}.`,
        partName,
      );
    }
  }

  for (const [sourcePartName, set] of graph.relationshipsBySource) {
    if (set.sourcePartName !== sourcePartName) {
      throw new OoxmlPackageError(
        "invalid-relationship",
        "A relationships map key does not match its relationship set source.",
        sourcePartName ?? undefined,
      );
    }
    if (sourcePartName !== null) {
      if (!pkg.parts.has(sourcePartName)) {
        throw new OoxmlPackageError(
          "orphan-relationship-part",
          `A relationships part has a missing source: ${JSON.stringify(sourcePartName)}.`,
          sourcePartName,
        );
      }
      if (isRelationshipPartName(sourcePartName) || sourcePartName === CONTENT_TYPES_PART_NAME) {
        throw new OoxmlPackageError(
          "invalid-relationship",
          `The part cannot own relationships: ${JSON.stringify(sourcePartName)}.`,
          sourcePartName,
        );
      }
    }

    const relationshipPartName = relationshipPartNameForSource(sourcePartName);
    if (!pkg.parts.has(relationshipPartName)) {
      throw new OoxmlPackageError(
        "orphan-relationship-part",
        `The graph references a missing relationships part: ${JSON.stringify(relationshipPartName)}.`,
        relationshipPartName,
      );
    }

    createRelationshipSet(
      sourcePartName,
      set.relationships.map((relationship) => ({
        id: relationship.id,
        type: relationship.type,
        target: relationship.target,
        targetMode: relationship.targetMode,
      })),
    );
    const ids = new Set<string>();
    for (const relationship of set.relationships) {
      if (ids.has(relationship.id)) {
        throw new OoxmlPackageError(
          "duplicate-relationship-id",
          `The relationship ID ${JSON.stringify(relationship.id)} is duplicated.`,
          relationshipPartName,
          relationship.id,
        );
      }
      ids.add(relationship.id);
      if (relationship.targetMode === "external") {
        if (relationship.resolvedTarget !== null) {
          throw new OoxmlPackageError(
            "invalid-relationship",
            "An external relationship cannot have a resolved package target.",
            relationshipPartName,
            relationship.id,
          );
        }
        continue;
      }

      const resolved = resolveRelationshipTarget(
        sourcePartName,
        relationship.target,
        relationship.id,
      );
      if (
        relationship.resolvedTarget?.partName !== resolved.partName
        || relationship.resolvedTarget.fragment !== resolved.fragment
      ) {
        throw new OoxmlPackageError(
          "invalid-relationship",
          "An internal relationship has stale resolved-target metadata.",
          relationshipPartName,
          relationship.id,
        );
      }
      if (
        isRelationshipPartName(resolved.partName)
        || resolved.partName === CONTENT_TYPES_PART_NAME
      ) {
        throw new OoxmlPackageError(
          "invalid-relationship",
          "A relationship cannot target package metadata or another relationships part.",
          relationshipPartName,
          relationship.id,
        );
      }
      if (!pkg.parts.has(resolved.partName)) {
        throw new OoxmlPackageError(
          "dangling-relationship",
          `The relationship target is missing: ${JSON.stringify(resolved.partName)}.`,
          relationshipPartName,
          relationship.id,
        );
      }
    }
  }

  for (const partName of pkg.parts.keys()) {
    if (!isRelationshipPartName(partName)) continue;
    const sourcePartName = sourcePartNameForRelationshipPart(partName);
    if (!graph.relationshipsBySource.has(sourcePartName)) {
      throw new OoxmlPackageError(
        "orphan-relationship-part",
        `The relationships part is missing from the graph: ${JSON.stringify(partName)}.`,
        partName,
      );
    }
  }
}

export function readOoxmlPackageGraph(
  pkg: OoxmlPackage,
  options: OoxmlPackageGraphOptions = {},
): OoxmlPackageGraph {
  const contentTypesBytes = pkg.parts.get(CONTENT_TYPES_PART_NAME);
  if (!contentTypesBytes) {
    throw new OoxmlPackageError(
      "missing-content-types",
      "The package does not contain [Content_Types].xml.",
      CONTENT_TYPES_PART_NAME,
    );
  }
  const contentTypes = parseContentTypes(contentTypesBytes, options.xmlLimits);
  const contentTypeByPart = new Map<string, string>();
  const relationshipsBySource = new Map<
    string | null,
    ReturnType<typeof parseRelationships>
  >();

  for (const [partName, bytes] of pkg.parts) {
    if (partName === CONTENT_TYPES_PART_NAME) continue;
    const contentType = resolvePartContentType(contentTypes, partName);
    if (contentType !== undefined) contentTypeByPart.set(partName, contentType);
    if (!isRelationshipPartName(partName)) continue;

    const sourcePartName = sourcePartNameForRelationshipPart(partName);
    if (sourcePartName !== null && !pkg.parts.has(sourcePartName)) {
      throw new OoxmlPackageError(
        "orphan-relationship-part",
        `The relationships part has a missing source: ${JSON.stringify(sourcePartName)}.`,
        partName,
      );
    }
    try {
      relationshipsBySource.set(
        sourcePartName,
        parseRelationships(bytes, sourcePartName, options.xmlLimits),
      );
    } catch (cause) {
      if (cause instanceof OoxmlPackageError) {
        throw new OoxmlPackageError(
          cause.code,
          cause.message,
          partName,
          cause.relationshipId,
          { cause },
        );
      }
      throw cause;
    }
  }

  const graph: OoxmlPackageGraph = {
    ignoredRelationships: [...relationshipsBySource.values()].flatMap(set => set.ignoredRelationships),
    contentTypes,
    contentTypeByPart,
    relationshipsBySource,
  };
  validateOoxmlPackageGraph(pkg, graph);
  return graph;
}
