import type { NumericBackend } from "@msheet/core/numeric";
import { computePivotOutput } from "./aggregate";
import type { PivotComputationOutput } from "./computation-job";
import { normalizePivotDefinition } from "./definition";
import {
  computePivotTabularLayout,
  createPivotGeneratedRegion,
  type PivotGeneratedRegion,
} from "./layout";
import type {
  PivotTableDestination,
  PivotTableResultState,
} from "./report";
import { createPivotSemanticLookupIndex } from "./semantic-index";
import type { ResolvedPivotSource } from "./source";
import {
  clonePivotTableSourceSnapshot,
  createPivotTableSourceSnapshot,
} from "./source-snapshot";
import {
  PivotComputationError,
  type ComputePivotResultInput,
  type PivotDefinition,
} from "./types";
import type { PivotTableSourceSnapshot } from "./drill-through";
import {
  cloneValidatedPivotComputationOutput,
  cloneValidatedPivotRecords,
  cloneValidatedPivotSourceField,
} from "./owned-computation-output";

export interface ComputedPivotArtifacts {
  sourceFields: ResolvedPivotSource["fields"];
  sourceSnapshot: PivotTableSourceSnapshot;
  sourceMembers: PivotComputationOutput["sourceMembers"];
  result: PivotComputationOutput["result"];
  semanticIndex: PivotTableResultState["semanticIndex"];
  layout: ReturnType<typeof computePivotTabularLayout>;
  region: PivotGeneratedRegion;
}

export interface PreparedPivotArtifactComputation {
  destination: PivotTableDestination;
  input: ComputePivotResultInput;
  sourceFields: ResolvedPivotSource["fields"];
  sourceSnapshot: PivotTableSourceSnapshot;
}

interface PivotArtifactBuilderOptions {
  locale: string | undefined;
  numericBackend: NumericBackend;
}

export function computePivotArtifacts(
  resolvedSource: ResolvedPivotSource,
  definition: PivotDefinition,
  destination: PivotTableDestination,
  options: PivotArtifactBuilderOptions,
  sourceSnapshot = createPivotTableSourceSnapshot(resolvedSource),
): ComputedPivotArtifacts {
  const prepared = preparePivotArtifactComputation(
    resolvedSource,
    definition,
    destination,
    options,
    sourceSnapshot,
  );
  return completePivotArtifactComputation(
    prepared,
    computePivotOutput(prepared.input),
    options.numericBackend,
  );
}

export function preparePivotArtifactComputation(
  resolvedSource: ResolvedPivotSource,
  definition: PivotDefinition,
  destination: PivotTableDestination,
  options: PivotArtifactBuilderOptions,
  sourceSnapshot = createPivotTableSourceSnapshot(resolvedSource),
): PreparedPivotArtifactComputation {
  const sourceFields = resolvedSource.fields.map((field) => ({
    ...cloneValidatedPivotSourceField(field),
    kind: field.kind,
    sourceColumn: field.sourceColumn,
  }));
  return {
    destination: {
      sheetId: destination.sheetId,
      anchor: { ...destination.anchor },
    },
    input: {
      fields: sourceFields.map(cloneValidatedPivotSourceField),
      records: cloneValidatedPivotRecords(resolvedSource.records),
      definition: normalizePivotDefinition(definition),
      locale: options.locale,
      numericBackend: options.numericBackend,
    },
    sourceFields,
    sourceSnapshot: clonePivotTableSourceSnapshot(sourceSnapshot),
  };
}

export function completePivotArtifactComputation(
  prepared: PreparedPivotArtifactComputation,
  computed: PivotComputationOutput,
  numericBackend: NumericBackend,
): ComputedPivotArtifacts {
  const ownedComputed = cloneValidatedPivotComputationOutput(
    computed,
    numericBackend,
  );
  const sourceFields = ownedComputed.fields.map((field) => {
    const sourceFieldId = field.dateGrouping?.sourceFieldId
      ?? field.numericGrouping?.sourceFieldId
      ?? field.manualGrouping?.sourceFieldId
      ?? field.id;
    const sourceField = prepared.sourceFields.find(
      (candidate) => candidate.id === sourceFieldId,
    );
    if (!sourceField) {
      throw new PivotComputationError(
        "invalidDefinition",
        `Computed pivot field "${field.id}" has no resolved source field.`,
      );
    }
    return {
      ...field,
      kind: field.kind ?? sourceField.kind,
      sourceColumn: sourceField.sourceColumn,
      ...(field.dateGrouping
        ? {
            dateGrouping: {
              ...field.dateGrouping,
              ...(field.dateGrouping.memberLabels
                ? { memberLabels: [...field.dateGrouping.memberLabels] }
                : {}),
            },
          }
        : {}),
      ...(field.numericGrouping
        ? {
            numericGrouping: {
              sourceFieldId: field.numericGrouping.sourceFieldId,
              start: { ...field.numericGrouping.start },
              end: { ...field.numericGrouping.end },
              step: { ...field.numericGrouping.step },
            },
          }
        : {}),
      ...(field.manualGrouping
        ? {
            manualGrouping: {
              sourceFieldId: field.manualGrouping.sourceFieldId,
              groups: field.manualGrouping.groups.map((group) => ({ ...group })),
            },
          }
        : {}),
    };
  });
  const layout = computePivotTabularLayout({
    fields: sourceFields,
    definition: ownedComputed.definition,
    result: ownedComputed.result,
  });
  return {
    sourceFields,
    sourceMembers: ownedComputed.sourceMembers,
    sourceSnapshot: clonePivotTableSourceSnapshot(prepared.sourceSnapshot),
    result: ownedComputed.result,
    semanticIndex: createPivotSemanticLookupIndex(
      ownedComputed.result,
      sourceFields,
      {
        locale: prepared.input.locale,
        numericBackend: prepared.input.numericBackend ?? numericBackend,
      },
    ),
    layout,
    region: createPivotGeneratedRegion(
      prepared.destination.sheetId,
      prepared.destination.anchor,
      layout,
    ),
  };
}
