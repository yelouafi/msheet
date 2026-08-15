import type { NumericBackend } from "@msheet/core/numeric";
import { computePivotOutput } from "./aggregate";
import type { PivotComputationOutput } from "./computation-job";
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
  createPivotTableSourceSnapshot,
} from "./source-snapshot";
import {
  PivotComputationError,
  type ComputePivotResultInput,
  type PivotDefinition,
} from "./types";
import type { PivotTableSourceSnapshot } from "./drill-through";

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
  return {
    destination: {
      sheetId: destination.sheetId,
      anchor: { ...destination.anchor },
    },
    input: {
      fields: resolvedSource.fields,
      records: resolvedSource.records,
      definition,
      locale: options.locale,
      numericBackend: options.numericBackend,
    },
    sourceFields: resolvedSource.fields,
    sourceSnapshot,
  };
}

export function completePivotArtifactComputation(
  prepared: PreparedPivotArtifactComputation,
  computed: PivotComputationOutput,
  numericBackend: NumericBackend,
): ComputedPivotArtifacts {
  const sourceFields = computed.fields.map((field) => {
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
    definition: computed.definition,
    result: computed.result,
  });
  return {
    sourceFields,
    sourceMembers: computed.sourceMembers,
    sourceSnapshot: prepared.sourceSnapshot,
    result: computed.result,
    semanticIndex: createPivotSemanticLookupIndex(
      computed.result,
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
