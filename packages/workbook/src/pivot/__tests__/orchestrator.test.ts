import { numberBackend } from "@msheet/core/numeric";
import { describe, expect, it } from "vitest";
import type { SpreadsheetDocumentState } from "../../document-state";
import {
  PivotTableOrchestrator,
  type PivotTableOrchestratorHost,
} from "../orchestrator";
import type { PivotTableResultState } from "../index";
import { planGeneratedIds } from "../../generated-id";

function createOrchestrator(): PivotTableOrchestrator {
  let conditionalFormatCounter = 0;
  const document: SpreadsheetDocumentState = {
    sheets: {},
    sheetOrder: [],
    namedRanges: {},
    tables: {},
    pivotSources: {},
    pivotTables: {},
    sheetObjects: {},
    config: { rows: 100, cols: 20 },
  };
  const host: PivotTableOrchestratorHost = {
    getDocument: () => document,
    getDocumentRevision: () => 0,
    updateDocument: (mutation) => mutation(document),
    resolveSource: () => {
      throw new Error("Source resolution is not used by this test.");
    },
    getFormulaGraph: () => new Map(),
    getLocale: () => "en-US",
    planConditionalFormatRuleIds: (count) => planGeneratedIds(
      conditionalFormatCounter,
      count,
      "cf-",
      "Conditional-format",
    ),
    commitConditionalFormatRuleIds: (reservation) => {
      conditionalFormatCounter = reservation.nextCounter;
    },
    notifyRuntimeChange: () => {},
    registerComputationTask: () => {},
    rebuildFormulaPlan: () => {},
    numericBackend: numberBackend,
  };
  return new PivotTableOrchestrator(host);
}

function createResultState(): PivotTableResultState {
  return {
    pivotTableId: "pivot-table-1",
    sourceRevision: 1,
    resultRevision: 1,
    sourceFields: [{
      id: "field-1",
      kind: "text",
      name: "Region",
      sourceColumn: 0,
    }],
    result: null,
    semanticIndex: null,
    layout: null,
    region: null,
    lastRefreshError: {
      code: "collision",
      message: "Blocked.",
      pivotTableId: "pivot-table-1",
      sourceId: "source-1",
      blockingRegion: {
        kind: "cell",
        sheetId: "sheet-1",
        range: {
          start: { row: 1, col: 2 },
          end: { row: 1, col: 2 },
        },
      },
    },
  };
}

describe("PivotTableOrchestrator runtime result state", () => {
  it("clones structural-edit state on ingress and egress", () => {
    const orchestrator = createOrchestrator();
    const sourceState = createResultState();
    const sourceStates = new Map([[sourceState.pivotTableId, sourceState]]);

    orchestrator.replaceRuntimeResultStates(sourceStates);
    sourceState.sourceRevision = 99;
    sourceState.sourceFields![0]!.name = "Mutated";
    sourceState.lastRefreshError!.blockingRegion!.range.start.row = 99;
    sourceStates.clear();

    const snapshot = orchestrator.getRuntimeResultStateSnapshot("pivot-table-1");
    expect(snapshot).toMatchObject({
      sourceRevision: 1,
      sourceFields: [{ name: "Region" }],
      lastRefreshError: {
        blockingRegion: {
          range: { start: { row: 1, col: 2 } },
        },
      },
    });

    if (!snapshot) throw new Error("Expected a runtime result-state snapshot.");
    snapshot.sourceRevision = 42;
    snapshot.sourceFields![0]!.name = "Mutated again";
    snapshot.lastRefreshError!.blockingRegion!.range.start.row = 42;

    expect(orchestrator.getRuntimeResultStateSnapshot("pivot-table-1"))
      .toMatchObject({
        sourceRevision: 1,
        sourceFields: [{ name: "Region" }],
        lastRefreshError: {
          blockingRegion: {
            range: { start: { row: 1, col: 2 } },
          },
        },
      });
  });
});
