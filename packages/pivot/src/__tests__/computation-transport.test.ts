import {ErrorType, SpreadsheetError, isError} from "@msheet/core/errors";
import {numberBackend} from "@msheet/core/numeric";
import {describe, expect, it} from "vitest";
import {createPivotComputationTransportRequest, executePivotComputationTransportRequest,
  restorePivotComputationTransportOutput, restorePivotComputationTransportResult,
  type ComputePivotResultInput, type PivotComputationTransportDatasetCache} from "../index";

describe("Pivot computation transport", () => {
  it("round-trips spreadsheet errors across the worker transport", () => {
    const input: ComputePivotResultInput = {
      fields: [
        { id: "group", name: "Group" },
        { id: "value", name: "Value" },
      ],
      records: [{
        group: new SpreadsheetError(ErrorType.NA, "Missing group"),
        value: numberBackend.fromNumber(1),
      }],
      definition: {
        rowFieldIds: ["group"],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "value-sum",
          sourceFieldId: "value",
          caption: "Sum of Value",
          summarizeBy: "sum",
        }],
      },
      numericBackend: numberBackend,
    };

    const response = executePivotComputationTransportRequest(
      createPivotComputationTransportRequest(input),
    );
    const result = restorePivotComputationTransportResult(response);

    expect(isError(result.rowTree[0]?.value)).toBe(true);
    expect(result.rowTree[0]?.value).toMatchObject({
      type: ErrorType.NA,
      message: "Missing group",
    });
  });

  it("reuses a cached immutable source across worker transport requests", () => {
    const input: ComputePivotResultInput = {
      fields: [
        { id: "group", name: "Group" },
        { id: "value", name: "Value" },
      ],
      records: [
        { group: "A", value: numberBackend.fromNumber(1) },
        { group: "B", value: numberBackend.fromNumber(2) },
      ],
      definition: {
        rowFieldIds: ["group"],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "value-sum",
          sourceFieldId: "value",
          caption: "Sum of Value",
          summarizeBy: "sum",
        }],
      },
      numericBackend: numberBackend,
    };
    const datasetCache: PivotComputationTransportDatasetCache = new Map();
    const firstResponse = executePivotComputationTransportRequest(
      createPivotComputationTransportRequest(input, {
        datasetId: "source-1",
      }),
      datasetCache,
    );
    const cachedSourceMembers = datasetCache.get("source-1")?.sourceMembers;

    expect(firstResponse.ok).toBe(true);
    expect(cachedSourceMembers).toBeDefined();
    const firstOutput = restorePivotComputationTransportOutput(firstResponse);

    const reusedRequest = createPivotComputationTransportRequest({
      ...input,
      definition: {
        ...input.definition,
        rowFieldIds: [],
      },
    }, {
      datasetId: "source-1",
      includeDataset: false,
      reuseDatasetOutput: true,
    });
    expect(reusedRequest.payload).not.toHaveProperty("fields");
    expect(reusedRequest.payload).not.toHaveProperty("records");

    const reusedResponse = executePivotComputationTransportRequest(
      reusedRequest,
      datasetCache,
    );
    expect(reusedResponse.ok).toBe(true);
    expect(reusedResponse).toMatchObject({ datasetOutputOmitted: true });
    expect(datasetCache.get("source-1")?.sourceMembers)
      .toBe(cachedSourceMembers);
    expect(restorePivotComputationTransportOutput(reusedResponse, {
      fields: firstOutput.fields,
      sourceMembers: firstOutput.sourceMembers,
    }).result.rowTree).toHaveLength(0);
  });

  it("rejects a worker transport request for an evicted dataset", () => {
    const request = createPivotComputationTransportRequest({
      fields: [{ id: "group", name: "Group" }],
      records: [{ group: "A" }],
      definition: {
        rowFieldIds: ["group"],
        columnFieldIds: [],
        filters: [],
        measures: [],
      },
    }, {
      datasetId: "evicted-source",
      includeDataset: false,
    });

    const response = executePivotComputationTransportRequest(
      request,
      new Map(),
    );
    expect(response).toMatchObject({
      ok: false,
      error: {
        name: "Error",
        message: expect.stringContaining("is not cached"),
      },
    });
  });
});
