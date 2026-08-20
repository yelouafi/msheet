import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "../SpreadsheetEngine";
import { SPREADSHEET_ENGINE_METHOD_NAMES } from "../spreadsheet-engine-api";

describe("SpreadsheetEngine façade", () => {
  it("binds every public operation while keeping kernel helpers internal", () => {
    const engine = new SpreadsheetEngine({ persistence: null });

    for (const methodName of SPREADSHEET_ENGINE_METHOD_NAMES) {
      expect(typeof engine[methodName]).toBe("function");
    }
    expect("parseCellInput" in engine).toBe(false);

    const getState = engine.getState;
    expect(getState().sheetOrder).toHaveLength(1);
  });
});
