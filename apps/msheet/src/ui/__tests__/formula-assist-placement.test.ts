import {describe, expect, it} from "vitest";
import {getFormulaAssistWidth, getFormulaAutocompleteLayout, getFormulaAutocompleteSide} from "../FormulaAutocompleteMenu";
import {getFormulaSignatureHelpLayout} from "../FormulaSignatureHelp";

const viewport = {width: 1000, height: 600};
const rect = (left: number, top: number, right: number, bottom: number) => ({left, top, right, bottom, width: right - left, height: bottom - top, x: left, y: top, toJSON: () => ({})}) as DOMRectReadOnly;

describe("formula autocomplete placement", () => {
  it("narrows to the viewport but not below its minimum width", () => {
    expect(getFormulaAssistWidth(360, viewport)).toBe(360);
    expect(getFormulaAssistWidth(360, {width: 300, height: 600})).toBe(284);
    expect(getFormulaAssistWidth(360, {width: 200, height: 600})).toBe(220);
  });

  it("opens below the editor with room, capped at its maximum height", () => {
    const anchor = rect(100, 100, 400, 124);
    expect(getFormulaAutocompleteSide(anchor, 3, viewport)).toBe("below");
    expect(getFormulaAutocompleteLayout(anchor, 3, "below", viewport)).toEqual({left: 100, top: 128, width: 360, maxHeight: 256});
  });

  it("opens above an editor at the bottom edge, clamped to the right edge", () => {
    const anchor = rect(900, 540, 1000, 564);
    expect(getFormulaAutocompleteSide(anchor, 10, viewport)).toBe("above");
    expect(getFormulaAutocompleteLayout(anchor, 10, "above", viewport)).toEqual({left: 632, top: 280, width: 360, maxHeight: 256});
  });

  it("keeps its side without room there, showing one suggestion inside the viewport", () => {
    expect(getFormulaAutocompleteLayout(rect(100, 540, 400, 564), 3, "below", viewport)).toEqual({left: 100, top: 536, width: 360, maxHeight: 56});
  });
});

describe("formula signature help placement", () => {
  it("takes the autocomplete side when it fits there", () => {
    expect(getFormulaSignatureHelpLayout(rect(100, 300, 400, 324), 60, "above", viewport)).toEqual({left: 100, top: 236, width: 520});
  });

  it("flips to the side with more room when the preferred side is too small", () => {
    expect(getFormulaSignatureHelpLayout(rect(100, 50, 400, 74), 60, "above", viewport)).toEqual({left: 100, top: 78, width: 520});
    expect(getFormulaSignatureHelpLayout(rect(100, 560, 400, 584), 100, null, viewport)).toEqual({left: 100, top: 456, width: 520});
  });

  it("stays below when above has even less room, moved up to stay inside the viewport", () => {
    expect(getFormulaSignatureHelpLayout(rect(100, 150, 400, 174), 300, "below", {width: 1000, height: 400})).toEqual({left: 100, top: 92, width: 520});
  });
});
