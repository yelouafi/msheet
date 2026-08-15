import { describe, expect, it } from "vitest";
import { numberBackend } from "@msheet/core/numeric";
import {
  buildCommittedCellInput,
  getLocalizedCellEditorInput,
} from "../cell-source";

describe("cell source input reconstruction", () => {
  it("rebuilds numeric and percent inputs from source metadata", () => {
    expect(buildCommittedCellInput(
      {
        input: "0.5",
        value: numberBackend.fromNumber(0.5),
        source: { kind: "number", fractionDigits: 1, isPercent: false },
      },
      "en-US",
    )).toBe("0.5");

    expect(buildCommittedCellInput(
      {
        input: "50%",
        value: numberBackend.fromNumber(0.5),
        source: { kind: "number", fractionDigits: 0, isPercent: true },
      },
      "en-US",
    )).toBe("50%");
  });

  it("localizes boolean and formula editor inputs", () => {
    expect(buildCommittedCellInput(
      {
        input: "TRUE",
        value: true,
        source: { kind: "boolean" },
      },
      "fr-FR",
      "browser",
      "",
      "fr",
    )).toBe("VRAI");

    expect(getLocalizedCellEditorInput(
      {
        input: "=SUM(TRUE)",
        value: null,
        source: { kind: "formula" },
      },
      "fr-FR",
      "browser",
      ",",
      "fr",
    )).toBe("=SOMME(VRAI)");
  });
});
