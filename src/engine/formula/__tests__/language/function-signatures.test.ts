import { describe, expect, it } from "vitest";
import {
  formatLocalizedFunctionSignatureParameterList,
  formatLocalizedFunctionSignature,
  getLocalizedFunctionSignature,
  resolveLocalizedFunctionSignatureParameter,
  resolveLocalizedFunctionSignatureParameterIndex,
} from "../../function-signatures";

describe("function signatures", () => {
  it("returns localized English signatures with repeatable tails", () => {
    const signature = getLocalizedFunctionSignature("sumifs", "en-US");
    expect(signature).not.toBeNull();
    if (!signature) {
      throw new Error("Expected SUMIFS signature metadata");
    }

    expect(signature.displayName).toBe("SUMIFS");
    expect(signature.repeatableParameterStart).toBe(3);
    expect(signature.parameters.map((parameter) => parameter.label)).toEqual([
      "sum_range",
      "criteria_range1",
      "criteria1",
      "criteria_range2",
      "criteria2",
    ]);
    expect(formatLocalizedFunctionSignature(signature)).toBe(
      "SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)",
    );
  });

  it("returns localized French parameter labels", () => {
    const signature = getLocalizedFunctionSignature("if", "fr-FR");
    expect(signature).not.toBeNull();
    if (!signature) {
      throw new Error("Expected IF signature metadata");
    }

    expect(signature.displayName).toBe("SI");
    expect(signature.parameters.map((parameter) => parameter.label)).toEqual([
      "test_logique",
      "valeur_si_vrai",
      "valeur_si_faux",
    ]);
    expect(formatLocalizedFunctionSignature(signature, ";")).toBe(
      "SI(test_logique; valeur_si_vrai; [valeur_si_faux])",
    );
    expect(formatLocalizedFunctionSignatureParameterList(signature, ";")).toBe(
      "test_logique; valeur_si_vrai; [valeur_si_faux]",
    );
  });

  it("maps overflowing argument indexes back into repeatable signature blocks", () => {
    expect(resolveLocalizedFunctionSignatureParameterIndex("sumifs", 0)).toBe(0);
    expect(resolveLocalizedFunctionSignatureParameterIndex("sumifs", 3)).toBe(3);
    expect(resolveLocalizedFunctionSignatureParameterIndex("sumifs", 4)).toBe(4);
    expect(resolveLocalizedFunctionSignatureParameterIndex("sumifs", 5)).toBe(3);
    expect(resolveLocalizedFunctionSignatureParameterIndex("sumifs", 6)).toBe(4);

    expect(resolveLocalizedFunctionSignatureParameter("sumifs", 6, "fr-FR")).toMatchObject({
      id: "criteria2",
      label: "critere2",
      optional: true,
    });
  });

  it("returns null when a function has no curated signature metadata yet", () => {
    expect(getLocalizedFunctionSignature("round", "en-US")).toBeNull();
  });
});
