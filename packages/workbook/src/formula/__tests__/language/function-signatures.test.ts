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

  it("uses pack-owned fixed-arity signatures for math functions", () => {
    const signature = getLocalizedFunctionSignature("round", "en-US");
    expect(signature).not.toBeNull();
    if (!signature) {
      throw new Error("Expected ROUND signature metadata");
    }

    expect(signature.displayName).toBe("ROUND");
    expect(signature.parameters.map((parameter) => parameter.label)).toEqual([
      "number",
      "num_digits",
    ]);
    expect(formatLocalizedFunctionSignature(signature)).toBe(
      "ROUND(number, [num_digits])",
    );
  });

  it("localizes pack-owned generic parameter labels", () => {
    const signature = getLocalizedFunctionSignature("round", "fr-FR");
    expect(signature).not.toBeNull();
    if (!signature) {
      throw new Error("Expected localized ROUND signature metadata");
    }

    expect(signature.displayName).toBe("ARRONDI");
    expect(signature.parameters.map((parameter) => parameter.label)).toEqual([
      "nombre",
      "no_chiffres",
    ]);
    expect(formatLocalizedFunctionSignature(signature, ";")).toBe(
      "ARRONDI(nombre; [no_chiffres])",
    );
  });

  it("keeps curated signatures for collected aggregate functions", () => {
    const signature = getLocalizedFunctionSignature("large", "en-US");
    expect(signature).not.toBeNull();
    if (!signature) {
      throw new Error("Expected LARGE signature metadata");
    }

    expect(signature.parameters.map((parameter) => parameter.label)).toEqual([
      "array",
      "k",
    ]);
    expect(formatLocalizedFunctionSignature(signature)).toBe("LARGE(array, k)");
  });

  it("exposes localized enum-style parameter options for aggregate codes", () => {
    const signature = getLocalizedFunctionSignature("subtotal", "fr-FR");
    expect(signature).not.toBeNull();
    if (!signature) {
      throw new Error("Expected SUBTOTAL signature metadata");
    }

    expect(signature.parameters[0]?.options?.slice(0, 3)).toEqual([
      { value: "1", label: "MOYENNE", annotation: undefined },
      { value: "2", label: "NB", annotation: undefined },
      { value: "3", label: "NBVAL", annotation: undefined },
    ]);
    expect(signature.parameters[0]?.options?.find((option) => option.value === "109")).toEqual({
      value: "109",
      label: "SOMME",
      annotation: "ignore_hidden_rows",
    });
  });

  it("does not synthesize signatures for internal helper-only functions", () => {
    expect(getLocalizedFunctionSignature("rank.eq.vectorized", "en-US")).toBeNull();
  });

  it("maps repeatable math signatures through overflowing argument indexes", () => {
    const signature = getLocalizedFunctionSignature("gcd", "en-US");
    expect(signature).not.toBeNull();
    if (!signature) {
      throw new Error("Expected GCD signature metadata");
    }

    expect(signature.repeatableParameterStart).toBe(1);
    expect(signature.parameters.map((parameter) => parameter.label)).toEqual([
      "number1",
      "number2",
    ]);
    expect(formatLocalizedFunctionSignature(signature)).toBe(
      "GCD(number1, [number2], ...)",
    );
    expect(resolveLocalizedFunctionSignatureParameterIndex("gcd", 2)).toBe(1);
    expect(resolveLocalizedFunctionSignatureParameter("gcd", 4, "fr-FR")).toMatchObject({
      id: "number2",
      label: "nombre2",
      optional: true,
    });
  });

  it("localizes pack-owned array signatures", () => {
    const signature = getLocalizedFunctionSignature("tocol", "fr-FR");
    expect(signature).not.toBeNull();
    if (!signature) {
      throw new Error("Expected localized TOCOL signature metadata");
    }

    expect(signature.displayName).toBe("DANSCOL");
    expect(signature.parameters.map((parameter) => parameter.label)).toEqual([
      "matrice",
      "ignorer",
      "analyser_par_colonne",
    ]);
    expect(formatLocalizedFunctionSignature(signature, ";")).toBe(
      "DANSCOL(matrice; [ignorer]; [analyser_par_colonne])",
    );
  });

  it("maps repeatable array signatures through overflowing argument indexes", () => {
    const signature = getLocalizedFunctionSignature("hstack", "fr-FR");
    expect(signature).not.toBeNull();
    if (!signature) {
      throw new Error("Expected localized HSTACK signature metadata");
    }

    expect(signature.displayName).toBe("ASSEMB.H");
    expect(signature.repeatableParameterStart).toBe(1);
    expect(signature.parameters.map((parameter) => parameter.label)).toEqual([
      "matrice1",
      "matrice2",
    ]);
    expect(formatLocalizedFunctionSignature(signature, ";")).toBe(
      "ASSEMB.H(matrice1; [matrice2]; ...)",
    );
    expect(resolveLocalizedFunctionSignatureParameter("hstack", 3, "fr-FR")).toMatchObject({
      id: "array2",
      label: "matrice2",
      optional: true,
    });
  });

  it("uses curated semantic signatures for common date helpers", () => {
    const signature = getLocalizedFunctionSignature("days360", "en-US");
    expect(signature).not.toBeNull();
    if (!signature) {
      throw new Error("Expected DAYS360 signature metadata");
    }

    expect(signature.parameters.map((parameter) => parameter.label)).toEqual([
      "start_date",
      "end_date",
      "method",
    ]);
    expect(formatLocalizedFunctionSignature(signature)).toBe(
      "DAYS360(start_date, end_date, [method])",
    );
  });

  it("uses semantic signatures for logical switch branches", () => {
    const signature = getLocalizedFunctionSignature("switch", "en-US");
    expect(signature).not.toBeNull();
    if (!signature) {
      throw new Error("Expected SWITCH signature metadata");
    }

    expect(signature.repeatableParameterStart).toBe(3);
    expect(signature.parameters.map((parameter) => parameter.label)).toEqual([
      "expression",
      "value1",
      "result1",
      "default_or_value2",
      "result2",
    ]);
    expect(formatLocalizedFunctionSignature(signature)).toBe(
      "SWITCH(expression, value1, result1, [default_or_value2, result2], ...)",
    );
    expect(resolveLocalizedFunctionSignatureParameter("switch", 5, "en-US")).toMatchObject({
      id: "default_or_value2",
      label: "default_or_value2",
      optional: true,
    });
  });
});
