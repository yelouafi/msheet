import { describe, it } from "vitest";
import { expectFormulaPackMetadataCoverage } from "@msheet/formula/test-utils/conformity";
import { FORMULA_FUNCTION_PACK } from "../index";

describe("formula pack metadata", () => {
  it("provides signatures and locale metadata for every function", () => {
    expectFormulaPackMetadataCoverage(FORMULA_FUNCTION_PACK);
  });
});
