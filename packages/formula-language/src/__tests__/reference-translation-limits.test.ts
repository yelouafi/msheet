import {expect, it} from "vitest";
import {colToLetter} from "@msheet/core/cell-address";
import {translateFormulaReferences} from "../reference-transform";

it("invalidates references that translate beyond safe row or column coordinates", () => {
  const max = Number.MAX_SAFE_INTEGER;
  expect(translateFormulaReferences(`=A${max-1}`, 1, 0)).toBe(`=A${max}`);
  expect(translateFormulaReferences(`=A${max-1}`, 2, 0)).toBe("=#REF!");
  expect(translateFormulaReferences(`=A${max-1}`, 3, 0)).toBe("=#REF!");
  expect(translateFormulaReferences(`=Sheet!A1:A${max}`, 1, 0)).toBe("=#REF!");
  expect(translateFormulaReferences(`=${colToLetter(max-2)}1`, 0, 1)).toBe(`=${colToLetter(max-1)}1`);
  expect(translateFormulaReferences(`=${colToLetter(max-1)}1`, 0, 1)).toBe("=#REF!");
  expect(translateFormulaReferences(`=$A$${max}`, 2, 2)).toBe(`=$A$${max}`);
  expect(translateFormulaReferences('=A1+"A1"', -1, 0)).toBe('=#REF!+"A1"');
});
