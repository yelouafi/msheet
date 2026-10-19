import {LocationCodec} from "../internal/location-codec";
import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-logical";
import { createFormulaEnvironment } from "../formula-environment";
import { describe, expect, it } from "vitest";
import { collectFormulaDependencies, collectFormulaReferences, orderFormulas } from "../features/formula-order";
import { parse } from "@msheet/formula/parser";
import { tokenize } from "@msheet/formula/tokenizer";

describe("sparse static formula ordering", () => {
  it("indexes whole ranges without enumerating worksheet coordinates", () => {
  const locationCodec = new LocationCodec(["S", "T", "s", "sheet-1", "sheet-2", 'S,\"💠']);
    const first = { sheetId: "sheet-1", row: 0, col: 0 };
    const last = { sheetId: "sheet-2", row: 1_048_575, col: 4 };
    let edges = 0;
    const result = orderFormulas({locationCodec,
      locations: [first, last], aliases: new Map(),
      references: location => location === first ? [{ sheet: "Other", top: 0, bottom: 1_048_575, left: 0, right: 9 }] : [],
      resolveSheet: name => name === "Other" ? "sheet-2" : undefined,
      chargeEdge: () => { edges++; },
    });
    expect(result.order).toEqual([last, first]);
    expect(edges).toBe(1);
  });

  it("orders spilled references by their anchor and lets authored formulas replace old aliases", () => {
  const locationCodec = new LocationCodec(["S", "T", "s", "sheet-1", "sheet-2", 'S,\"💠']);
    const reader = { sheetId: "s", row: 0, col: 0 };
    const anchor = { sheetId: "s", row: 4, col: 0 };
    const child = { sheetId: "s", row: 5, col: 0 };
    const shared = {locationCodec,
      aliases: new Map([[locationCodec.key(child), anchor]]),
      references: (location: typeof reader) => location === reader ? [{ sheet: null, top: 5, bottom: 5, left: 0, right: 0 }] : [],
      resolveSheet: () => undefined, chargeEdge: () => {},
    };
    expect(orderFormulas({...shared, locations: [reader, anchor] }).order).toEqual([anchor, reader]);
    expect(orderFormulas({...shared, locations: [reader, anchor, child] }).order).toEqual([child, reader, anchor]);
  });

  it("collects references across operators and function arguments without duplicates", () => {
    const references = collectFormulaReferences(parse(tokenize('A1+A1+SUM(B2:C4)+Other!D5')));
    expect(references).toHaveLength(3);
    expect(references).toContainEqual({ sheet: null, top: 1, bottom: 3, left: 1, right: 2 });
    expect(references).toContainEqual({ sheet: "Other", top: 4, bottom: 4, left: 3, right: 3 });
  });
});


it("distinguishes nested lexical LAMBDA bindings from workbook-name dependencies", () => {
  const functionRegistry = createFormulaEnvironment([FORMULA_FUNCTION_PACK]);
  const dependencies = collectFormulaDependencies(parse(tokenize(
    "LAMBDA(Rate,LAMBDA(amount,amount+Rate+Other!Rate+GlobalRate)(3))(2)",
  ), { functionRegistry }));
  expect(dependencies.names).toEqual(expect.arrayContaining([
    { name: "GlobalRate" }, { name: "Rate", qualifier: "Other" },
  ]));
  expect(dependencies.names).toHaveLength(2);
});

it("collects LET values under sequential lexical scopes without local-name dependencies", () => {
  const functionRegistry = createFormulaEnvironment([FORMULA_FUNCTION_PACK]);
  const dependencies = collectFormulaDependencies(parse(tokenize(
    "LET(x,Outer,y,x+A1,z,Later,Later,2,LET(x,x+1,x)+y+z+Other!x)",
  ), {functionRegistry}));
  expect(dependencies.names).toEqual(expect.arrayContaining([
    {name:"Outer"}, {name:"Later"}, {name:"x",qualifier:"Other"},
  ]));
  expect(dependencies.names).toHaveLength(3);
  expect(dependencies.references).toEqual([{sheet:null,top:0,bottom:0,left:0,right:0}]);
});
