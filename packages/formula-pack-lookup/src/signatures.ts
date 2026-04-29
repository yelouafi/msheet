import type {
  FormulaFunctionDefinition,
  FormulaFunctionSignature,
  FormulaFunctionSignatureParameter,
} from "@msheet/formula/function-definition";
import { buildFormulaFunctionSignaturesFromDefinitions } from "@msheet/formula/function-signature-synthesis";
import { LOOKUP_EXTRAS_FUNCTIONS } from "./lookup-extras";
import { LOOKUP_FUNCTIONS } from "./lookup";

function required(id: string): FormulaFunctionSignatureParameter {
  return { id };
}

function optional(id: string): FormulaFunctionSignatureParameter {
  return { id, optional: true };
}

function signature(
  parameters: readonly FormulaFunctionSignatureParameter[],
  repeatableParameterStart?: number,
): FormulaFunctionSignature {
  return repeatableParameterStart === undefined
    ? { parameters }
    : { parameters, repeatableParameterStart };
}

const EXPLICIT_LOOKUP_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  address: signature([
    required("row_num"),
    required("col_num"),
    optional("abs_num"),
    optional("a1"),
    optional("sheet_text"),
  ]),
  hlookup: signature([
    required("lookup_value"),
    required("table_array"),
    required("row_index_num"),
    optional("range_lookup"),
  ]),
  index: signature([required("array"), required("row_num"), optional("column_num")]),
  match: signature([required("lookup_value"), required("lookup_array"), optional("match_type")]),
  vlookup: signature([
    required("lookup_value"),
    required("table_array"),
    required("col_index_num"),
    optional("range_lookup"),
  ]),
  xlookup: signature([
    required("lookup_value"),
    required("lookup_array"),
    required("return_array"),
    optional("if_not_found"),
    optional("match_mode"),
    optional("search_mode"),
  ]),
  xmatch: signature([
    required("lookup_value"),
    required("lookup_array"),
    optional("match_mode"),
    optional("search_mode"),
  ]),
};

function buildLookupFormulaFunctionSignatures(
  definitions: readonly FormulaFunctionDefinition[],
): Readonly<Record<string, FormulaFunctionSignature>> {
  const generated = buildFormulaFunctionSignaturesFromDefinitions(definitions);

  return {
    ...generated,
    ...EXPLICIT_LOOKUP_FORMULA_FUNCTION_SIGNATURES,
  };
}

export const LOOKUP_FORMULA_FUNCTION_SIGNATURES = buildLookupFormulaFunctionSignatures([
  ...LOOKUP_FUNCTIONS,
  ...LOOKUP_EXTRAS_FUNCTIONS,
]);
