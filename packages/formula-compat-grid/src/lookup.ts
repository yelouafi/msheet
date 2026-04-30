import { ARRAY_FUNCTIONS as OWNED_ARRAY_FUNCTIONS } from "@msheet/formula-pack-array/array";
import { LOOKUP_FUNCTIONS as OWNED_LOOKUP_FUNCTIONS } from "@msheet/formula-pack-lookup/lookup";
import { REFERENCE_FUNCTIONS as OWNED_REFERENCE_FUNCTIONS } from "@msheet/formula-pack-reference/reference";

export const GRID_FUNCTIONS = [
  ...OWNED_REFERENCE_FUNCTIONS,
  ...OWNED_ARRAY_FUNCTIONS,
  ...OWNED_LOOKUP_FUNCTIONS,
];

export const ARRAY_FUNCTIONS = OWNED_ARRAY_FUNCTIONS;

export const REFERENCE_FUNCTIONS = OWNED_REFERENCE_FUNCTIONS;

export const LOOKUP_FUNCTIONS = OWNED_LOOKUP_FUNCTIONS;
