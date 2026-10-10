/** Version of what the calculation engine computes for unchanged authored input, formula packs
 * included. Every export stamps the current value; loading compares it with the file's stamp so a
 * result difference can be told apart from an engine change.
 *
 * Bump policy: any commit that changes a computed result for unchanged authored input (formula
 * function behaviour, coercion, ordering of volatile seeds, spill/filter/pivot semantics) bumps this
 * number in the same commit. Never bump it for changes that leave every result as it was. */
export const CALCULATION_SEMANTICS_VERSION = 1;
