/** Version of what the calculation engine computes for unchanged authored input, formula packs
 * included. Every export stamps the current value; loading compares it with the file's stamp so a
 * result difference can be told apart from an engine change.
 *
 * Bump policy: any commit that changes a computed result for unchanged authored input (formula
 * function behaviour, coercion, ordering of volatile seeds, spill/filter/pivot semantics) bumps this
 * number in the same commit. Never bump it for changes that leave every result as it was.
 *
 * Cost accounting: a change to what a cell formula is charged (which reads, steps, materialized or
 * array cells, evaluations or dependency edges count against its per-formula limits) changes results
 * under limits, because a formula that now fits or no longer fits shows a different value or #CALC!,
 * so it bumps this number. Host calculation limits themselves are not stamped: a #CALC! that appears
 * or disappears because the host's limits changed is reported by a load as a changed cell with
 * `semanticsChanged: false`. */
export const CALCULATION_SEMANTICS_VERSION = 2;
