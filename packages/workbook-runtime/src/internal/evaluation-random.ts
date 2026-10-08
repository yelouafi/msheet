/** Deterministic, non-cryptographic stream for one formula owner. Each caller
 * gets a private cursor; traversal order and retries cannot affect another cell.
 * The seed is captured once by command orchestration and retained in history. */
export function createEvaluationRandom(seed: number, owner: readonly (string | number)[]): () => number {
  let state = seed >>> 0;
  const key = JSON.stringify(owner);
  for (let index = 0; index < key.length; index++) state = Math.imul(state ^ key.charCodeAt(index), 16777619) >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let value = Math.imul(state ^ state >>> 15, state | 1);
    value ^= value + Math.imul(value ^ value >>> 7, value | 61);
    return ((value ^ value >>> 14) >>> 0) / 4294967296;
  };
}
