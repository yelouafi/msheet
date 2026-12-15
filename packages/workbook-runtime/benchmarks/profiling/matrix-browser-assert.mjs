// Browser replacement for the matrix's three Node assertion forms. Inputs are
// numbers and plain dependency records/arrays, not arbitrary JS object graphs.
function equalData(actual, expected) {
  if (Object.is(actual, expected)) return true;
  if (!actual || !expected || typeof actual !== 'object' || typeof expected !== 'object') return false;
  if (Array.isArray(actual) !== Array.isArray(expected)) return false;
  if (Array.isArray(actual) && actual.length !== expected.length) return false;
  const keys = Object.keys(actual);
  return keys.length === Object.keys(expected).length && keys.every(key => Object.hasOwn(expected, key) && equalData(actual[key], expected[key]));
}
function check(condition) {if (!condition) throw Error('Browser matrix assertion failed');}
check.equal = (actual, expected) => check(Object.is(actual, expected));
check.deepEqual = (actual, expected) => check(equalData(actual, expected));
export default check;
