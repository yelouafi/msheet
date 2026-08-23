import type { NumericBackend, NumericValue } from "@msheet/core/numeric";

function cloneNumericValue(value: NumericValue): NumericValue {
  if (
    value?.kind !== "number"
    || typeof value.value !== "number"
    || !Number.isFinite(value.value)
  ) {
    throw new TypeError("Numeric backend returned an invalid numeric value.");
  }
  return { kind: "number", value: value.value };
}

function cloneOptionalNumericValue(value: NumericValue | null): NumericValue | null {
  return value === null ? null : cloneNumericValue(value);
}

/**
 * Captures a per-engine, immutable adapter around a trusted host backend.
 *
 * Method replacement and returned-value aliasing on the caller object cannot
 * affect the engine after construction. Like every callback-style host
 * service, state closed over by the supplied implementation is trusted and
 * must be versioned by constructing a new engine when its semantics change.
 */
export function createOwnedNumericBackend(source: NumericBackend): NumericBackend {
  if (source.id !== "number") {
    throw new TypeError(`Unsupported numeric backend id "${String(source.id)}".`);
  }

  const parseInput = source.parseInput;
  const parseFormulaLiteral = source.parseFormulaLiteral;
  const parseText = source.parseText;
  const fromNumber = source.fromNumber;
  const toApproxNumber = source.toApproxNumber;
  const toCanonicalString = source.toCanonicalString;
  const add = source.add;
  const sub = source.sub;
  const mul = source.mul;
  const div = source.div;
  const mod = source.mod;
  const pow = source.pow;
  const abs = source.abs;
  const floor = source.floor;
  const round = source.round;
  const compare = source.compare;
  const equals = source.equals;
  const isZero = source.isZero;
  const isInteger = source.isInteger;

  const unary = (
    method: (value: NumericValue) => NumericValue,
  ): ((value: NumericValue) => NumericValue) => (
    (value) => cloneNumericValue(method.call(source, cloneNumericValue(value)))
  );
  const binary = (
    method: (left: NumericValue, right: NumericValue) => NumericValue,
  ): ((left: NumericValue, right: NumericValue) => NumericValue) => (
    (left, right) => cloneNumericValue(method.call(
      source,
      cloneNumericValue(left),
      cloneNumericValue(right),
    ))
  );

  const backend = Object.create(null) as NumericBackend;
  Object.assign(backend, {
    id: "number" as const,
    parseInput: (text: string) => cloneOptionalNumericValue(parseInput.call(source, text)),
    parseFormulaLiteral: (text: string) => cloneOptionalNumericValue(
      parseFormulaLiteral.call(source, text),
    ),
    parseText: (text: string) => cloneOptionalNumericValue(parseText.call(source, text)),
    fromNumber: (value: number) => cloneNumericValue(fromNumber.call(source, value)),
    toApproxNumber: (value: NumericValue) => {
      const result = toApproxNumber.call(source, cloneNumericValue(value));
      if (typeof result !== "number" || !Number.isFinite(result)) {
        throw new TypeError("Numeric backend returned an invalid approximate number.");
      }
      return result;
    },
    toCanonicalString: (value: NumericValue) => {
      const result = toCanonicalString.call(source, cloneNumericValue(value));
      if (typeof result !== "string") {
        throw new TypeError("Numeric backend returned an invalid canonical string.");
      }
      return result;
    },
    add: binary(add),
    sub: binary(sub),
    mul: binary(mul),
    div: binary(div),
    mod: binary(mod),
    pow: binary(pow),
    abs: unary(abs),
    floor: unary(floor),
    round: (value: NumericValue, places: number) => cloneNumericValue(
      round.call(source, cloneNumericValue(value), places),
    ),
    compare: (left: NumericValue, right: NumericValue) => {
      const result = compare.call(source, cloneNumericValue(left), cloneNumericValue(right));
      if (result !== -1 && result !== 0 && result !== 1) {
        throw new TypeError("Numeric backend returned an invalid comparison result.");
      }
      return result;
    },
    equals: (left: NumericValue, right: NumericValue) => Boolean(
      equals.call(source, cloneNumericValue(left), cloneNumericValue(right)),
    ),
    isZero: (value: NumericValue) => Boolean(isZero.call(source, cloneNumericValue(value))),
    isInteger: (value: NumericValue) => Boolean(
      isInteger.call(source, cloneNumericValue(value)),
    ),
  } satisfies NumericBackend);
  return Object.freeze(backend);
}
