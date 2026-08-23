/**
 * Returns the ordinal for a canonical engine-generated id.
 *
 * Custom ids remain legal. Numeric ids that claim a reserved generated prefix
 * must use its canonical positive-decimal form and stay inside the runtime
 * generator's safe numeric domain.
 */
export function getGeneratedIdOrdinal(
  id: string,
  prefix: string,
): number | null {
  if (!id.startsWith(prefix)) return null;
  const suffix = id.slice(prefix.length);
  if (!/^\d+$/.test(suffix)) return null;
  if (!/^[1-9]\d*$/.test(suffix)) {
    throw new TypeError(`Generated id "${id}" is not canonical.`);
  }
  const ordinal = Number(suffix);
  if (!Number.isSafeInteger(ordinal) || ordinal >= Number.MAX_SAFE_INTEGER) {
    throw new TypeError(`Generated id "${id}" cannot be incremented safely.`);
  }
  return ordinal;
}

export function nextGeneratedIdOrdinal(
  current: number,
  label: string,
): number {
  if (
    !Number.isSafeInteger(current)
    || current < 0
    || current >= Number.MAX_SAFE_INTEGER - 1
  ) {
    throw new RangeError(`${label} id space is exhausted.`);
  }
  return current + 1;
}

export interface GeneratedIdReservation {
  ids: string[];
  nextCounter: number;
}

/** Plans a contiguous generated-id reservation without consuming the counter. */
export function planGeneratedIds(
  current: number,
  count: number,
  prefix: string,
  label: string,
): GeneratedIdReservation {
  if (
    !Number.isSafeInteger(current)
    || current < 0
    || !Number.isSafeInteger(count)
    || count < 0
    || count > Number.MAX_SAFE_INTEGER - 1 - current
  ) {
    throw new RangeError(`${label} id space is exhausted.`);
  }
  return {
    ids: Array.from(
      { length: count },
      (_, index) => `${prefix}${current + index + 1}`,
    ),
    nextCounter: current + count,
  };
}
