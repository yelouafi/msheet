export function getOffset(
  sizes: Record<number, number>,
  count: number,
  fallback: number,
): number {
  let total = 0;
  for (let i = 0; i < count; i++) {
    total += sizes[i] ?? fallback;
  }
  return total;
}

export function getSpanSize(
  sizes: Record<number, number>,
  start: number,
  end: number,
  fallback: number,
): number {
  let total = 0;
  for (let i = start; i <= end; i++) {
    total += sizes[i] ?? fallback;
  }
  return total;
}
