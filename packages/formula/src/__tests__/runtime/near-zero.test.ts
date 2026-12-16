import {expect, it, vi} from "vitest";
import {snapNearZeroSum} from "../../near-zero";

it.each([
  [1, 2 ** -52, 1.7763568394002505e-15, -1.7763568394002505e-15],
  [1.5, 2 ** -52, 1.7763568394002505e-15, -1.7763568394002505e-15],
  [2, 2 ** -51, 3.552713678800501e-15, -3.552713678800501e-15],
  [100000, 2 ** -36, 1.1641532182693481e-10, -1.1641532182693481e-10],
  [1e-5, 2 ** -69, 1.3552527156068805e-20, -1.3552527156068805e-20],
])("uses a strict eight-ulp boundary at scale %s, including negative mirrors", (scale, ulp, boundary, negativeBoundary) => {
  expect(snapNearZeroSum(scale, -scale + 7 * ulp, 7 * ulp)).toBe(0);
  expect(snapNearZeroSum(scale, -scale + 8 * ulp, 8 * ulp)).toBe(boundary);
  expect(snapNearZeroSum(-scale, scale - 7 * ulp, -7 * ulp)).toBe(0);
  expect(snapNearZeroSum(-scale, scale - 8 * ulp, -8 * ulp)).toBe(negativeBoundary);
});

it("uses the exact binade immediately below powers of two", () => {
  expect(snapNearZeroSum(2 ** 30 - 2 ** -23, -(2 ** 30 - 2 ** -23) + 8 * 2 ** -23, 8 * 2 ** -23)).toBe(9.5367431640625e-7);
  expect(snapNearZeroSum(2 ** 53 - 1, -(2 ** 53 - 1) + 8, 8)).toBe(8);
});

it("keeps zero operands, zero results and subnormal scales unchanged", () => {
  expect(snapNearZeroSum(0, 1e-20, 1e-20)).toBe(1e-20);
  expect(snapNearZeroSum(-1e-20, 0, -1e-20)).toBe(-1e-20);
  expect(snapNearZeroSum(0, 0, 0)).toBe(0);
  expect(snapNearZeroSum(1, -1, 0)).toBe(0);
  expect(snapNearZeroSum(1e-310, -1e-310, 5e-324)).toBe(5e-324);
});

it("preserves the smallest residual at the largest subnormal scale", () => {
  const a = 2 ** -1022 - Number.MIN_VALUE, b = a - Number.MIN_VALUE;
  expect(snapNearZeroSum(a, -b, a - b)).toBe(5e-324);
});

it("rejects zero and noncancelling results without exponent work", () => {
  const exponent = vi.spyOn(Math, "log2").mockImplementation(() => {throw Error("Unexpected exponent work");});
  try {
    expect(snapNearZeroSum(0.5, 0.4, 0.9)).toBe(0.9);
    expect(snapNearZeroSum(1, -1, 0)).toBe(0);
    expect(snapNearZeroSum(1.5, -1.4999999999999973, 2.6645352591003757e-15)).toBe(2.6645352591003757e-15);
  } finally {exponent.mockRestore();}
});
