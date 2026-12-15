import {expect} from "vitest";
import {intersectingReads, readIndexPages, type ReadIndexTree} from "../internal/read-index";
export function verifyReadIndex(root: ReadIndexTree): number {
  if (!root) return 0;
  const pages = [...readIndexPages(root)], depths = new Set<number>();
  expect(pages.length).toBeGreaterThan(0);
  for (const page of pages) {
    expect(Object.isFrozen(page.page)).toBe(true);
    expect(page.count).toBeGreaterThanOrEqual(page.depth === 0 ? page.leaf ? 1 : 2 : page.leaf ? 128 : 32);
    expect(page.count).toBeLessThanOrEqual(page.leaf ? 256 : 64);
    expect(page.segments).toBeLessThanOrEqual(256);
    if (page.leaf) depths.add(page.depth);
    const entries = [...intersectingReads(page.page, {sheet: "", top: 0, left: 0, bottom: Number.MAX_SAFE_INTEGER, right: Number.MAX_SAFE_INTEGER})];
    expect(entries.length).toBeGreaterThan(0);
    expect(page.bounds).toEqual({top: Math.min(...entries.map(e => e.top)), bottom: Math.max(...entries.map(e => e.bottom)), left: Math.min(...entries.map(e => e.left)), right: Math.max(...entries.map(e => e.right))});
    if (page.leaf) expect(entries).toHaveLength(page.count);
  }
  expect(depths.size).toBe(1);
  return [...depths][0] + 1;
}
