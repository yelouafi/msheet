import {expect, it} from "vitest";
import {LocationCodec, type LocationKey} from "../internal/location-codec";

it("uses immutable catalog order and arithmetic positions independent of discovery", () => {
  const sheets = ["__proto__", '["s",0,0]', 's,\"💠'];
  const codec = new LocationCodec(sheets), repeated = new LocationCodec(sheets);
  sheets.reverse();
  const first = {sheetId: "__proto__", row: 0, col: 0}, last = {sheetId: '__proto__', row: 1048575, col: 16383};
  expect(codec.key(first)).toBe(0); expect(codec.key(last)).toBe(17179869183);
  expect(codec.key({sheetId: '["s",0,0]', row: 0, col: 0})).toBe(17179869184);
  for (const point of [last, first]) {
    const key = codec.key(point); expect(repeated.key(point)).toBe(key); expect(codec.location(key)).toEqual(point);
    expect(codec.location(key)).not.toBe(point);
  }
  expect(codec.compare(codec.key(first), codec.key(last))).toBeLessThan(0);
  expect(codec.hasSheet("absent")).toBe(false);
  expect(() => codec.key({...first, sheetId: "absent"})).toThrow("Unknown worksheet identity");
  expect(() => codec.location(51539607552 as LocationKey)).toThrow("Unknown worksheet ordinal");
  expect(() => codec.key({...first, row: 1048576})).toThrow();
  expect(() => new LocationCodec(["s", "s"])).toThrow("Duplicate worksheet identity");
  expect(() => new LocationCodec(new Array(524289))).toThrow("catalog exceeds");
});
