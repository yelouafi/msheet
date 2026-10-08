import { expect, it } from "vitest";
import { createPivotMemberId, remapPivotMemberFieldIds } from "../member-identity";

it("remaps complete field components simultaneously while preserving arbitrary member keys", () => {
  const parts = [{fieldId: "a|:😀", itemKey: "string:8:a|:😀z"}, {fieldId: "b", itemKey: "a|:😀"}];
  const id = createPivotMemberId(parts);
  expect(remapPivotMemberFieldIds(id, {"a|:😀": "b", b: "destination"})).toBe(createPivotMemberId([
    {...parts[0]!, fieldId: "b"}, {...parts[1]!, fieldId: "destination"},
  ]));
  expect(remapPivotMemberFieldIds(id, {})).toBe(id);
  expect(createPivotMemberId([{fieldId: "a", itemKey: "blank"}])).toBe("pivot-member:1:a5:blank");
});

it("leaves opaque and malformed retained identities intact", () => {
  for (const id of ["retired", "pivot-member:", "pivot-member:1:a5:blank|", "pivot-member:01:a5:blank",
    "pivot-member:1:a5:blank|2:x1:y", "pivot-member:9007199254740992:x1:y", "pivot-member:1:a-1:"])
    expect(remapPivotMemberFieldIds(id, {a: "changed"})).toBe(id);
  const id = createPivotMemberId([{fieldId: "__proto__", itemKey: "constructor"}]);
  expect(remapPivotMemberFieldIds(id, {})).toBe(id);
  expect(() => remapPivotMemberFieldIds(createPivotMemberId([{fieldId: "a", itemKey: "x"}]), {a: ""})).toThrow("replacement");
});
