import {expect, it} from "vitest";
import {createCopiedCommentIdentities} from "../features/copied-comment-identities";
import {prepareCopyRangeComments} from "../features/copy-range-comments";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const id = (n: number) => `00000000-0000-4000-8000-${n.toString(16).padStart(12, "0")}`;
const thread = (person = 100, comment = 101, name = "Ada") => ({persons: [{id: id(person), displayName: name}],
  comments: [{id: id(comment), personId: id(person), text: "Keep", createdAt: "2026-08-22T10:00:00.000Z"}]});
it("reserves later incoming persons and every resident identity domain before allocating", () => {
  const resident = thread(20, 1), first = thread(30, 31), later = thread(2, 3), before = JSON.stringify([resident, first, later]);
  const copy = createCopiedCommentIdentities([resident], [first, later], budget());
  expect(copy(first).comments[0].id).toBe(id(4));
  const second = copy(later); expect(second.persons[0].id).toBe(id(2)); expect(second.comments[0].id).toBe(id(5));
  expect(JSON.stringify([resident, first, later])).toBe(before);
});
it("remaps a participant colliding with a resident comment and shares its resolved identity across incoming threads", () => {
  const resident = thread(20, 1), first = thread(1, 30), second = thread(1, 31);
  const copy = createCopiedCommentIdentities([resident], [first, second], budget());
  const a = copy(first), b = copy(second);
  expect(a.persons[0].id).toBe(id(2)); expect(b.persons[0].id).toBe(id(2));
  expect(a.comments[0].personId).toBe(id(2)); expect(b.comments[0].personId).toBe(id(2));
  expect(a.comments[0].id).toBe(id(3)); expect(b.comments[0].id).toBe(id(4));
});
it("handles conflicting incoming participant semantics without changing an earlier copied thread", () => {
  const first = thread(10, 30, "Ada"), second = thread(10, 31, "Lin");
  const copy = createCopiedCommentIdentities([], [first, second], budget());
  const a = copy(first), before = JSON.stringify(a), b = copy(second);
  expect(a.persons[0].id).toBe(id(10)); expect(b.persons[0].id).not.toBe(id(10));
  expect(b.comments[0].personId).toBe(b.persons[0].id); expect(JSON.stringify(a)).toBe(before);
});
it("bounds registry work and does not traverse resident cells for an uncommented copy", () => {
  expect(() => createCopiedCommentIdentities([thread()], [thread()], budget({maxMaterializedCells: 1}))).toThrow(/Calculation limit/);
  const copy = createCopiedCommentIdentities([], [thread()], budget({maxExpressionSteps: 1}));
  expect(() => copy(thread())).toThrow(/Calculation limit/);
  function* forbidden() {throw Error("Resident scan should stay lazy"); yield thread();}
  expect(prepareCopyRangeComments(null, {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}}, forbidden(), budget())).toBeNull();
});
