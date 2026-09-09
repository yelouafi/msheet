import type {CellCommentThread, ThreadedCommentPerson} from "@msheet/core/types";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";

/** One private copy operation shares a deterministic UUID namespace across
 * persons, comments and mentions. Resident identities are never rewritten. */
export function createCopiedCommentIdentities(resident: Iterable<Immutable<CellCommentThread>>,
  incoming: readonly Immutable<CellCommentThread>[], budget: CalculationBudget) {
  const used = new Set<string>(), nonPersons = new Set<string>();
  const people = new Map<string, Set<string>>(), resolved = new Map<string, string>();
  function reserve(id: string) {budget.charge("maxMaterializedCells", 1); used.add(id);}
  function semantics(person: Immutable<ThreadedCommentPerson>) {
    budget.charge("maxExpressionSteps", person.displayName.length + (person.userId?.length ?? 0) + (person.providerId?.length ?? 0) + 1);
    return JSON.stringify([person.displayName, person.userId ?? null, person.providerId ?? null]);
  }
  for (const thread of resident) {
    for (const person of thread.persons) {
      reserve(person.id); const variants = people.get(person.id) ?? new Set<string>();
      variants.add(semantics(person)); people.set(person.id, variants);
    }
    for (const comment of thread.comments) {
      reserve(comment.id); nonPersons.add(comment.id);
      for (const mention of comment.mentions ?? []) {reserve(mention.id); nonPersons.add(mention.id);}
    }
  }
  // Reserve even later incoming identities before allocating the first UUID.
  for (const thread of incoming) {
    for (const person of thread.persons) reserve(person.id);
    for (const comment of thread.comments) {reserve(comment.id); for (const mention of comment.mentions ?? []) reserve(mention.id);}
  }
  let next = 1;
  function allocate() {
    while (next <= 0xffffffffffff) {
      budget.charge("maxExpressionSteps", 1);
      const id = `00000000-0000-4000-8000-${(next++).toString(16).padStart(12, "0")}`;
      if (used.has(id)) continue;
      reserve(id); return id;
    }
    throw new RangeError("Copied comment identity space exhausted.");
  }
  return (thread: Immutable<CellCommentThread>): Immutable<CellCommentThread> => {
    const personIds = new Map<string, string>(), commentIds = new Map<string, string>();
    const persons = thread.persons.map(person => {
      const meaning = semantics(person), key = JSON.stringify([person.id, meaning]);
      let id = resolved.get(key);
      if (!id) {
        const variants = people.get(person.id);
        id = !nonPersons.has(person.id) && (!variants || variants.size === 1 && variants.has(meaning)) ? person.id : allocate();
        reserve(id); resolved.set(key, id); people.set(id, new Set([meaning]));
      }
      personIds.set(person.id, id); return {...person, id};
    });
    for (const comment of thread.comments) commentIds.set(comment.id, allocate());
    const required = (ids: Map<string, string>, id: string) => {
      const mapped = ids.get(id); if (!mapped) throw new TypeError("Invalid copied comment relationship."); return mapped;
    };
    return ownData({persons, comments: thread.comments.map(comment => ({...comment,
      id: required(commentIds, comment.id), personId: required(personIds, comment.personId),
      ...(comment.parentId ? {parentId: required(commentIds, comment.parentId)} : {}),
      ...(comment.mentions ? {mentions: comment.mentions.map(mention => ({...mention, id: allocate(), personId: required(personIds, mention.personId)}))} : {}),
    }))});
  };
}
