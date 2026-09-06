import type { CellCommentThread } from "@msheet/core/types";
import { normalizeCellCommentThread, normalizeThreadedCommentTimestamp, normalizeThreadedCommentUuid,
  MAX_THREADED_COMMENT_PERSONS, MAX_THREADED_COMMENTS_PER_SHEET, MAX_THREADED_COMMENT_MENTIONS } from "@msheet/core/threaded-comments";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "./calculation-limits";
import { readDocumentRecord } from "./document-record";

/** Strict plain-data capture before invoking the shared comment relationship
 * validator. Keep all supplied persons and text; its normalizer's pruning and
 * whitespace changes are not persistence transformations. */
export function decodeDocumentCommentThread(input: unknown, budget: CalculationBudget): Immutable<CellCommentThread> {
  const thread = readDocumentRecord(input, ["persons", "comments"]);
  function records(input: unknown, limit: number, fields: readonly string[]) {
    if (!Array.isArray(input) || input.length > limit) throw new TypeError("Invalid document comment collection.");
    budget.charge("maxMaterializedCells", input.length);
    const result: Readonly<Record<string, unknown>>[] = [];
    for (let index = 0; index < input.length; index++) {
      budget.charge("maxDependencyEdges", 1);
      const entry = Object.getOwnPropertyDescriptor(input, String(index));
      if (!entry || !("value" in entry)) throw new TypeError("Document comment collections require plain entries.");
      result.push(readDocumentRecord(entry.value, fields));
    }
    return result;
  }
  function uuid(value: unknown) {
    if (typeof value !== "string" || normalizeThreadedCommentUuid(value) !== value) throw new TypeError("Document comments require canonical UUIDs.");
  }
  const persons = records(thread.persons, MAX_THREADED_COMMENT_PERSONS, ["id", "displayName", "userId", "providerId"]);
  for (const person of persons) uuid(person.id);
  const comments = records(thread.comments, MAX_THREADED_COMMENTS_PER_SHEET,
    ["id", "parentId", "personId", "createdAt", "text", "done", "mentions"]).map(comment => {
    uuid(comment.id); uuid(comment.personId);
    if (comment.parentId !== undefined) uuid(comment.parentId);
    if (typeof comment.createdAt !== "string" || normalizeThreadedCommentTimestamp(comment.createdAt) !== comment.createdAt) {
      throw new TypeError("Document comments require canonical timestamps.");
    }
    if (comment.mentions === undefined) return comment;
    const mentions = records(comment.mentions, MAX_THREADED_COMMENT_MENTIONS, ["id", "personId", "startIndex", "length"]);
    for (const mention of mentions) {uuid(mention.id); uuid(mention.personId);}
    return {...comment, mentions};
  });
  const captured = {persons, comments};
  if (!normalizeCellCommentThread(captured)) throw new TypeError("Invalid document comment relationships or metadata.");
  return ownData(captured) as unknown as Immutable<CellCommentThread>;
}
