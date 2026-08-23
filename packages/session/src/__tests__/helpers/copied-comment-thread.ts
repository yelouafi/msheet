import type { CellCommentThread } from "@msheet/core/types";
import type { WorkbookReadView } from "@msheet/workbook";
import { expect } from "vitest";

const CANONICAL_UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;

export function expectCopiedCommentThread(
  actual: WorkbookReadView<CellCommentThread> | undefined,
  source: CellCommentThread,
): void {
  expect(actual).toBeDefined();
  if (!actual) return;

  expect(actual.persons).toEqual(source.persons);
  expect(actual.comments).toHaveLength(source.comments.length);
  const sourceCommentIndex = new Map(
    source.comments.map((comment, index) => [comment.id, index]),
  );
  const sourceIdentityIds = new Set(source.comments.flatMap((comment) => [
    comment.id,
    ...(comment.mentions?.map((mention) => mention.id) ?? []),
  ]));
  const placedIdentityIds: string[] = [];

  for (const [index, sourceComment] of source.comments.entries()) {
    const actualComment = actual.comments[index]!;
    const {
      id: actualId,
      mentions: actualMentions,
      parentId: actualParentId,
      ...actualSemantic
    } = actualComment;
    const {
      id: _sourceId,
      mentions: sourceMentions,
      parentId: sourceParentId,
      ...sourceSemantic
    } = sourceComment;
    expect(actualSemantic).toEqual(sourceSemantic);
    expect(actualId).toMatch(CANONICAL_UUID);
    expect(actualId).not.toBe(_sourceId);
    expect(sourceIdentityIds).not.toContain(actualId);
    placedIdentityIds.push(actualId);

    if (sourceParentId) {
      const parentIndex = sourceCommentIndex.get(sourceParentId);
      expect(parentIndex).toBeDefined();
      expect(actualParentId).toBe(actual.comments[parentIndex!]!.id);
    } else {
      expect(actualParentId).toBeUndefined();
    }

    expect(actualMentions ?? []).toHaveLength(sourceMentions?.length ?? 0);
    for (const [mentionIndex, sourceMention] of (sourceMentions ?? []).entries()) {
      const actualMention = actualMentions?.[mentionIndex];
      expect(actualMention).toBeDefined();
      if (!actualMention) continue;
      const { id: actualMentionId, ...actualMentionSemantic } = actualMention;
      const { id: _sourceMentionId, ...sourceMentionSemantic } = sourceMention;
      expect(actualMentionSemantic).toEqual(sourceMentionSemantic);
      expect(actualMentionId).toMatch(CANONICAL_UUID);
      expect(actualMentionId).not.toBe(_sourceMentionId);
      expect(sourceIdentityIds).not.toContain(actualMentionId);
      placedIdentityIds.push(actualMentionId);
    }
  }

  expect(new Set(placedIdentityIds).size).toBe(placedIdentityIds.length);
}
