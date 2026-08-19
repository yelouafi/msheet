import type {
  CellCommentThread,
  ThreadedComment,
  ThreadedCommentMention,
  ThreadedCommentPerson,
} from "@msheet/core/types";

export const MAX_THREADED_COMMENTS_PER_SHEET = 100_000;
export const MAX_THREADED_COMMENT_PERSONS = 100_000;
export const MAX_THREADED_COMMENT_MENTIONS = 1_000;
export const MAX_THREADED_COMMENT_TEXT_LENGTH = 32_767;

const UUID_RE = /^(?:\{)?([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})(?:\})?$/i;
const ISO_TIMESTAMP_RE = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.\d+)?(?:Z|([+-])(\d{2}):(\d{2}))?$/;

export function normalizeThreadedCommentUuid(value: unknown): string | undefined {
  if (typeof value !== "string") return undefined;
  const match = value.trim().match(UUID_RE);
  return match?.[1]?.toLowerCase();
}

export function normalizeThreadedCommentTimestamp(value: unknown): string | undefined {
  if (typeof value !== "string") return undefined;
  const trimmed = value.trim();
  const match = trimmed.match(ISO_TIMESTAMP_RE);
  if (!match) return undefined;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const hour = Number(match[4]);
  const minute = Number(match[5]);
  const second = Number(match[6]);
  const offsetHour = Number(match[8] ?? 0);
  const offsetMinute = Number(match[9] ?? 0);
  const daysInMonth = new Date(Date.UTC(year, month, 0)).getUTCDate();
  if (
    month < 1
    || month > 12
    || day < 1
    || day > daysInMonth
    || hour > 23
    || minute > 59
    || second > 59
    || offsetHour > 14
    || offsetMinute > 59
    || (offsetHour === 14 && offsetMinute !== 0)
  ) return undefined;
  const timestamp = new Date(/[zZ]|[+-]\d{2}:\d{2}$/.test(trimmed) ? trimmed : `${trimmed}Z`);
  return Number.isFinite(timestamp.getTime()) ? timestamp.toISOString() : undefined;
}

function normalizeOptionalString(value: unknown): string | undefined | null {
  if (value === undefined) return undefined;
  if (typeof value !== "string") return null;
  const trimmed = value.trim();
  return trimmed || undefined;
}

export function normalizeCellCommentThread(value: unknown): CellCommentThread | undefined {
  if (!value || typeof value !== "object") return undefined;
  const source = value as { persons?: unknown; comments?: unknown };
  if (!Array.isArray(source.persons) || !Array.isArray(source.comments)) return undefined;
  if (
    source.persons.length > MAX_THREADED_COMMENT_PERSONS
    || source.comments.length === 0
    || source.comments.length > MAX_THREADED_COMMENTS_PER_SHEET
  ) return undefined;

  const persons: ThreadedCommentPerson[] = [];
  const personsById = new Map<string, ThreadedCommentPerson>();
  for (const candidate of source.persons) {
    if (!candidate || typeof candidate !== "object") return undefined;
    const person = candidate as Record<string, unknown>;
    const id = normalizeThreadedCommentUuid(person.id);
    const displayName = normalizeOptionalString(person.displayName);
    const userId = normalizeOptionalString(person.userId);
    const providerId = normalizeOptionalString(person.providerId);
    if (!id || !displayName || userId === null || providerId === null || personsById.has(id)) {
      return undefined;
    }
    const normalized: ThreadedCommentPerson = {
      id,
      displayName,
      ...(userId ? { userId } : {}),
      ...(providerId ? { providerId } : {}),
    };
    persons.push(normalized);
    personsById.set(id, normalized);
  }

  const comments: ThreadedComment[] = [];
  const commentIds = new Set<string>();
  const mentionIds = new Set<string>();
  const usedPersonIds = new Set<string>();
  let rootCount = 0;
  for (const candidate of source.comments) {
    if (!candidate || typeof candidate !== "object") return undefined;
    const comment = candidate as Record<string, unknown>;
    const id = normalizeThreadedCommentUuid(comment.id);
    const parentId = comment.parentId === undefined
      ? undefined
      : normalizeThreadedCommentUuid(comment.parentId);
    const personId = normalizeThreadedCommentUuid(comment.personId);
    const createdAt = normalizeThreadedCommentTimestamp(comment.createdAt);
    if (
      !id
      || commentIds.has(id)
      || !personId
      || !personsById.has(personId)
      || !createdAt
      || typeof comment.text !== "string"
      || comment.text.length > MAX_THREADED_COMMENT_TEXT_LENGTH
      || (comment.done !== undefined && typeof comment.done !== "boolean")
      || (comment.parentId !== undefined && !parentId)
      || (parentId !== undefined && !commentIds.has(parentId))
    ) return undefined;
    if (parentId === undefined) rootCount += 1;
    commentIds.add(id);
    usedPersonIds.add(personId);

    let mentions: ThreadedCommentMention[] | undefined;
    if (comment.mentions !== undefined) {
      if (
        !Array.isArray(comment.mentions)
        || comment.mentions.length > MAX_THREADED_COMMENT_MENTIONS
      ) return undefined;
      mentions = [];
      for (const candidateMention of comment.mentions) {
        if (!candidateMention || typeof candidateMention !== "object") return undefined;
        const mention = candidateMention as Record<string, unknown>;
        const mentionId = normalizeThreadedCommentUuid(mention.id);
        const mentionPersonId = normalizeThreadedCommentUuid(mention.personId);
        if (
          !mentionId
          || mentionIds.has(mentionId)
          || !mentionPersonId
          || !personsById.has(mentionPersonId)
          || !Number.isInteger(mention.startIndex)
          || !Number.isInteger(mention.length)
          || (mention.startIndex as number) < 0
          || (mention.length as number) < 1
          || (mention.startIndex as number) + (mention.length as number) > comment.text.length
        ) return undefined;
        mentionIds.add(mentionId);
        usedPersonIds.add(mentionPersonId);
        mentions.push({
          id: mentionId,
          personId: mentionPersonId,
          startIndex: mention.startIndex as number,
          length: mention.length as number,
        });
      }
    }
    comments.push({
      id,
      ...(parentId ? { parentId } : {}),
      personId,
      createdAt,
      text: comment.text,
      ...(comment.done !== undefined ? { done: comment.done } : {}),
      ...(mentions && mentions.length > 0 ? { mentions } : {}),
    });
  }
  if (rootCount !== 1) return undefined;

  return {
    persons: persons.filter((person) => usedPersonIds.has(person.id)),
    comments,
  };
}

export function cloneCellCommentThread(
  thread: CellCommentThread | null | undefined,
): CellCommentThread | undefined {
  if (!thread) return undefined;
  return {
    persons: thread.persons.map((person) => ({ ...person })),
    comments: thread.comments.map((comment) => ({
      ...comment,
      mentions: comment.mentions?.map((mention) => ({ ...mention })),
    })),
  };
}
