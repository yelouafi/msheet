/**
 * The one message area under the formula bar (docs/ui-shell.md, "Shell layout"): which notice is visible.
 * Priority: save failure > errors > validation feedback > file warnings > information. Within a tier the most
 * recently posted notice wins. Only information notices time out; every other notice stays until its source clears
 * it (a confirmed successful save, a dismissal, the session's next command).
 */
export type MessageAreaTier = "saveFailure" | "error" | "validation" | "warning" | "info";

const TIER_RANK: Readonly<Record<MessageAreaTier, number>> = {saveFailure: 0, error: 1, validation: 2, warning: 3, info: 4};
export const INFO_NOTICE_TIMEOUT_MS = 5_000;

export interface MessageAreaEntry {
  readonly id: string;
  readonly tier: MessageAreaTier;
  /** Milliseconds (same clock as `now`) when the notice was first shown. */
  readonly postedAt: number;
}

export interface MessageAreaSelection<T extends MessageAreaEntry> {
  /** The notice to show, or null when the area collapses. */
  readonly visible: T | null;
  /** Live notices waiting behind the visible one. */
  readonly queued: number;
  /** When the next live information notice expires (the area re-selects then), or null. */
  readonly nextExpiry: number | null;
}

/**
 * Whether the save failure notice is shown after the autosave state `next`, given whether it was shown before. A
 * failure appears on "error" and stays through a retry ("saving", or another "error"); only a confirmed "saved"
 * clears it. Other states keep the previous answer.
 */
export function nextSaveFailureShown(shown: boolean, next: string | undefined): boolean {
  return next === "error" ? true : next === "saved" ? false : shown;
}

/** Live notices in display order (priority, then most recent first); expired information notices are dropped. */
export function orderMessageAreaEntries<T extends MessageAreaEntry>(entries: readonly T[], now: number): {ordered: T[]; nextExpiry: number | null} {
  let nextExpiry: number | null = null;
  const ordered = entries.filter(entry => {
    if (entry.tier !== "info") return true;
    const expiry = entry.postedAt + INFO_NOTICE_TIMEOUT_MS;
    if (expiry <= now) return false;
    nextExpiry = nextExpiry === null ? expiry : Math.min(nextExpiry, expiry);
    return true;
  }).sort((a, b) => TIER_RANK[a.tier] - TIER_RANK[b.tier] || b.postedAt - a.postedAt);
  return {ordered, nextExpiry};
}

/**
 * The visible notice: the one the user cycled to (`currentId`) while it is live, else the highest-priority one.
 */
export function selectMessageAreaEntry<T extends MessageAreaEntry>(entries: readonly T[], now: number, currentId?: string | null): MessageAreaSelection<T> {
  const {ordered, nextExpiry} = orderMessageAreaEntries(entries, now);
  const visible = ordered.find(entry => entry.id === currentId) ?? ordered[0] ?? null;
  return {visible, queued: visible ? ordered.length - 1 : 0, nextExpiry};
}

/** The notice after `currentId` in display order, wrapping to the first ("+N more" cycles through the queue). */
export function nextMessageAreaEntry<T extends MessageAreaEntry>(entries: readonly T[], now: number, currentId: string | null): T | null {
  const {ordered} = orderMessageAreaEntries(entries, now);
  if (!ordered.length) return null;
  const index = ordered.findIndex(entry => entry.id === currentId);
  return ordered[(Math.max(index, 0) + 1) % ordered.length] ?? null;
}
