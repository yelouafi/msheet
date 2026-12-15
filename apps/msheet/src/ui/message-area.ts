/**
 * The one message area under the formula bar (docs/ui-shell.md, "Shell layout"): which notice is visible.
 * Priority: command confirmation > save failure > errors > validation feedback > file warnings > information. Within a
 * tier the most recently posted notice wins. A command confirmation (the direct answer to an explicit command, such as
 * Save) is shown at once and stays on top for its lifetime, even over a notice the user cycled to. Confirmations and
 * information notices time out; every other notice stays until its source clears it (a confirmed successful save, a
 * dismissal, the session's next command).
 */
export type MessageAreaTier = "confirmation" | "saveFailure" | "error" | "validation" | "warning" | "info";

const TIER_RANK: Readonly<Record<MessageAreaTier, number>> = {confirmation: 0, saveFailure: 1, error: 2, validation: 3, warning: 4, info: 5};
const expires = (tier: MessageAreaTier) => tier === "info" || tier === "confirmation";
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

/** Live notices in display order (priority, then most recent first); expired timed notices are dropped. */
export function orderMessageAreaEntries<T extends MessageAreaEntry>(entries: readonly T[], now: number): {ordered: T[]; nextExpiry: number | null} {
  let nextExpiry: number | null = null;
  const ordered = entries.filter(entry => {
    if (!expires(entry.tier)) return true;
    const expiry = entry.postedAt + INFO_NOTICE_TIMEOUT_MS;
    if (expiry <= now) return false;
    nextExpiry = nextExpiry === null ? expiry : Math.min(nextExpiry, expiry);
    return true;
  }).sort((a, b) => TIER_RANK[a.tier] - TIER_RANK[b.tier] || b.postedAt - a.postedAt);
  return {ordered, nextExpiry};
}

/**
 * The visible notice: a live command confirmation, else the one the user cycled to (`currentId`) while it is live,
 * else the highest-priority one.
 */
export function selectMessageAreaEntry<T extends MessageAreaEntry>(entries: readonly T[], now: number, currentId?: string | null): MessageAreaSelection<T> {
  const {ordered, nextExpiry} = orderMessageAreaEntries(entries, now);
  const first = ordered[0];
  const visible = (first?.tier === "confirmation" ? first : ordered.find(entry => entry.id === currentId) ?? first) ?? null;
  return {visible, queued: visible ? ordered.length - 1 : 0, nextExpiry};
}

/** The notice after `currentId` in display order, wrapping to the first ("+N more" cycles through the queue). */
export function nextMessageAreaEntry<T extends MessageAreaEntry>(entries: readonly T[], now: number, currentId: string | null): T | null {
  const {ordered} = orderMessageAreaEntries(entries, now);
  if (!ordered.length) return null;
  const index = ordered.findIndex(entry => entry.id === currentId);
  return ordered[(Math.max(index, 0) + 1) % ordered.length] ?? null;
}
