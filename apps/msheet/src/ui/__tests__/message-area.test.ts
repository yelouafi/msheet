import {describe, expect, it} from "vitest";
import {nextMessageAreaEntry, nextSaveFailureShown, selectMessageAreaEntry, type MessageAreaEntry} from "../message-area";

// docs/ui-shell.md "Shell layout": save failure > errors > validation > file warnings > information; only information
// notices time out (after 5 s); a save failure stays until a retry succeeds.
const at = (id: string, tier: MessageAreaEntry["tier"], postedAt: number): MessageAreaEntry => ({id, tier, postedAt});
const failure = at("save-failure", "saveFailure", 0), copied = at("copied", "info", 1_000);

describe("nextSaveFailureShown", () => {
  it("shows a failure from the first error through retries and clears it only on a confirmed save", () => {
    const states = ["saving", "saved", "error", "saving", "error", "saving", "idle", "saved", "saving"] as const;
    const shown: boolean[] = [];
    let current = false;
    for (const state of states) {current = nextSaveFailureShown(current, state); shown.push(current);}
    expect(shown).toEqual([false, false, true, true, true, true, true, false, false]);
  });

  it("starts hidden without persistence and shown when mounted in an error", () => {
    expect(nextSaveFailureShown(false, undefined)).toBe(false);
    expect(nextSaveFailureShown(false, "error")).toBe(true);
    expect(nextSaveFailureShown(true, undefined)).toBe(true);
  });
});

describe("selectMessageAreaEntry", () => {
  it("keeps a save failure visible when a copy notice arrives after it, and shows the copy notice once a retry succeeds", () => {
    expect(selectMessageAreaEntry([failure, copied], 1_500)).toEqual({visible: failure, queued: 1, nextExpiry: 6_000});
    expect(selectMessageAreaEntry([copied], 2_000)).toEqual({visible: copied, queued: 0, nextExpiry: 6_000});
  });

  it("times out information notices and collapses when nothing else is live", () => {
    expect(selectMessageAreaEntry([copied], 5_999)).toEqual({visible: copied, queued: 0, nextExpiry: 6_000});
    expect(selectMessageAreaEntry([copied], 6_000)).toEqual({visible: null, queued: 0, nextExpiry: null});
    expect(selectMessageAreaEntry([], 0)).toEqual({visible: null, queued: 0, nextExpiry: null});
  });

  it("keeps warnings, validation feedback and errors until their source removes them", () => {
    const warning = at("file-warnings:1", "warning", 0), validation = at("validation:3", "validation", 0), error = at("error:2", "error", 0);
    const hourLater = 3_600_000;
    expect(selectMessageAreaEntry([warning], hourLater)).toEqual({visible: warning, queued: 0, nextExpiry: null});
    expect(selectMessageAreaEntry([validation], hourLater)).toEqual({visible: validation, queued: 0, nextExpiry: null});
    expect(selectMessageAreaEntry([error], hourLater)).toEqual({visible: error, queued: 0, nextExpiry: null});
  });

  it("orders save failure > error > validation > warning > information regardless of arrival order", () => {
    const entries = [at("i", "info", 50), at("w", "warning", 40), at("v", "validation", 30), at("e", "error", 20), at("s", "saveFailure", 10)];
    const remaining = [...entries];
    const shown: string[] = [];
    while (remaining.length) {
      const {visible, queued} = selectMessageAreaEntry(remaining, 100);
      expect(queued).toBe(remaining.length - 1);
      shown.push(visible!.id);
      remaining.splice(remaining.indexOf(visible!), 1);
    }
    expect(shown).toEqual(["s", "e", "v", "w", "i"]);
  });

  it("shows the most recent notice within a tier and counts expired information notices as gone", () => {
    const older = at("error:1", "error", 100), newer = at("error:2", "error", 200), expired = at("info:1", "info", 0);
    expect(selectMessageAreaEntry([newer, older, expired], 5_000)).toEqual({visible: newer, queued: 1, nextExpiry: null});
    expect(selectMessageAreaEntry([older, newer], 5_000).visible).toBe(newer);
  });

  it("shows the notice the user cycled to while it lives, else falls back to the top one", () => {
    const validation = at("validation:1", "validation", 0);
    expect(selectMessageAreaEntry([failure, validation], 0, "validation:1")).toEqual({visible: validation, queued: 1, nextExpiry: null});
    expect(selectMessageAreaEntry([failure], 0, "validation:1")).toEqual({visible: failure, queued: 0, nextExpiry: null});
  });

  it("shows a command confirmation at once on top of sticky notices, even over a cycled-to one, until it times out", () => {
    const warning = at("file-warnings:1", "warning", 0), saved = at("save-confirmation:2", "confirmation", 1_000);
    expect(selectMessageAreaEntry([warning, failure, saved], 1_000)).toEqual({visible: saved, queued: 2, nextExpiry: 6_000});
    expect(selectMessageAreaEntry([warning, saved], 1_000, "file-warnings:1")).toEqual({visible: saved, queued: 1, nextExpiry: 6_000});
    expect(selectMessageAreaEntry([warning, saved], 5_999).visible).toBe(saved);
    expect(selectMessageAreaEntry([warning, saved], 6_000)).toEqual({visible: warning, queued: 0, nextExpiry: null});
  });
});

describe("nextMessageAreaEntry", () => {
  it("cycles through live notices in priority order and wraps", () => {
    const entries = [at("w", "warning", 0), failure, at("v", "validation", 0), at("old-info", "info", -10_000)];
    const visited: (string | undefined)[] = [];
    let current: string | null = null;
    for (let step = 0; step < 4; step++) {current = nextMessageAreaEntry(entries, 0, current)?.id ?? null; visited.push(current ?? undefined);}
    expect(visited).toEqual(["v", "w", "save-failure", "v"]);
    expect(nextMessageAreaEntry([], 0, null)).toBeNull();
  });
});
