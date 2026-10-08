import {expect, it, vi} from "vitest";
import {openPersistedWorkbookSession} from "../workbook-session-persistence";

it("creates a scheduler per replacement session and abandons the previous paused command", async () => {
  let hold = false;
  const schedulers: ReturnType<typeof vi.fn>[] = [];
  const owner = await openPersistedWorkbookSession({
    backend: {load: async () => null, save: async () => {}}, runtime: {}, onError: vi.fn(), onState: () => {},
    createPreparationScheduler: () => {
      const schedule = vi.fn(() => hold ? new Promise<void>(() => {}) : Promise.resolve());
      schedulers.push(schedule);
      return schedule;
    },
  });
  const previous = owner.session;
  await previous.execute({kind: "cells.write", sheetId: "sheet-1", writes:
    Array.from({length: 400}, (_, row) => ({row, col: 0, input: `=${row}+1`})),
  });
  hold = true;
  schedulers[0].mockClear();
  const document = previous.snapshot().workbook.document();
  const pending = previous.execute({kind: "workbook.recalculate", mode: "all"});
  await vi.waitFor(() => expect(schedulers[0]).toHaveBeenCalledOnce());
  const replacement = owner.replaceDocument(document);
  expect(await pending).toMatchObject({status: "rejected", code: "disposed"});
  expect(schedulers).toHaveLength(2);
  expect(replacement.snapshot().workbook.document()).toEqual(document);
  const next = replacement.execute({kind: "workbook.recalculate", mode: "all"});
  await vi.waitFor(() => expect(schedulers[1]).toHaveBeenCalledOnce());
  owner.dispose();
  expect(await next).toMatchObject({status: "rejected", code: "disposed"});
  await owner.flush();
});
