import {expect, it} from "vitest";
import {createPanelCommandQueue} from "../panel-command-queue";

/** A fake workbook: a command commits only against the current revision, else it is rejected as stale. */
function workbook() {
  let revision = 1;
  const sent: number[] = [];
  const execute = async (command: {expectedRevision: number}) => {
    sent.push(command.expectedRevision);
    await Promise.resolve();
    if (command.expectedRevision !== revision) return {status: "rejected"};
    const before = revision++;
    return {status: "committed", commit: {before: {revision: before}, after: {revision}}};
  };
  return {snapshot: () => ({workbook: {revision}, historyTransparentRevisionBase: revision}), subscribe: () => () => {}, execute, sent, revision: () => revision, external: () => {revision++;}};
}

it("rebases a command queued behind the panel's own commit onto the revision that commit published", async () => {
  const book = workbook(), run = createPanelCommandQueue(book);
  const first = run({expectedRevision: 1}, book.execute), second = run({expectedRevision: 1}, book.execute);
  expect((await first).status).toBe("committed");
  expect((await second).status).toBe("committed");
  expect(book.sent).toEqual([1, 2]);
  expect(book.revision()).toBe(3);
});

it("keeps the stale guard for a publication from elsewhere", async () => {
  const book = workbook(), run = createPanelCommandQueue(book);
  book.external();
  expect((await run({expectedRevision: 1}, book.execute)).status).toBe("rejected");
  const first = run({expectedRevision: 2}, book.execute);
  book.external();
  const second = run({expectedRevision: 2}, book.execute);
  expect((await first).status).toBe("rejected");
  expect((await second).status).toBe("rejected");
  expect(book.sent).toEqual([1, 2, 2]);
});
