import { describe, expect, it } from "vitest";
import {
  prepareTextPaste,
  type TextPastePreparationInput,
} from "@msheet/session";
import { getPreparedCellInput } from "@msheet/workbook";
import {
  TextPasteWorkerExecutor,
} from "../text-paste-worker-executor";
import type {
  TextPasteWorkerRequest,
  TextPasteWorkerResponse,
} from "../text-paste.worker";

const INPUT: TextPastePreparationInput = {
  settings: {
    dateOrderPreference: "mdy",
    decimalSeparator: ".",
    functionLanguage: "en",
    locale: "en-US",
    thousandsSeparator: ",",
  },
  text: "North\t25%",
};

class FakeWorker {
  onerror: ((event: ErrorEvent) => void) | null = null;
  onmessage: ((event: MessageEvent<TextPasteWorkerResponse>) => void) | null = null;
  postedMessage: TextPasteWorkerRequest | null = null;
  terminated = false;

  postMessage(message: TextPasteWorkerRequest): void {
    this.postedMessage = message;
  }

  terminate(): void {
    this.terminated = true;
  }

  complete(): void {
    if (!this.postedMessage) throw new Error("Expected a worker request.");
    this.onmessage?.({
      data: {
        id: this.postedMessage.id,
        prepared: prepareTextPaste(this.postedMessage.input),
      },
    } as MessageEvent<TextPasteWorkerResponse>);
  }
}

describe("TextPasteWorkerExecutor", () => {
  it("keeps small clipboard payloads on the synchronous path", async () => {
    let workerCreated = false;
    const executor = new TextPasteWorkerExecutor(() => {
      workerCreated = true;
      return new FakeWorker() as unknown as Worker;
    }, 1_000);

    const prepared = await executor.prepare(INPUT);

    expect(workerCreated).toBe(false);
    expect(Array.from({ length: prepared.kinds.length }, (_, index) => (
      getPreparedCellInput(prepared, index)
    ))).toEqual(["North", "25%"]);
  });

  it("resolves large preparation through a reusable worker", async () => {
    const worker = new FakeWorker();
    const executor = new TextPasteWorkerExecutor(
      () => worker as unknown as Worker,
      1,
    );

    const pending = executor.prepare(INPUT);
    expect(worker.postedMessage?.input).toEqual(INPUT);
    worker.complete();

    const prepared = await pending;
    expect(Array.from({ length: prepared.kinds.length }, (_, index) => (
      getPreparedCellInput(prepared, index)
    ))).toEqual(["North", "25%"]);
    expect(worker.terminated).toBe(false);
  });

  it("rejects pending work when disposed", async () => {
    const worker = new FakeWorker();
    const executor = new TextPasteWorkerExecutor(
      () => worker as unknown as Worker,
      1,
    );
    const pending = executor.prepare(INPUT);

    executor.dispose();

    await expect(pending).rejects.toThrow("disposed");
    expect(worker.terminated).toBe(true);
  });
});
