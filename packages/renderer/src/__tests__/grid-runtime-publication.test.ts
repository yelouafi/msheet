import { describe, expect, it } from "vitest";
import { createGridRuntimePublication } from "../grid-runtime-publication";

describe("grid runtime publication", () => {
  it("coalesces renderer model requests and preserves listener order", async () => {
    const publication = createGridRuntimePublication();
    const calls: string[] = [];

    publication.subscribeRendererModel(() => {
      calls.push("first");
    });
    publication.subscribeRendererModel(() => {
      calls.push("second");
    });

    publication.requestRendererModelNotification();
    publication.requestRendererModelNotification();

    expect(calls).toEqual([]);

    await flushRuntimePublicationMicrotasks();

    expect(calls).toEqual(["first", "second"]);
  });

  it("flushes renderer model requests without a deferred duplicate", async () => {
    const publication = createGridRuntimePublication();
    const calls: string[] = [];

    publication.subscribeRendererModel(() => {
      calls.push("renderer");
    });

    publication.requestRendererModelNotification();
    publication.flushRendererModelNotification();

    expect(calls).toEqual(["renderer"]);

    await flushRuntimePublicationMicrotasks();

    expect(calls).toEqual(["renderer"]);
  });

  it("preserves sheet overlay request and flush timing", async () => {
    const publication = createGridRuntimePublication();
    const calls: string[] = [];

    publication.subscribeSheetOverlayModel(() => {
      calls.push("sheet");
    });

    publication.requestSheetOverlayModelNotification();
    publication.flushSheetOverlayModelNotification();

    expect(calls).toEqual(["sheet"]);

    await flushRuntimePublicationMicrotasks();

    expect(calls).toEqual(["sheet", "sheet"]);
  });

  it("uses a listener snapshot during immediate notification", () => {
    const publication = createGridRuntimePublication();
    const calls: string[] = [];
    let unsubscribeSecond: () => void = () => undefined;

    publication.subscribeRendererModel(() => {
      calls.push("first");
      unsubscribeSecond();
    });
    unsubscribeSecond = publication.subscribeRendererModel(() => {
      calls.push("second");
    });

    publication.notifyRendererModelListeners();

    expect(calls).toEqual(["first", "second"]);
  });

  it("cleans up subscriptions and queued work", async () => {
    const publication = createGridRuntimePublication();
    const calls: string[] = [];
    const unsubscribe = publication.subscribeRendererModel(() => {
      calls.push("renderer");
    });

    unsubscribe();
    publication.requestRendererModelNotification();
    await flushRuntimePublicationMicrotasks();

    expect(calls).toEqual([]);

    publication.subscribeRendererModel(() => {
      calls.push("disposed");
    });
    publication.requestRendererModelNotification();
    publication.dispose();
    publication.notifyRendererModelListeners();
    await flushRuntimePublicationMicrotasks();

    expect(calls).toEqual([]);

    const unsubscribeAfterDispose = publication.subscribeRendererModel(() => {
      calls.push("after-dispose");
    });
    unsubscribeAfterDispose();
    publication.notifyRendererModelListeners();

    expect(calls).toEqual([]);
  });
});

function flushRuntimePublicationMicrotasks(): Promise<void> {
  return new Promise((resolve) => {
    const host = globalThis as {
      queueMicrotask?: (callback: () => void) => void;
    };
    if (typeof host.queueMicrotask === "function") {
      host.queueMicrotask(resolve);
      return;
    }

    Promise.resolve().then(resolve);
  });
}
