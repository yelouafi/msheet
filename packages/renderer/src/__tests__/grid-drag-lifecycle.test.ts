import { describe, expect, it } from "vitest";
import {
  createGridDragLifecycleSession,
  type GridDragLifecycleController,
} from "../grid-drag-lifecycle";

interface TestDragModel {
  target: string | null;
  updates: number;
}

interface TestDragIntent {
  kind: "commit-test-drag";
  target: string | null;
  updates: number;
}

describe("grid drag lifecycle session", () => {
  it("owns controller model and preview state across a drag", () => {
    const session = createGridDragLifecycleSession<
      TestDragModel,
      string,
      string,
      TestDragIntent
    >();
    const controller = createTestController();

    expect(session.getSnapshot()).toEqual({
      active: false,
      model: null,
      preview: null,
    });
    expect(session.update("ignored")).toBeNull();
    expect(session.stop({ commit: true, target: "ignored" })).toBeNull();

    expect(session.start(controller)).toEqual({
      active: true,
      model: { target: null, updates: 0 },
      preview: "pending:0",
    });
    expect(session.update("A")).toEqual({
      active: true,
      model: { target: "A", updates: 1 },
      preview: "A:1",
    });

    expect(session.stop({ commit: true, target: "B" })).toEqual({
      active: false,
      intent: {
        kind: "commit-test-drag",
        target: "B",
        updates: 1,
      },
      model: null,
      preview: null,
    });
    expect(session.getSnapshot()).toEqual({
      active: false,
      model: null,
      preview: null,
    });
  });

  it("can clear an active drag without calling stop", () => {
    const session = createGridDragLifecycleSession<
      TestDragModel,
      string,
      string,
      TestDragIntent
    >();

    session.start(createTestController());
    session.update("A");

    expect(session.clear()).toEqual({
      active: false,
      model: null,
      preview: null,
    });
    expect(session.update("B")).toBeNull();
  });
});

function createTestController(): GridDragLifecycleController<
  TestDragModel,
  string,
  string,
  TestDragIntent
> {
  return {
    getPreview: (model) => model
      ? `${model.target ?? "pending"}:${model.updates}`
      : null,
    start: () => ({
      target: null,
      updates: 0,
    }),
    stop: ({ commit, model, target }) => ({
      intent: commit
        ? {
            kind: "commit-test-drag",
            target,
            updates: model.updates,
          }
        : null,
      model: null,
    }),
    update: ({ model, target }) => ({
      target,
      updates: model.updates + 1,
    }),
  };
}
