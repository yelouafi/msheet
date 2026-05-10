import { describe, expect, it } from "vitest";
import {
  createAutofillDragController,
  createAutofillDragModel,
  resolveAutofillDragStop,
  updateAutofillDragModel,
} from "../autofill-drag";

describe("autofill drag model", () => {
  it("updates previews from resolved targets", () => {
    const model = createAutofillDragModel<{ label: string }>();

    expect(updateAutofillDragModel({
      model,
      resolvePreview: (target) => ({ label: `${target.row}:${target.col}` }),
      target: { row: 2, col: 3 },
    })).toEqual({
      preview: { label: "2:3" },
      target: { row: 2, col: 3 },
    });
  });

  it("preserves the current preview when no target resolves during move", () => {
    const model = {
      preview: { label: "2:3" },
      target: { row: 2, col: 3 },
    };

    expect(updateAutofillDragModel({
      model,
      resolvePreview: () => ({ label: "unused" }),
      target: null,
    })).toBe(model);
  });

  it("emits commit intents only when the stop target has a preview", () => {
    const model = createAutofillDragModel<{ label: string }>();

    expect(resolveAutofillDragStop({
      commit: true,
      model,
      resolvePreview: (target) => ({ label: `${target.row}:${target.col}` }),
      target: { row: 4, col: 1 },
    })).toEqual({
      intent: {
        kind: "commit-autofill",
        target: { row: 4, col: 1 },
      },
      model: {
        preview: null,
        target: null,
      },
    });

    expect(resolveAutofillDragStop({
      commit: true,
      model,
      resolvePreview: () => null,
      target: { row: 4, col: 1 },
    })).toEqual({
      intent: null,
      model: {
        preview: null,
        target: null,
      },
    });
  });

  it("clears without committing on cancel or missing stop target", () => {
    const model = {
      preview: { label: "2:3" },
      target: { row: 2, col: 3 },
    };

    expect(resolveAutofillDragStop({
      commit: false,
      model,
      resolvePreview: () => ({ label: "unused" }),
      target: { row: 4, col: 1 },
    })).toEqual({
      intent: null,
      model: {
        preview: null,
        target: null,
      },
    });

    expect(resolveAutofillDragStop({
      commit: true,
      model,
      resolvePreview: () => ({ label: "unused" }),
      target: null,
    })).toEqual({
      intent: null,
      model: {
        preview: null,
        target: null,
      },
    });
  });

  it("exposes the standard renderer drag lifecycle controller shape", () => {
    const controller = createAutofillDragController({
      resolvePreview: (target) => ({ label: `${target.row}:${target.col}` }),
    });

    const model = controller.start();
    const moved = controller.update({
      model,
      target: { row: 2, col: 3 },
    });

    expect(controller.getPreview(moved)).toEqual({ label: "2:3" });
    expect(controller.stop({
      commit: true,
      model: moved,
      target: { row: 4, col: 1 },
    })).toEqual({
      intent: {
        kind: "commit-autofill",
        target: { row: 4, col: 1 },
      },
      model: null,
    });
  });
});
