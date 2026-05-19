import { describe, expect, it } from "vitest";
import { createGridContextMenuViewModel } from "../grid-context-menu-view-model";

describe("grid context menu view model", () => {
  it("wraps the session menu model with the renderer-owned anchor", () => {
    expect(createGridContextMenuViewModel({
      model: {
        sections: [{
          kind: "clipboard",
          items: [{
            command: { kind: "copy" },
            enabled: true,
            kind: "copy",
          }],
        }],
      },
      state: {
        kind: "cell",
        x: 280,
        y: 170,
      },
    })).toEqual({
      anchorPoint: {
        x: 280,
        y: 170,
      },
      id: "grid-context-menu:cell",
      kind: "grid-context-menu",
      model: {
        sections: [{
          kind: "clipboard",
          items: [{
            command: { kind: "copy" },
            enabled: true,
            kind: "copy",
          }],
        }],
      },
      state: {
        kind: "cell",
        x: 280,
        y: 170,
      },
    });
  });

  it("does not produce a menu without both model and state", () => {
    expect(createGridContextMenuViewModel({
      model: null,
      state: {
        kind: "cell",
        x: 280,
        y: 170,
      },
    })).toBeNull();
    expect(createGridContextMenuViewModel({
      model: {
        sections: [],
      },
      state: null,
    })).toBeNull();
  });
});
