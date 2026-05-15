import { describe, expect, it } from "vitest";
import { createGridContextMenuViewModel } from "../grid-context-menu-view-model";

describe("grid context menu view model", () => {
  it("derives root and submenu placement from the semantic menu model", () => {
    const viewModel = createGridContextMenuViewModel({
      model: createContextMenuModel(),
      state: {
        kind: "cell",
        x: 280,
        y: 170,
      },
      viewportSize: {
        height: 500,
        width: 320,
      },
    });

    expect(viewModel).toMatchObject({
      rootRect: {
        left: 56,
        top: 170,
        width: 256,
      },
      submenus: {
        pasteSpecial: {
          left: -166,
          top: -4,
          width: 172,
        },
        tableStructural: {
          left: -238,
          top: -174,
          width: 244,
        },
      },
    });
  });

  it("opens submenus to the right when the viewport has room", () => {
    const viewModel = createGridContextMenuViewModel({
      model: createContextMenuModel(),
      state: {
        kind: "cell",
        x: 8,
        y: 24,
      },
      viewportSize: {
        height: 600,
        width: 800,
      },
    });

    expect(viewModel?.submenus.pasteSpecial).toEqual({
      left: 242,
      top: -4,
      width: 172,
    });
    expect(viewModel?.submenus.tableStructural).toEqual({
      left: 242,
      top: -4,
      width: 244,
    });
  });
});

function createContextMenuModel() {
  return {
    sections: [
      {
        kind: "clipboard",
        items: [
          { kind: "cut" },
          { kind: "copy" },
          { kind: "paste" },
          { kind: "insertClipboardCells" },
          {
            kind: "pasteSpecial",
            items: [
              { kind: "pasteSpecialMode", mode: "values" },
              { kind: "pasteSpecialMode", mode: "formats" },
              { kind: "pasteSpecialMode", mode: "formula" },
              { kind: "pasteSpecialMode", mode: "column-width" },
            ],
          },
        ],
      },
      {
        kind: "clear",
        items: [
          { kind: "clearContent" },
          { kind: "clearFormatting" },
          { kind: "clearAll" },
        ],
      },
      {
        kind: "rowStructural",
        items: [
          {
            kind: "tableStructural",
            rowItems: [
              { kind: "insertTableRowsAbove" },
              { kind: "insertTableRowsBelow" },
              { kind: "deleteTableRows" },
            ],
            columnItems: [
              { kind: "insertTableColumnsLeft" },
              { kind: "insertTableColumnsRight" },
              { kind: "deleteTableColumns" },
            ],
          },
          { kind: "insertRowsAbove" },
          { kind: "insertRowsBelow" },
          { kind: "deleteRows" },
        ],
      },
    ],
  };
}
