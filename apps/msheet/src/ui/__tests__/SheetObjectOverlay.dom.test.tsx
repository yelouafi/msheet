// @vitest-environment jsdom

import { cleanup, render, within } from "@testing-library/react";
import { afterEach, describe, expect, it } from "vitest";
import type { GridSheetObjectOverlayViewModel } from "../spreadsheet-ui-renderer";
import { SheetObjectOverlay } from "../SheetObjectOverlay";

afterEach(cleanup);

describe("sheet object overlay", () => {
  it("renders a durable embedded image payload with accessible text", () => {
    const anchor = {
      cell: { row: 1, col: 2 },
      offsetX: 3,
      offsetY: 4,
      width: 120,
      height: 80,
    };
    const imageObject = {
      id: "image-1",
      kind: "image" as const,
      name: "Logo",
      sheetId: "sheet-1",
      anchor,
      zIndex: 1,
      image: {
        contentType: "image/png" as const,
        data: "iVBORw0KGgo=",
        description: "Company logo",
      },
    };
    const model: GridSheetObjectOverlayViewModel = {
      id: "sheet-object-overlay",
      kind: "sheet-object-overlay",
      selectedObjectId: null,
      objects: [{
        id: imageObject.id,
        kind: "sheet-object",
        name: imageObject.name,
        object: imageObject,
        anchor,
        rect: { left: 10, top: 20, width: 120, height: 80 },
        selected: false,
        sheetRect: { left: 10, top: 20, width: 120, height: 80 },
        zIndex: 1,
      }],
      commands: {
        createDeleteCommand: (objectId) => ({ kind: "delete", objectId }),
        createDuplicateCommand: (objectId) => ({ kind: "duplicate", objectId }),
        createSelectCommand: (objectId) => ({ kind: "select", objectId }),
        createUpdateAnchorCommand: (objectId, nextAnchor) => ({
          kind: "update-anchor",
          objectId,
          anchor: nextAnchor,
        }),
        createUpdateAnchorFromSheetRectCommand: (objectId, sheetRect) => ({
          kind: "update-rect",
          objectId,
          sheetRect,
        }),
        dispatchCommand: () => false,
        dispatchCommandAsync: async () => ({ ok: true, changed: false }),
      },
    };

    const { container } = render(<SheetObjectOverlay model={model} />);
    const image = within(container).getByRole("img", { name: "Company logo" });

    expect(image.getAttribute("src")).toBe("data:image/png;base64,iVBORw0KGgo=");
    expect(within(container).queryByTestId("chart-render-image-1")).toBeNull();
  });
});
