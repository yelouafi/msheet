import type {WorkbookObjectResizeHandle} from "@msheet/interaction";

export function createWorkbookObjectResizeHandles(rect: {width: number; height: number}) {
  return (["nw", "n", "ne", "e", "se", "s", "sw", "w"] as WorkbookObjectResizeHandle[]).map(handle => ({handle,
      rect: {left: handle.includes("w") ? 0 : handle.includes("e") ? rect.width - 8 : (rect.width - 8) / 2,
        top: handle.includes("n") ? 0 : handle.includes("s") ? rect.height - 8 : (rect.height - 8) / 2, width: 8, height: 8}, cursor: `${handle}-resize`}));
}
