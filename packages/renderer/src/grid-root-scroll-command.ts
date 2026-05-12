import type { GridViewportScrollSnapshot } from "./grid-client-point";

export type GridRootScrollCommand =
  | GridRootApplyScrollCommand
  | GridRootNoopScrollCommand;

export interface GridRootApplyScrollCommand {
  scroll: GridViewportScrollSnapshot;
  type: "apply-scroll";
}

export interface GridRootNoopScrollCommand {
  type: "none";
}

export interface GridRootScrollCommandInput {
  currentScroll: GridViewportScrollSnapshot;
  nextScroll: GridViewportScrollSnapshot;
}

export function createGridRootScrollCommand({
  currentScroll,
  nextScroll,
}: GridRootScrollCommandInput): GridRootScrollCommand {
  if (isSameGridRootScroll(currentScroll, nextScroll)) {
    return {
      type: "none",
    };
  }

  return {
    scroll: nextScroll,
    type: "apply-scroll",
  };
}

export function isGridRootApplyScrollCommand(
  command: GridRootScrollCommand,
): command is GridRootApplyScrollCommand {
  return command.type === "apply-scroll";
}

export function isSameGridRootScroll(
  a: GridViewportScrollSnapshot,
  b: GridViewportScrollSnapshot,
): boolean {
  return a.scrollLeft === b.scrollLeft && a.scrollTop === b.scrollTop;
}
