import { GRID_CELL_EDITOR_BORDER_WIDTH, getGridCellEditorVerticalInsets,
  type GridCellEditorOverlayViewModel } from "./cell-editor-overlay-view-model";

/** Host measurements exclude padding and borders, and use CSS pixels. */
export function createMeasuredGridCellEditorViewModel(model: GridCellEditorOverlayViewModel,
  content: {readonly width: number; readonly height: number} | null) {
  const valid = (value: number | undefined, fallback: number) => value !== undefined && Number.isFinite(value) && value >= 0 ? value : fallback;
  const scale = model.scale ?? 1, borderWidth = GRID_CELL_EDITOR_BORDER_WIDTH * scale;
  const contentHeight = Math.max(model.lineHeight, valid(content?.height, model.lineHeight));
  const vertical = getGridCellEditorVerticalInsets(model.cellHeight, contentHeight, model.verticalAlign, borderWidth, scale);
  const horizontalPadding = parseFloat(model.editorTextStyle.paddingLeft) + parseFloat(model.editorTextStyle.paddingRight);
  const width = Math.max(model.cellWidth, valid(content?.width, 0) + horizontalPadding + borderWidth * 2);
  const height = Math.max(model.cellHeight, contentHeight + vertical.top + vertical.bottom + borderWidth * 2);
  const clip = model.clipRect;
  const left = clip ? Math.max(0, clip.left - model.rect.left) : 0;
  const top = clip ? Math.max(0, clip.top - model.rect.top) : 0;
  const right = clip ? Math.max(0, model.rect.left + width - clip.left - clip.width) : 0;
  const bottom = clip ? Math.max(0, model.rect.top + height - clip.top - clip.height) : 0;
  const visible = left + right < width && top + bottom < height;
  const clipPath = clip ? visible ? `inset(${top}px ${right}px ${bottom}px ${left}px)` : "inset(100%)" : undefined;
  return {borderWidth, width, height, visible, clipPath,
    rect: {...model.rect, width, height},
    textStyle: {...model.editorTextStyle, paddingTop: `${vertical.top}px`, paddingBottom: `${vertical.bottom}px`}};
}
