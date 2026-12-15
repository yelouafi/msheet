const COLOR_PRESET_ROWS: string[][] = [
  ["#ffffff", "#d7e3fc", "#fce8e6", "#feefe3", "#fff4c2", "#d7f4df", "#d7f0f8", "#e7e3fd", "#fce7f3"],
  ["#d0d4dc", "#a8c7fa", "#f6aea9", "#fbc28b", "#fdd663", "#a8e6c3", "#9adbe8", "#c5b8ff", "#f6b8da"],
  ["#9aa0ac", "#669df6", "#f28b82", "#ff8a50", "#fbbc04", "#34a853", "#46bdc6", "#9c7cf7", "#e84298"],
  ["#5f6368", "#4285f4", "#ea4335", "#ff6d01", "#d69200", "#0f9d58", "#0097a7", "#7e57c2", "#c2185b"],
  ["#000000", "#174ea6", "#a50e0e", "#b23c17", "#8d6600", "#0b8043", "#006c7a", "#5b2ab9", "#8e2457"],
];

export const COLOR_PRESETS = COLOR_PRESET_ROWS.flat();
export const COLOR_PRESET_SET = new Set(COLOR_PRESETS);

// Document colors the pickers start from (data, not chrome): the automatic text and fill colors and the first custom tab color.
export const DEFAULT_TEXT_PICKER_COLOR = "#000000";
export const DEFAULT_FILL_PICKER_COLOR = "#ffffff";
export const DEFAULT_CUSTOM_TAB_COLOR = "#107c41";

/** A white document color needs an outline to stay visible on a white surface. */
export const isWhiteDocumentColor = (color: string | undefined): boolean => color?.toLowerCase() === DEFAULT_FILL_PICKER_COLOR;

export function ResetColorIcon() {
  return (
    <span className="relative flex h-5 w-5 items-center justify-center rounded border border-border-strong bg-surface">
      <span
        className="absolute inset-[1px] rounded-sm bg-surface"
        aria-hidden="true"
      />
      <span
        className="absolute inset-x-[2px] top-1/2 h-[1.5px] -rotate-45 rounded-full bg-accent"
        aria-hidden="true"
      />
      <span
        className="absolute inset-y-[2px] right-[5px] w-[1.5px] rotate-45 rounded-full bg-accent"
        aria-hidden="true"
      />
    </span>
  );
}
