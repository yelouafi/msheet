/** Browser-neutral facts reported by grid and editor hosts. */
export type KeyboardTarget = "grid" | "editor";
export type EditorSurface = "cell" | "formulaBar";

export interface KeyInput {
  code?: string;
  key: string;
  shift?: boolean;
  meta?: boolean;
  ctrl?: boolean;
  alt?: boolean;
  /** An IME composition is in progress: no shortcut matches. */
  composing?: boolean;
}
