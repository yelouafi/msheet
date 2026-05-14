import type { GridRendererSessionAdapter } from "@msheet/renderer";
import { session } from "./spreadsheet-runtime";

export function getGridRendererSessionAdapter(): GridRendererSessionAdapter {
  return session;
}
