import type { BorderLineStyle, BorderPreset } from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export function setNextBorderColor(color: string): void {
  session.setNextBorderColor(color);
  session.dismissClipboardOverlay();
}

export function setNextBorderWidth(width: number): void {
  session.setNextBorderWidth(width);
  session.dismissClipboardOverlay();
}

export function setNextBorderLineStyle(lineStyle: BorderLineStyle): void {
  session.setNextBorderLineStyle(lineStyle);
  session.dismissClipboardOverlay();
}

export function applyBorderPreset(preset: BorderPreset): void {
  session.applyBorderPreset(preset);
  session.dismissClipboardOverlay();
}
