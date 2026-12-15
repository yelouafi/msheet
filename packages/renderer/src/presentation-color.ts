import type {ColorSpec} from "@msheet/core/types";
export function presentationColor(color: ColorSpec | undefined): string | undefined {
  if (color !== undefined && typeof color !== "string") throw new TypeError("Presentation requires resolved concrete colors.");
  return color;
}
