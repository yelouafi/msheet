import type {
  CSSProperties,
  RefObject,
} from "react";
import {
  type GridRootElementHostModel,
} from "./spreadsheet-ui-renderer";

export interface GridRootElementProps {
  "data-testid": string;
  className: string;
  ref: RefObject<HTMLDivElement | null>;
  style: CSSProperties;
  tabIndex: number;
}

export interface GridRootElementPropsInput {
  gridRef: RefObject<HTMLDivElement | null>;
  host: GridRootElementHostModel;
}

export interface GridRootFocusInput {
  gridRef: RefObject<HTMLDivElement | null>;
  isEditingCell: boolean;
}

export function getGridRootElementProps({
  gridRef,
  host,
}: GridRootElementPropsInput): GridRootElementProps {
  return {
    ref: gridRef,
    "data-testid": host.testId,
    className: host.className,
    style: host.style,
    tabIndex: host.tabIndex,
  };
}

export function syncGridRootFocus({
  gridRef,
  isEditingCell,
}: GridRootFocusInput) {
  if (isEditingCell) return;
  gridRef.current?.focus();
}
