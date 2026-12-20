import type {ComponentProps, ReactNode} from "react";
import {ChevronDownIcon, ChevronUpIcon} from "../icons";
import {cx} from "./class-names";

export type SortDirection = "ascending" | "descending";

/**
 * A compact data table (a list of records with columns). It is its own scroll container: cap its height with
 * `className` (layout only) and the header row stays visible while the body scrolls.
 */
export function DataTable({label, className, testId, children}: {label: string; className?: string; testId?: string; children: ReactNode}) {
  return <div data-testid={testId} className={cx("min-h-0 overflow-auto rounded-control border border-border", className)}>
    <table aria-label={label} className="w-full border-separate border-spacing-0 text-control text-fg">{children}</table>
  </div>;
}

/** The header row. */
export function DataTableHead({children}: {children: ReactNode}) {
  return <thead><tr>{children}</tr></thead>;
}

export type DataTableHeaderCellProps = Omit<ComponentProps<"th">, "scope" | "aria-sort" | "onClick"> & {
  /** Right-aligns the column (sizes, counts). */
  numeric?: boolean;
  /** Makes the header a sort button; `sort` names the current direction when the table is sorted by this column. */
  onSort?(): void;
  sort?: SortDirection;
  /** Hides the header text visually; it still names the column for assistive technology. */
  hideLabel?: boolean;
};

const headerCell = "sticky top-0 whitespace-nowrap border-b border-border bg-surface-muted px-2 py-1.5 font-medium text-fg-secondary";

/**
 * A column header. A sortable header (`onSort`) is a button that shows the direction and sets `aria-sort` while the
 * table is sorted by its column. `className` is for layout only (width).
 */
export function DataTableHeaderCell({numeric = false, onSort, sort, hideLabel = false, className, children, ...props}: DataTableHeaderCellProps) {
  const label = hideLabel ? <span className="sr-only">{children}</span> : children;
  return <th scope="col" aria-sort={sort} className={cx(headerCell, numeric ? "text-right" : "text-left", className)} {...props}>
    {onSort ? <button type="button" onClick={onSort}
      className={cx("inline-flex items-center gap-1 rounded-control outline-none hover:text-fg focus-visible:ring-2 focus-visible:ring-focus/30", numeric && "flex-row-reverse")}>
      {label}
      <span aria-hidden="true" className={cx("flex w-3 justify-center", sort ? "text-fg" : "invisible")}>{sort === "ascending" ? <ChevronUpIcon /> : <ChevronDownIcon />}</span>
    </button> : label}
  </th>;
}

/** A body row. Focusable rows (`tabIndex`) show focus with the hover background. `className` is for layout only. */
export function DataTableRow({className, ...props}: ComponentProps<"tr">) {
  return <tr className={cx("outline-none hover:bg-surface-muted focus-visible:bg-surface-hover [&>td]:border-b [&>td]:border-border last:[&>td]:border-b-0", className)} {...props} />;
}

/** A body cell. `className` is for layout only (width, truncation). */
export function DataTableCell({numeric = false, className, ...props}: ComponentProps<"td"> & {numeric?: boolean}) {
  return <td className={cx("px-2 py-1.5 align-middle", numeric && "text-right tabular-nums", className)} {...props} />;
}
