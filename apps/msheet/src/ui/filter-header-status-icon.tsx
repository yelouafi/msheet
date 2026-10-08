import type {WorksheetFilterSort} from "./spreadsheet-ui-session";
import {ChevronDownIcon, ColorFilterIcon, FilterIcon, MoveDownIcon, MoveUpIcon} from "./icons";

export function getFilterHeaderStatusIcon({filtered, sort}: {filtered: boolean; sort?: WorksheetFilterSort | null}) {
  const Icon = filtered ? FilterIcon : sort?.kind === "value" ? sort.order === "asc" ? MoveUpIcon : MoveDownIcon
    : sort?.kind === "color" ? ColorFilterIcon : ChevronDownIcon;
  return <Icon />;
}
