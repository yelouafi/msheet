import type { CellValue } from "@msheet/core/types";
import { getPivotDateGroupingMemberDisplayValue } from "./date-grouping";
import { getPivotManualGroupingMemberId } from "./manual-grouping";
import type { PivotSourceField } from "./types";

export function getPivotGroupedMemberDisplayValue(
  field: Pick<
    PivotSourceField,
    "dateGrouping" | "manualGrouping"
  > | undefined,
  value: CellValue,
): CellValue {
  if (field?.dateGrouping) {
    return getPivotDateGroupingMemberDisplayValue(field, value);
  }
  if (field?.manualGrouping) {
    const groupId = getPivotManualGroupingMemberId(value);
    if (!groupId) return value;
    return field.manualGrouping.groups.find((group) => group.id === groupId)
      ?.name ?? value;
  }
  return value;
}
