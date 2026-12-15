import type {XlsxCoreFilterDateGroupRecord} from "./xlsx-core-records";

export const dateGroupFields = ["year", "month", "day", "hour", "minute", "second"] as const;
const ranges = [[1, 9999], [1, 12], [1, 31], [0, 23], [0, 59], [0, 59]];

/** Format-native validation; the workbook adapter owns narrower model limits. */
export function isFilterDateGroup(record: Record<string, unknown>): boolean {
  const depth = dateGroupFields.indexOf(record.grouping as XlsxCoreFilterDateGroupRecord["grouping"]);
  return depth >= 0 && dateGroupFields.every((field, index) => index <= depth
    ? typeof record[field] === "number" && Number.isInteger(record[field]) && record[field] >= ranges[index][0] && record[field] <= ranges[index][1]
    : !Object.prototype.hasOwnProperty.call(record, field));
}
