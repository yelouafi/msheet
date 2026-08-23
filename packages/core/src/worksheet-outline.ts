import type {
  Worksheet,
  WorksheetOutlineAxis,
  WorksheetOutlineGroup,
} from "./types";

export function getWorksheetOutlineGroups(
  sheet: Pick<Worksheet, "rowGroups" | "columnGroups"> | null | undefined,
  axis: WorksheetOutlineAxis,
): readonly WorksheetOutlineGroup[] {
  return axis === "row"
    ? (sheet?.rowGroups ?? [])
    : (sheet?.columnGroups ?? []);
}

export function cloneWorksheetOutlineGroups(
  groups: readonly WorksheetOutlineGroup[] | null | undefined,
): WorksheetOutlineGroup[] {
  return (groups ?? []).map((group) => ({ ...group }));
}

export function sortWorksheetOutlineGroups(
  groups: readonly WorksheetOutlineGroup[],
): WorksheetOutlineGroup[] {
  return cloneWorksheetOutlineGroups(groups).sort((left, right) => (
    left.start - right.start
    || right.end - left.end
    || left.id.localeCompare(right.id)
  ));
}

export function isWorksheetOutlineGroupValue(
  value: unknown,
  limit: number,
): value is WorksheetOutlineGroup {
  if (!value || typeof value !== "object" || Array.isArray(value)) return false;
  const group = value as Partial<WorksheetOutlineGroup>;
  return typeof group.id === "string"
    && group.id.length > 0
    && Number.isInteger(group.start)
    && Number.isInteger(group.end)
    && (group.start ?? -1) >= 0
    && (group.end ?? limit) < limit
    && (group.start ?? 0) <= (group.end ?? -1)
    && typeof group.collapsed === "boolean";
}

export function areWorksheetOutlineGroupsValid(
  value: unknown,
  limit: number,
): value is WorksheetOutlineGroup[] {
  if (!Array.isArray(value)) return false;
  const ids = new Set<string>();
  for (let index = 0; index < value.length; index += 1) {
    const group = value[index];
    if (!isWorksheetOutlineGroupValue(group, limit) || ids.has(group.id)) {
      return false;
    }
    ids.add(group.id);
    for (let otherIndex = 0; otherIndex < index; otherIndex += 1) {
      if (!canWorksheetOutlineGroupsCoexist(group, value[otherIndex]!)) {
        return false;
      }
    }
  }
  return true;
}

export function normalizeWorksheetOutlineGroups(
  value: unknown,
  limit: number,
): WorksheetOutlineGroup[] {
  if (!Array.isArray(value)) return [];
  const groups: WorksheetOutlineGroup[] = [];
  const ids = new Set<string>();
  for (const candidate of value) {
    if (!isWorksheetOutlineGroupValue(candidate, limit) || ids.has(candidate.id)) {
      continue;
    }
    if (groups.some((group) => !canWorksheetOutlineGroupsCoexist(group, candidate))) {
      continue;
    }
    ids.add(candidate.id);
    groups.push({ ...candidate });
  }
  return sortWorksheetOutlineGroups(groups);
}

export function canWorksheetOutlineGroupsCoexist(
  left: Pick<WorksheetOutlineGroup, "start" | "end">,
  right: Pick<WorksheetOutlineGroup, "start" | "end">,
): boolean {
  if (left.end < right.start || right.end < left.start) return true;
  if (left.start === right.start && left.end === right.end) return false;
  return containsWorksheetOutlineGroup(left, right)
    || containsWorksheetOutlineGroup(right, left);
}

export function containsWorksheetOutlineGroup(
  container: Pick<WorksheetOutlineGroup, "start" | "end">,
  nested: Pick<WorksheetOutlineGroup, "start" | "end">,
): boolean {
  return container.start <= nested.start && container.end >= nested.end;
}

export function getWorksheetOutlineGroupLevel(
  group: WorksheetOutlineGroup,
  groups: readonly WorksheetOutlineGroup[],
): number {
  return 1 + groups.filter((candidate) => (
    candidate.id !== group.id
    && containsWorksheetOutlineGroup(candidate, group)
  )).length;
}

export function getWorksheetOutlineHiddenMap(
  groups: readonly WorksheetOutlineGroup[] | null | undefined,
): Record<number, boolean> {
  const hidden: Record<number, boolean> = {};
  for (const group of groups ?? []) {
    if (!group.collapsed) continue;
    for (let index = group.start; index <= group.end; index += 1) {
      hidden[index] = true;
    }
  }
  return hidden;
}

export function isWorksheetOutlineIndexHidden(
  groups: readonly WorksheetOutlineGroup[] | null | undefined,
  index: number,
): boolean {
  return (groups ?? []).some((group) => (
    group.collapsed && index >= group.start && index <= group.end
  ));
}

export function getWorksheetEffectiveHiddenRows(
  sheet: {
    readonly hiddenRows?: Readonly<Record<number, boolean>>;
    readonly filteredRows?: Readonly<Record<number, boolean>>;
    readonly rowGroups?: readonly WorksheetOutlineGroup[];
  } | null | undefined,
): Record<number, boolean> {
  return {
    ...(sheet?.hiddenRows ?? {}),
    ...(sheet?.filteredRows ?? {}),
    ...getWorksheetOutlineHiddenMap(sheet?.rowGroups),
  };
}

export function getWorksheetEffectiveHiddenColumns(
  sheet: {
    readonly hiddenColumns?: Readonly<Record<number, boolean>>;
    readonly columnGroups?: readonly WorksheetOutlineGroup[];
  } | null | undefined,
): Record<number, boolean> {
  return {
    ...(sheet?.hiddenColumns ?? {}),
    ...getWorksheetOutlineHiddenMap(sheet?.columnGroups),
  };
}
