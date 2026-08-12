import type { GridSplitPanePreference } from "./spreadsheet-ui-renderer";

export const SPLIT_PANE_PREFERENCES_STORAGE_KEY = "msheet-split-pane-preferences";

const NO_SPLIT: GridSplitPanePreference = {
  horizontalRatio: null,
  verticalRatio: null,
};

type SplitPanePreferenceListener = () => void;

let preferencesBySheetId = loadSplitPanePreferences();
const listeners = new Set<SplitPanePreferenceListener>();

export function getSplitPanePreference(sheetId: string): GridSplitPanePreference {
  return preferencesBySheetId[sheetId] ?? NO_SPLIT;
}

export function setSplitPanePreference(
  sheetId: string,
  preference: Partial<GridSplitPanePreference> | null,
): GridSplitPanePreference {
  const normalized = normalizeSplitPanePreference(preference);
  const current = getSplitPanePreference(sheetId);
  if (
    current.horizontalRatio === normalized.horizontalRatio
    && current.verticalRatio === normalized.verticalRatio
  ) {
    return current;
  }

  if (normalized.horizontalRatio === null && normalized.verticalRatio === null) {
    const { [sheetId]: _removed, ...rest } = preferencesBySheetId;
    preferencesBySheetId = rest;
  } else {
    preferencesBySheetId = {
      ...preferencesBySheetId,
      [sheetId]: normalized,
    };
  }
  saveSplitPanePreferences(preferencesBySheetId);
  listeners.forEach((listener) => listener());
  return normalized;
}

export function setSplitPaneAxisRatio(
  sheetId: string,
  axis: "horizontal" | "vertical",
  ratio: number | null,
): GridSplitPanePreference {
  const current = getSplitPanePreference(sheetId);
  return setSplitPanePreference(sheetId, {
    ...current,
    [axis === "horizontal" ? "horizontalRatio" : "verticalRatio"]: ratio,
  });
}

export function resetSplitPanePreferences(
  preferences?: Record<string, GridSplitPanePreference>,
): void {
  const next = preferences ?? loadSplitPanePreferences();
  preferencesBySheetId = Object.fromEntries(
    Object.entries(next).map(([sheetId, preference]) => [
      sheetId,
      normalizeSplitPanePreference(preference),
    ]),
  );
  listeners.forEach((listener) => listener());
}

export function clearSplitPanePreferences(): void {
  preferencesBySheetId = {};
  saveSplitPanePreferences(preferencesBySheetId);
  listeners.forEach((listener) => listener());
}

export function subscribeSplitPanePreferences(
  listener: SplitPanePreferenceListener,
): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

function loadSplitPanePreferences(): Record<string, GridSplitPanePreference> {
  try {
    if (typeof localStorage === "undefined") return {};
    const raw = localStorage.getItem(SPLIT_PANE_PREFERENCES_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as unknown;
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) return {};
    return Object.fromEntries(
      Object.entries(parsed).flatMap(([sheetId, preference]) => {
        const normalized = normalizeSplitPanePreference(
          preference as Partial<GridSplitPanePreference>,
        );
        return normalized.horizontalRatio === null && normalized.verticalRatio === null
          ? []
          : [[sheetId, normalized]];
      }),
    );
  } catch {
    return {};
  }
}

function saveSplitPanePreferences(
  preferences: Record<string, GridSplitPanePreference>,
): void {
  try {
    if (typeof localStorage === "undefined") return;
    localStorage.setItem(
      SPLIT_PANE_PREFERENCES_STORAGE_KEY,
      JSON.stringify(preferences),
    );
  } catch {
    // Split panes remain available for the current browser session.
  }
}

function normalizeSplitPanePreference(
  preference: Partial<GridSplitPanePreference> | null | undefined,
): GridSplitPanePreference {
  return {
    horizontalRatio: normalizeRatio(preference?.horizontalRatio),
    verticalRatio: normalizeRatio(preference?.verticalRatio),
  };
}

function normalizeRatio(value: number | null | undefined): number | null {
  if (value === null || value === undefined || !Number.isFinite(value)) return null;
  return Math.max(0.05, Math.min(value, 0.95));
}
