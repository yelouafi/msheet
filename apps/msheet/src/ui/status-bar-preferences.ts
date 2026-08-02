export const STATUS_BAR_SUMMARY_KEYS = [
  "countNonBlank",
  "countNumbers",
  "sum",
  "average",
  "minimum",
  "maximum",
] as const;

export type StatusBarSummaryKey = (typeof STATUS_BAR_SUMMARY_KEYS)[number];

export interface StatusBarPreferences {
  primarySummary: StatusBarSummaryKey;
  visibleSummaries: StatusBarSummaryKey[];
}

export const STATUS_BAR_PREFERENCES_STORAGE_KEY = "msheet-status-bar-preferences";

const DEFAULT_STATUS_BAR_PREFERENCES: StatusBarPreferences = {
  primarySummary: "sum",
  visibleSummaries: ["countNonBlank", "average", "sum"],
};

function isSummaryKey(value: unknown): value is StatusBarSummaryKey {
  return typeof value === "string"
    && STATUS_BAR_SUMMARY_KEYS.includes(value as StatusBarSummaryKey);
}

function normalizePreferences(value: unknown): StatusBarPreferences {
  if (!value || typeof value !== "object") return { ...DEFAULT_STATUS_BAR_PREFERENCES };
  const candidate = value as Partial<StatusBarPreferences>;
  const visibleSummaries = Array.isArray(candidate.visibleSummaries)
    ? STATUS_BAR_SUMMARY_KEYS.filter((key) => candidate.visibleSummaries?.includes(key))
    : [...DEFAULT_STATUS_BAR_PREFERENCES.visibleSummaries];
  const primarySummary = isSummaryKey(candidate.primarySummary)
    ? candidate.primarySummary
    : DEFAULT_STATUS_BAR_PREFERENCES.primarySummary;

  if (!visibleSummaries.includes(primarySummary)) visibleSummaries.push(primarySummary);
  return { primarySummary, visibleSummaries };
}

export function loadStatusBarPreferences(): StatusBarPreferences {
  if (typeof window === "undefined") return { ...DEFAULT_STATUS_BAR_PREFERENCES };
  try {
    const raw = window.localStorage.getItem(STATUS_BAR_PREFERENCES_STORAGE_KEY);
    return raw ? normalizePreferences(JSON.parse(raw)) : { ...DEFAULT_STATUS_BAR_PREFERENCES };
  } catch {
    return { ...DEFAULT_STATUS_BAR_PREFERENCES };
  }
}

export function saveStatusBarPreferences(preferences: StatusBarPreferences): void {
  try {
    window.localStorage.setItem(
      STATUS_BAR_PREFERENCES_STORAGE_KEY,
      JSON.stringify(normalizePreferences(preferences)),
    );
  } catch {
    // Status summaries remain configurable for the current session.
  }
}
