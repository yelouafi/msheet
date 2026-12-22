import {normalizeWorkbookRegionalSettings} from "@msheet/workbook-runtime";
import {deriveBrowserWorkbookSettings, type WorkbookRegionalSettings} from "../browser-persistence/default-workbook-settings";
import type { DisplayLanguageSetting } from "../ui/display-language";
import { normalizeDisplayLanguageSetting } from "../ui/display-language";

export const UI_SETTINGS_STORAGE_KEY = "msheet-ui-settings";

export type WorksheetViewMode = "normal" | "page-layout" | "page-break-preview";

export interface PersistedUiSettings {
  defaultWorkbookSettings?: WorkbookRegionalSettings;
  displayLanguage?: DisplayLanguageSetting;
  showFormulaBar?: boolean;
  /** The title and menu row (View > Menus); shown unless explicitly hidden. */
  showMenus?: boolean;
  showFormulas?: boolean;
  showHeadings?: boolean;
  worksheetViewMode?: WorksheetViewMode;
}

function normalizeWorksheetViewMode(value: unknown): WorksheetViewMode | undefined {
  return value === "normal" || value === "page-layout" || value === "page-break-preview"
    ? value
    : undefined;
}

function normalizeUiSettings(value: unknown): PersistedUiSettings {
  if (!value || typeof value !== "object" || Array.isArray(value)) return {};
  const data = value as PersistedUiSettings;
  const worksheetViewMode = normalizeWorksheetViewMode(data.worksheetViewMode);
  let defaultWorkbookSettings: WorkbookRegionalSettings | undefined;
  if (data.defaultWorkbookSettings !== undefined) {
    try {defaultWorkbookSettings = normalizeWorkbookRegionalSettings(data.defaultWorkbookSettings);}
    catch { /* Invalid external preferences use browser defaults, without repairing storage on read. */ }
  }
  return {
    ...(defaultWorkbookSettings ? {defaultWorkbookSettings} : {}),
    ...(typeof data.displayLanguage === "string"
      ? {displayLanguage: normalizeDisplayLanguageSetting(data.displayLanguage)} : {}),
    ...(typeof data.showFormulaBar === "boolean" ? {showFormulaBar: data.showFormulaBar} : {}),
    ...(typeof data.showMenus === "boolean" ? {showMenus: data.showMenus} : {}),
    ...(typeof data.showFormulas === "boolean" ? {showFormulas: data.showFormulas} : {}),
    ...(typeof data.showHeadings === "boolean" ? {showHeadings: data.showHeadings} : {}),
    ...(worksheetViewMode ? {worksheetViewMode} : {}),
  };
}

// Only explicit preferences live here. A failed write remains authoritative for
// this session even if subsequent reads could return the old storage record.
let sessionSettings: PersistedUiSettings = {};
let pendingStorageWrite = false;
function loadUiSettingsRecord(): PersistedUiSettings {
  if (pendingStorageWrite) return sessionSettings;
  let raw: string | null;
  try {
    if (typeof localStorage === "undefined") return sessionSettings;
    raw = localStorage.getItem(UI_SETTINGS_STORAGE_KEY);
  } catch {
    // Keep the last readable/saved preference when storage becomes unavailable.
    return sessionSettings;
  }
  try {sessionSettings = normalizeUiSettings(raw ? JSON.parse(raw) : {});}
  catch {sessionSettings = {};}
  return sessionSettings;
}

export function loadPersistedUiSettings(): PersistedUiSettings & {defaultWorkbookSettings: WorkbookRegionalSettings} {
  const settings = loadUiSettingsRecord();
  return {...settings, defaultWorkbookSettings: settings.defaultWorkbookSettings
    ?? deriveBrowserWorkbookSettings(typeof navigator === "undefined" ? undefined : navigator.language)};
}

export function savePersistedUiSettings(settings: PersistedUiSettings): void {
  sessionSettings = normalizeUiSettings(settings);
  pendingStorageWrite = true;
  try {
    if (typeof localStorage === "undefined") return;
    localStorage.setItem(UI_SETTINGS_STORAGE_KEY, JSON.stringify(sessionSettings));
    pendingStorageWrite = false;
  } catch {
    // localStorage might be full or unavailable
  }
}

export function updatePersistedUiSettings(patch: PersistedUiSettings): void {
  // Merge the explicit record, so saving another UI preference never writes the
  // browser-derived default. Only an explicit default save opts into persistence.
  savePersistedUiSettings({...loadUiSettingsRecord(), ...patch});
}

/** Saves the default regional settings for new and imported workbooks; a UI preference, never a workbook edit. */
export function savePersistedDefaultWorkbookSettings(settings: WorkbookRegionalSettings): void {
  updatePersistedUiSettings({defaultWorkbookSettings: normalizeWorkbookRegionalSettings(settings)});
}

export function loadPersistedDisplayLanguage(): DisplayLanguageSetting {
  return loadPersistedUiSettings().displayLanguage ?? "";
}

export function savePersistedDisplayLanguage(displayLanguage: DisplayLanguageSetting): void {
  updatePersistedUiSettings({ displayLanguage: normalizeDisplayLanguageSetting(displayLanguage) });
}
