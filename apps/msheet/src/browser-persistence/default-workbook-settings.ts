import {getSpreadsheetSettingsPreview} from "@msheet/session/runtime";
import {normalizeWorkbookRegionalSettings} from "@msheet/workbook-runtime";

export type WorkbookRegionalSettings = ReturnType<typeof normalizeWorkbookRegionalSettings>;

/** The regional part of a workbook's settings (everything but its name), as saved for new and imported workbooks.
 * A plain copy: the persistence save validates it. */
export function workbookRegionalSettings({workbookName: _name, ...regional}: WorkbookRegionalSettings & {workbookName?: string | null}): WorkbookRegionalSettings {
  return regional;
}

/** Browser locale matching is restricted to the Settings locales (en-US/fr-FR).
 * Stored preferences use the runtime validator's full locale contract instead. */
export function deriveBrowserWorkbookSettings(
  language: unknown,
  numberParts: (locale: string) => readonly Intl.NumberFormatPart[] | undefined = locale =>
    // An unsupported language would silently format with the host's default locale; ignore it instead.
    Intl.NumberFormat.supportedLocalesOf([locale]).length ? new Intl.NumberFormat(locale).formatToParts(12345.6) : undefined,
): WorkbookRegionalSettings {
  const defaults = normalizeWorkbookRegionalSettings({});
  if (typeof language !== "string" || !language) return defaults;
  try {
    const canonical = Intl.getCanonicalLocales(language)[0];
    if (!canonical) return defaults;
    const locale = canonical.split("-")[0] === "fr" ? "fr-FR" : "en-US";
    const matched = getSpreadsheetSettingsPreview({...defaults, locale}).resolvedSeparators;
    const parts = numberParts(canonical) ?? [];
    const decimal = parts.find(part => part.type === "decimal")?.value;
    const thousands = parts.find(part => part.type === "group")?.value;
    return normalizeWorkbookRegionalSettings({locale,
      decimalSeparator: decimal !== undefined && decimal !== matched.decimalSeparator ? decimal : "",
      thousandsSeparator: thousands !== undefined && thousands !== matched.thousandsSeparator ? thousands : "",
    });
  } catch {
    return defaults;
  }
}
