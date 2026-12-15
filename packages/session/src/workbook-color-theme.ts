import type {WorksheetFilterCriterion} from "@msheet/core/types";
import {COLOR_THEME_SLOTS, OFFICE_COLOR_THEME, type ColorTheme} from "@msheet/core/colors";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import type {WorkbookSession, WorkbookSessionSnapshot} from "./workbook-session";

// Excel's shipped Office Themes/Theme Colors/Grayscale.xml (16.114).
const GRAYSCALE: ColorTheme = ownData({colors: {
  lt1: "#ffffff", dk1: "#000000", lt2: "#f8f8f8", dk2: "#000000",
  accent1: "#dddddd", accent2: "#b2b2b2", accent3: "#969696", accent4: "#808080",
  accent5: "#5f5f5f", accent6: "#4d4d4d", hlink: "#5f5f5f", folHlink: "#919191",
}});
export function getWorkbookColorThemeReadModel(snapshot: WorkbookSessionSnapshot) {
  const blocked = snapshot.workbook.sheets.some(sheet => {
    const protection = snapshot.workbook.sheet(sheet.id).protection;
    return protection && !protection.permissions.formatCells;
  });
  const disabledReason = blocked ? "worksheetProtected" as const : snapshot.editing ? "editing" as const
    : snapshot.pendingCommandCount ? "pending" as const : null;
  const colorCriterion = (criterion: Immutable<WorksheetFilterCriterion>): boolean => criterion.type === "color"
    || criterion.type === "compound" && criterion.criteria.some(colorCriterion);
  const hasActiveColorFilter = Object.values(snapshot.workbook.tables).some(table =>
    Object.values(table.filter?.criteria ?? {}).some(colorCriterion))
    || snapshot.workbook.sheets.some(sheet => Object.values(snapshot.workbook.sheet(sheet.id).filters).some(filter =>
      Object.values(filter.criteria).some(colorCriterion)));
  return ownData({palette: snapshot.workbook.colorTheme, slots: COLOR_THEME_SLOTS,
    presets: [{id: "office" as const, palette: OFFICE_COLOR_THEME}, {id: "grayscale" as const, palette: GRAYSCALE}],
    enabled: disabledReason === null, disabledReason, hasActiveColorFilter});
}

/** A plain CAS descriptor. The captured palette is a value, not a revision. */
export function createWorkbookColorThemeCommand(expectedColorTheme: ColorTheme, colorTheme: ColorTheme): Extract<WorkbookCommand, {kind: "workbook.setColorTheme"}> {
  return ownData({kind: "workbook.setColorTheme", expectedColorTheme, colorTheme});
}

/** Captures the session lifetime once; no later host workbook can become its target. */
export function createWorkbookColorThemeEditor(session: WorkbookSession) {
  const palette = session.snapshot().workbook.colorTheme;
  let disposed = false, pending = false;
  return {
    palette,
    command: (colorTheme: ColorTheme) => createWorkbookColorThemeCommand(palette, colorTheme),
    apply: async (colorTheme: ColorTheme) => {
      if (disposed) return {status: "rejected" as const, code: "disposed", message: "The color theme editor is closed."};
      if (pending) return {status: "rejected" as const, code: "pending", message: "A palette change is pending."};
      const model = getWorkbookColorThemeReadModel(session.snapshot());
      if (!model.enabled) return {status: "rejected" as const, code: model.disabledReason!, message: "Workbook colors cannot be changed now."};
      pending = true;
      try {return await session.execute(createWorkbookColorThemeCommand(palette, colorTheme));}
      finally {pending = false;}
    },
    dispose: () => {disposed = true;},
  };
}
