import {getPrintTextFontCss} from "@msheet/renderer";
import { useEffect, useRef, useState } from "react";
import type { SpreadsheetPrintPreviewPageViewModel, SpreadsheetPrintPreviewTextViewModel, SpreadsheetPrintPreviewViewModel } from "@msheet/renderer";
import { useFocusScope } from "./kit/use-focus-scope";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import type {getWorkbookPrintReadModel, getWorkbookPrintControlsReadModel} from "./spreadsheet-ui-session";
import { ChartRenderContent } from "./ChartSheetObjectContentView";
import { ConditionalFormatIconSvg } from "./conditional-format-icon-set-preview";
import type {
  PrintMargins,
  PrintPaperSize,
  PrintScaling,
  SpreadsheetPrintCommand,
  SpreadsheetPrintHeaderFooterFieldReadModel,
  SpreadsheetPrintPageBreakItemReadModel,
  SpreadsheetPrintScope,
  WorksheetPrintSettings,
  WorksheetHeaderFooterField,
} from "./spreadsheet-ui-session";

const PAPER_OPTIONS: readonly { value: string; label: UiMessageKey }[] = [
  { value: "a4", label: "print.paper.a4" },
  { value: "letter", label: "print.paper.letter" },
  { value: "legal", label: "print.paper.legal" },
  { value: "tabloid", label: "print.paper.tabloid" },
  { value: "a3", label: "print.paper.a3" },
  { value: "a5", label: "print.paper.a5" },
  { value: "custom", label: "print.paper.custom" },
];

const MARGIN_OPTIONS: readonly { value: string; label: UiMessageKey }[] = [
  { value: "normal", label: "print.margins.normal" },
  { value: "narrow", label: "print.margins.narrow" },
  { value: "wide", label: "print.margins.wide" },
  { value: "custom", label: "print.margins.custom" },
];

const SCALING_OPTIONS: readonly { value: PrintScaling["kind"]; label: UiMessageKey }[] = [
  { value: "actual", label: "print.scaling.actual" },
  { value: "percentage", label: "print.scaling.percentage" },
  { value: "fit-width", label: "print.scaling.fitWidth" },
  { value: "fit-height", label: "print.scaling.fitHeight" },
  { value: "fit-page", label: "print.scaling.fitPage" },
];

const SCOPE_LABELS: Record<SpreadsheetPrintScope, UiMessageKey> = {
  selection: "print.scope.selection",
  "active-sheet": "print.scope.activeSheet",
  workbook: "print.scope.workbook",
};

const HEADER_FOOTER_FIELD_OPTIONS: readonly {
  value: "none" | WorksheetHeaderFooterField["kind"];
  label: UiMessageKey;
}[] = [
  { value: "none", label: "print.headerFooter.none" },
  { value: "text", label: "print.headerFooter.customText" },
  { value: "page-number", label: "print.headerFooter.pageNumber" },
  { value: "page-count", label: "print.headerFooter.pageCount" },
  { value: "workbook-name", label: "print.headerFooter.workbookName" },
  { value: "sheet-name", label: "print.headerFooter.sheetName" },
  { value: "date", label: "print.headerFooter.date" },
  { value: "time", label: "print.headerFooter.time" },
];

const HEADER_FOOTER_ALIGNMENT_LABELS = {
  left: "print.headerFooter.left",
  center: "print.headerFooter.center",
  right: "print.headerFooter.right",
} as const satisfies Record<
  SpreadsheetPrintHeaderFooterFieldReadModel["alignment"],
  UiMessageKey
>;

function NumberField({
  label,
  value,
  onChange,
}: {
  label: string;
  value: number;
  onChange: (value: number) => void;
}) {
  return (
    <label className="grid gap-1 text-caption font-medium text-fg-secondary">
      {label}
      <input
        type="number"
        min={0}
        step={1}
        value={value}
        className="h-8 rounded-md border border-border-strong px-2 text-control text-fg outline-none focus:border-accent"
        onChange={(event) => onChange(Number(event.target.value))}
      />
    </label>
  );
}

function ManualPageBreakControl({
  strings,
  dispatch,
  item,
  limit,
}: {
  dispatch: (command: SpreadsheetPrintCommand) => void;
  item: SpreadsheetPrintPageBreakItemReadModel;
  limit: number;
  strings: ReturnType<typeof getUiStrings>;
}) {
  const { t } = strings;
  const [draft, setDraft] = useState(String(item.index + 1));
  const targetIndex = Number(draft) - 1;
  const canMove = Number.isInteger(targetIndex)
    && targetIndex > 0
    && targetIndex < limit
    && targetIndex !== item.index;
  const axisName = item.axis === "row" ? "row" : "column";

  return (
    <div
      className="grid grid-cols-[64px_auto_auto] items-center gap-1.5"
      data-testid={`manual-${axisName}-break-${item.index}`}
    >
      <span className="col-span-3 min-w-0 text-caption text-fg-secondary">
        {item.axis === "row"
          ? t("print.breaks.beforeRow", { value: item.label })
          : t("print.breaks.beforeColumn", { value: item.label })}
      </span>
      <input
        type="number"
        min={2}
        max={limit}
        value={draft}
        aria-label={item.axis === "row"
          ? t("print.breaks.moveRowPosition")
          : t("print.breaks.moveColumnPosition")}
        className="h-7 min-w-0 rounded border border-border-strong px-1.5 text-caption outline-none focus:border-accent"
        onChange={(event) => setDraft(event.target.value)}
        data-testid={`manual-${axisName}-break-position-${item.index}`}
      />
      <button
        type="button"
        className="rounded border border-border-strong px-1.5 py-1 text-caption font-medium text-fg-secondary enabled:hover:bg-surface-muted disabled:opacity-40"
        disabled={!canMove}
        onClick={() => dispatch({
          kind: "moveManualPageBreak",
          axis: item.axis,
          fromIndex: item.index,
          toIndex: targetIndex,
        })}
        data-testid={`manual-${axisName}-break-move-${item.index}`}
      >
        {t("print.breaks.move")}
      </button>
      <button
        type="button"
        className="rounded border border-border-strong px-1.5 py-1 text-caption font-medium text-fg-secondary hover:bg-surface-muted"
        onClick={() => dispatch(item.removeCommand)}
        data-testid={`manual-${axisName}-break-remove-${item.index}`}
      >
        {t("print.breaks.remove")}
      </button>
    </div>
  );
}

function createHeaderFooterField(
  kind: Exclude<WorksheetHeaderFooterField["kind"], "text">,
): WorksheetHeaderFooterField {
  return { kind };
}

function HeaderFooterFieldControl({
  strings,
  dispatch,
  item,
}: {
  dispatch: (command: SpreadsheetPrintCommand) => void;
  item: SpreadsheetPrintHeaderFooterFieldReadModel;
  strings: ReturnType<typeof getUiStrings>;
}) {
  const { t } = strings;
  const currentText = item.field?.kind === "text" ? item.field.text : "";
  const [draft, setDraft] = useState(currentText);

  useEffect(() => setDraft(currentText), [currentText]);

  const commitText = () => {
    if (item.field?.kind === "text" && draft === item.field.text) return;
    dispatch({
      kind: "setHeaderFooterField",
      location: item.location,
      alignment: item.alignment,
      field: { kind: "text", text: draft },
    });
  };

  return (
    <div className="grid grid-cols-[52px_minmax(0,1fr)] items-center gap-1.5">
      <span className="text-caption font-medium text-fg-secondary">
        {t(HEADER_FOOTER_ALIGNMENT_LABELS[item.alignment])}
      </span>
      <label className="min-w-0">
        <span className="sr-only">{t(HEADER_FOOTER_ALIGNMENT_LABELS[item.alignment])}</span>
        <select
          value={item.field?.kind ?? "none"}
          className="h-8 w-full min-w-0 rounded-md border border-border-strong px-1.5 text-caption font-normal text-fg"
          onChange={(event) => {
            const kind = event.target.value as "none" | WorksheetHeaderFooterField["kind"];
            if (kind === "none") {
              if (item.clear.enabled) dispatch(item.clear.command);
              return;
            }
            dispatch({
              kind: "setHeaderFooterField",
              location: item.location,
              alignment: item.alignment,
              field: kind === "text"
                ? { kind: "text", text: draft }
                : createHeaderFooterField(kind),
            });
          }}
          data-testid={`${item.location}-${item.alignment}-field-kind`}
        >
          {HEADER_FOOTER_FIELD_OPTIONS.map((option) => (
            <option key={option.value} value={option.value}>{t(option.label)}</option>
          ))}
        </select>
      </label>
      {item.field?.kind === "text" ? (
        <input
          type="text"
          maxLength={500}
          value={draft}
          aria-label={t("print.headerFooter.customTextLabel", {
            location: item.location,
            alignment: item.alignment,
          })}
          className="col-start-2 h-8 min-w-0 rounded-md border border-border-strong px-2 text-caption text-fg outline-none focus:border-accent"
          onChange={(event) => setDraft(event.target.value)}
          onBlur={commitText}
          onKeyDown={(event) => {
            if (event.key === "Enter") event.currentTarget.blur();
          }}
          data-testid={`${item.location}-${item.alignment}-custom-text`}
        />
      ) : null}
    </div>
  );
}

function PrintPage({page, strings}: {page: SpreadsheetPrintPreviewPageViewModel; strings: ReturnType<typeof getUiStrings>}) {
  const {t, displayLanguage} = strings;
  const headingTop = page.columns.length > 0
    ? page.contentTopMm
    : 0;
  const headingHeight = page.rows[0]
    ? page.rows[0].topMm - page.contentTopMm
    : 0;
  const headingLeft = page.contentLeftMm;
  const headingWidth = page.columns[0]
    ? page.columns[0].leftMm - page.contentLeftMm
    : 0;

  return (
    <article
      className="msheet-print-page relative shrink-0 overflow-hidden bg-surface shadow-dialog print:shadow-none"
      style={{ width: `${page.paperWidthMm}mm`, height: `${page.paperHeightMm}mm` }}
      data-testid="print-preview-page"
      data-page-number={page.pageNumber}
      data-paper-width-mm={page.paperWidthMm}
      data-paper-height-mm={page.paperHeightMm}
      data-content-left-mm={page.contentLeftMm}
      data-content-top-mm={page.contentTopMm}
      data-content-width-mm={page.contentWidthMm}
      data-content-height-mm={page.contentHeightMm}
      data-manual-row-break-before={page.manualRowBreakBefore || undefined}
      data-manual-column-break-before={page.manualColumnBreakBefore || undefined}
    >
      {page.manualRowBreakBefore ? (
        <div
          aria-hidden
          className="msheet-print-controls absolute z-10 border-t-2 border-dashed border-accent"
          style={{
            left: `${page.contentLeftMm}mm`,
            top: `${page.contentTopMm}mm`,
            width: `${page.contentWidthMm}mm`,
          }}
        />
      ) : null}
      {page.manualColumnBreakBefore ? (
        <div
          aria-hidden
          className="msheet-print-controls absolute z-10 border-l-2 border-dashed border-accent"
          style={{
            left: `${page.contentLeftMm}mm`,
            top: `${page.contentTopMm}mm`,
            height: `${page.contentHeightMm}mm`,
          }}
        />
      ) : null}
      {page.printHeadings ? (
        <>
          <div
            className="absolute border border-border-strong bg-surface-hover"
            style={{
              left: `${headingLeft}mm`,
              top: `${headingTop}mm`,
              width: `${headingWidth}mm`,
              height: `${headingHeight}mm`,
            }}
          />
          {page.columns.map((column) => (
            <div
              key={`heading-col-${column.index}`}
              className="absolute flex items-center justify-center border border-border-strong bg-surface-hover text-[8pt] text-fg-secondary"
              style={{
                left: `${column.leftMm}mm`,
                top: `${headingTop}mm`,
                width: `${column.widthMm}mm`,
                height: `${headingHeight}mm`,
              }}
            >
              {column.label}
            </div>
          ))}
          {page.rows.map((row) => (
            <div
              key={`heading-row-${row.index}`}
              className="absolute flex items-center justify-center border border-border-strong bg-surface-hover text-[8pt] text-fg-secondary"
              style={{
                left: `${headingLeft}mm`,
                top: `${row.topMm}mm`,
                width: `${headingWidth}mm`,
                height: `${row.heightMm}mm`,
              }}
            >
              {row.label}
            </div>
          ))}
        </>
      ) : null}
      <div aria-hidden data-testid="print-gridlines-container">
        {page.gridlines.vertical.map(segment => <div key={segment.key} className="absolute border-l border-border-strong"
          data-testid="print-gridline-vertical" data-segment-key={segment.key}
          style={{left: `${segment.leftMm}mm`, top: `${segment.topMm}mm`, height: `${segment.heightMm}mm`}} />)}
        {page.gridlines.horizontal.map(segment => <div key={segment.key} className="absolute border-t border-border-strong"
          data-testid="print-gridline-horizontal" data-segment-key={segment.key}
          style={{left: `${segment.leftMm}mm`, top: `${segment.topMm}mm`, width: `${segment.widthMm}mm`}} />)}
      </div>
      {page.fills.map(fill => <div key={fill.key} className="absolute" data-testid="print-fill-run" aria-hidden
        style={{left: `${fill.leftMm}mm`, top: `${fill.topMm}mm`, width: `${fill.widthMm}mm`, height: `${fill.heightMm}mm`,
          backgroundColor: fill.backgroundColor}} />)}
      {page.headerFooterItems.map((item) => (
        <div
          key={item.key}
          className="absolute flex items-center overflow-hidden whitespace-nowrap text-[8pt] text-fg-secondary"
          style={{
            left: `${item.leftMm}mm`,
            top: `${item.topMm}mm`,
            width: `${item.widthMm}mm`,
            height: `${item.heightMm}mm`,
            justifyContent: item.alignment === "center"
              ? "center"
              : item.alignment === "right"
                ? "flex-end"
                : "flex-start",
            textAlign: item.alignment,
          }}
          data-testid={`print-${item.location}-${item.alignment}`}
        >
          {item.text}
        </div>
      ))}
      {/* Text is an independent layer above cell fills and controls. */}
      {page.cells.map((cell) => (
        <div
          key={cell.key}
          className="absolute overflow-visible"
          style={{
            left: `${cell.leftMm}mm`,
            top: `${cell.topMm}mm`,
            width: `${cell.widthMm}mm`,
            height: `${cell.heightMm}mm`,
            backgroundColor: cell.backgroundColor,
          }}
          data-testid="print-cell"
          data-row={cell.row}
          data-col={cell.col}
          data-merged={cell.isMerged || undefined}
          data-merge-clipped={cell.mergeClipped || undefined}
          data-structured-style={cell.structuredStyleKind}
          data-wrap-style={cell.wrapStyle}
        >
          {cell.dataBar && cell.dataBar.widthMm > 0 ? (
            <div
              aria-hidden
              className="pointer-events-none absolute"
              style={{
                left: `${cell.dataBar.offsetLeftMm}mm`,
                top: `${cell.dataBar.offsetTopMm}mm`,
                width: `${cell.dataBar.widthMm}mm`,
                height: `${cell.dataBar.heightMm}mm`,
                backgroundColor: cell.dataBar.color,
              }}
              data-testid="print-data-bar"
              data-direction={cell.dataBar.direction}
            />
          ) : null}
          {cell.dataBar?.axis ? (
            <div
              aria-hidden
              className="pointer-events-none absolute"
              style={{
                left: `${cell.dataBar.axis.offsetLeftMm}mm`,
                top: `${cell.dataBar.offsetTopMm}mm`,
                width: `${cell.dataBar.axis.widthMm}mm`,
                height: `${cell.dataBar.heightMm}mm`,
                backgroundColor: cell.dataBar.axis.color,
              }}
              data-testid="print-data-bar-axis"
            />
          ) : null}
          {cell.iconSet ? (
            <ConditionalFormatIconSvg
              aria-hidden
              className="pointer-events-none absolute"
              iconViewModel={cell.iconSet}
              style={{
                left: `${cell.iconSet.offsetLeftMm}mm`,
                top: `${cell.iconSet.offsetTopMm}mm`,
                width: `${cell.iconSet.sizeMm}mm`,
                height: `${cell.iconSet.sizeMm}mm`,
              }}
              data-testid="print-icon-set"
              data-icon-kind={cell.iconSet.kind}
              data-icon-direction={cell.iconSet.direction}
            />
          ) : null}
          {cell.mergedText ? <PrintText text={cell.mergedText} /> : null}
        </div>
      ))}
      {page.texts.map(text => <PrintText key={text.key} text={text} />)}
      {page.sheetObjects.map((object) => (
        <div
          key={object.id}
          className="absolute overflow-hidden border border-border-strong bg-surface"
          style={{
            left: `${object.leftMm}mm`,
            top: `${object.topMm}mm`,
            width: `${object.widthMm}mm`,
            height: `${object.heightMm}mm`,
            zIndex: Math.max(3, object.zIndex + 3),
          }}
          data-testid="print-sheet-object"
          data-object-id={object.id}
          data-object-kind={object.kind === "unsupported" ? object.unsupportedKind : object.kind}
          data-clipped={object.clipped || undefined}
        >
          <div
            className="absolute flex bg-surface"
            style={{
              left: `${-object.sourceOffsetLeftMm}mm`,
              top: `${-object.sourceOffsetTopMm}mm`,
              width: `${object.sourceWidthMm}mm`,
              height: `${object.sourceHeightMm}mm`,
            }}
          >
            {object.kind === "chart" && object.chartViewModel ? (
              <ChartRenderContent chart={object.chartViewModel} objectId={object.id} displayLanguage={displayLanguage} />
            ) : object.kind === "image" && object.imageDataUrl ? (
              <img
                alt={object.imageDescription ?? object.name}
                className="h-full w-full object-fill"
                src={object.imageDataUrl}
              />
            ) : (
              <div
                className="flex h-full w-full flex-col items-center justify-center border-2 border-dashed border-warning/70 bg-warning-subtle p-3 text-center text-warning"
                data-testid="print-unsupported-object"
              >
                <strong className="text-[11pt]">{object.name}</strong>
                <span className="mt-1 text-[8pt]">
                  {t("print.warning.unsupportedObject", {
                    name: object.name,
                    kind: t(object.unsupportedKind === "timeline"
                      ? "print.object.timeline"
                      : "print.object.slicer"),
                  })}
                </span>
              </div>
            )}
          </div>
        </div>
      ))}
      {page.borders.map((border) => (
        <div
          key={border.key}
          aria-hidden
          className="pointer-events-none absolute z-[2]"
          style={border.axis === "horizontal"
            ? {
                left: `${border.leftMm}mm`,
                top: `${border.topMm}mm`,
                width: `${border.widthMm}mm`,
                borderTopColor: border.color,
                borderTopStyle: border.lineStyle,
                borderTopWidth: `${border.thicknessPx}px`,
              }
            : {
                left: `${border.leftMm}mm`,
                top: `${border.topMm}mm`,
                height: `${border.heightMm}mm`,
                borderLeftColor: border.color,
                borderLeftStyle: border.lineStyle,
                borderLeftWidth: `${border.thicknessPx}px`,
              }}
          data-testid="print-border"
          data-border-axis={border.axis}
        />
      ))}
    </article>
  );
}

export interface PrintPreviewViewProps {
  onClose: () => void;
  returnFocusToGrid?: () => void;
  displayLanguage?: DisplayLanguageSetting;
  settingsDisabled?: boolean;
  pending?: boolean;
  error?: string;
  activeSettings: ReturnType<typeof getWorkbookPrintControlsReadModel>["activeSettings"] | undefined;
  readModel: ReturnType<typeof getWorkbookPrintReadModel>;
  viewModel: SpreadsheetPrintPreviewViewModel;
  actions: {
    setScope(scope: SpreadsheetPrintScope): void;
    updateActiveSheetSettings(settings: Partial<WorksheetPrintSettings>): void;
    dispatchPrintCommand(command: SpreadsheetPrintCommand): void;
  };
}

/** Full-screen print preview; nothing is shown (and no focus scope is held) while no sheet can be previewed. */
export function PrintPreviewView(props: PrintPreviewViewProps) {
  return props.activeSettings ? <PrintPreviewScreen {...props} activeSettings={props.activeSettings} /> : null;
}

function PrintPreviewScreen({
  onClose, returnFocusToGrid, actions, activeSettings, readModel, viewModel, displayLanguage, settingsDisabled, pending, error,
}: PrintPreviewViewProps & {activeSettings: NonNullable<PrintPreviewViewProps["activeSettings"]>}) {
  const strings = getUiStrings(displayLanguage), {t} = strings;
  const updateSettings = actions.updateActiveSheetSettings;
  const dialogRef = useRef<HTMLDivElement>(null);
  const closeButtonRef = useRef<HTMLButtonElement>(null);
  const [opener] = useState(() => document.activeElement instanceof HTMLElement ? document.activeElement : null);
  const scope = useFocusScope({
    mode: "modal", containerRef: dialogRef, initialFocusRef: closeButtonRef, onClose, returnFocusOnUnmount: true,
    // Back to the opener while it is still there (a toolbar button), else to the grid (a menu item or no opener).
    onReturnFocus: () => {
      if (opener?.isConnected && opener !== document.body) opener.focus();
      else returnFocusToGrid?.();
    },
  });
  const close = scope.close;

  const paperValue = activeSettings.paperSize.kind === "preset"
    ? activeSettings.paperSize.id
    : "custom";
  const marginValue = activeSettings.margins.kind === "preset"
    ? activeSettings.margins.id
    : "custom";
  const customPaperSize = activeSettings.paperSize.kind === "custom"
    ? activeSettings.paperSize
    : null;
  const customMargins = activeSettings.margins.kind === "custom"
    ? activeSettings.margins
    : null;

  return (
    <div
      ref={dialogRef}
      role="dialog"
      aria-modal="true"
      aria-busy={pending}
      aria-label={t("print.dialogLabel")}
      className="msheet-print-preview fixed inset-0 z-(--layer-print-preview) flex flex-col bg-surface-hover"
      data-testid="print-preview"
    >
      <style media="print">{viewModel.pages.map((page, index) => (
        `@page msheet-print-page-${index} { size: ${page.paperWidthMm}mm ${page.paperHeightMm}mm; margin: 0; }`
        + `.msheet-print-page[data-page-number="${page.pageNumber}"] { page: msheet-print-page-${index}; }`
      )).join("\n")}</style>
      <header className="msheet-print-controls flex h-14 shrink-0 items-center justify-between border-b border-border-strong bg-surface px-5 shadow-sm">
        <div>
          <h2 className="text-title font-semibold text-fg">{t("print.title")}</h2>
          <p className="text-control text-fg-muted">{t("print.pages", { count: viewModel.pageCount })}</p>
        </div>
        <div className="flex items-center gap-2">
          <button ref={closeButtonRef} type="button" className="rounded-lg border border-border-strong px-3 py-2 text-body text-fg-secondary hover:bg-surface-muted" onClick={close} aria-label={t("print.close")}>
            {t("settings.cancel")}
          </button>
          <button type="button" className="rounded-lg bg-accent px-4 py-2 text-body font-semibold text-accent-fg hover:bg-accent-hover" disabled={pending || !!error} onClick={() => window.print()} data-testid="print-browser-button">
            {t("print.print")}
          </button>
        </div>
      </header>
      {error ? <p role="alert" className="msheet-print-controls bg-danger-subtle px-5 py-2 text-sm text-danger">{error}</p> : null}
      <div className="flex min-h-0 flex-1">
        <aside className="msheet-print-controls w-[300px] shrink-0 overflow-y-auto border-r border-border-strong bg-surface p-4">
          <div className="space-y-4">
            <label className="grid gap-1 text-control font-semibold text-fg-secondary">
              {t("print.scope")}
              <select
                disabled={pending}
                value={readModel.scope}
                onChange={(event) => actions.setScope(event.target.value as SpreadsheetPrintScope)}
                className="h-9 rounded-md border border-border-strong px-2 text-body font-normal"
                data-testid="print-scope"
              >
                {readModel.scopeOptions.map((option) => <option key={option.id} value={option.id} disabled={!option.enabled}>{t(SCOPE_LABELS[option.id])}</option>)}
              </select>
            </label>
            <fieldset disabled={settingsDisabled || pending} className="space-y-4">
            <p className="rounded-md bg-accent-subtle px-2 py-1.5 text-caption text-accent-hover">{t("print.activeSheetSettings")}</p>
            {viewModel.warnings.length > 0 ? (
              <section
                className="grid gap-1.5 rounded-md border border-warning/40 bg-warning-subtle p-2.5"
                aria-label={t("print.warnings")}
                data-testid="print-warnings"
              >
                <h3 className="text-control font-semibold text-warning">
                  {t("print.warnings")}
                </h3>
                {viewModel.warnings.map((warning) => (
                  <p
                    key={warning.key}
                    className="text-caption leading-4 text-warning"
                    data-testid="print-warning"
                    data-warning-kind={warning.kind}
                  >
                    {warning.kind === "unsupported-sheet-object"
                      ? t("print.warning.unsupportedObject", {
                          name: warning.objectName,
                          kind: t(warning.objectKind === "timeline"
                            ? "print.object.timeline"
                            : "print.object.slicer"),
                        })
                      : t("print.warning.clippedObject", {
                          name: warning.objectName,
                          sheet: warning.sheetName,
                        })}
                  </p>
                ))}
              </section>
            ) : null}
            <section className="grid gap-2 rounded-md border border-border p-2.5" aria-label={t("print.area")}>
              <div>
                <h3 className="text-control font-semibold text-fg-secondary">{t("print.area")}</h3>
                <p className="mt-0.5 break-words font-mono text-caption text-fg-secondary" data-testid="print-area-reference">
                  {readModel.activeSheetPrintArea.rangeText || t("print.area.automatic")}
                </p>
              </div>
              <div className="flex gap-2">
                <button
                  type="button"
                  className="min-w-0 flex-1 rounded-md border border-border-strong px-2 py-1.5 text-caption font-medium text-fg-secondary enabled:hover:bg-surface-muted disabled:cursor-not-allowed disabled:opacity-50"
                  disabled={!readModel.activeSheetPrintArea.setFromSelection.enabled}
                  onClick={() => actions.dispatchPrintCommand(
                    readModel.activeSheetPrintArea.setFromSelection.command,
                  )}
                  data-testid="print-area-set"
                >
                  {t("print.area.set")}
                </button>
                <button
                  type="button"
                  className="min-w-0 flex-1 rounded-md border border-border-strong px-2 py-1.5 text-caption font-medium text-fg-secondary enabled:hover:bg-surface-muted disabled:cursor-not-allowed disabled:opacity-50"
                  disabled={!readModel.activeSheetPrintArea.clear.enabled}
                  onClick={() => actions.dispatchPrintCommand(
                    readModel.activeSheetPrintArea.clear.command,
                  )}
                  data-testid="print-area-clear"
                >
                  {t("print.area.clear")}
                </button>
              </div>
            </section>
            <section className="grid gap-2 rounded-md border border-border p-2.5" aria-label={t("print.breaks")}>
              <div>
                <h3 className="text-control font-semibold text-fg-secondary">{t("print.breaks")}</h3>
                {readModel.activeSheetPageBreaks.rowBreaks.length === 0
                  && readModel.activeSheetPageBreaks.columnBreaks.length === 0 ? (
                    <p className="mt-0.5 text-caption text-fg-secondary">{t("print.breaks.automatic")}</p>
                  ) : null}
              </div>
              <div className="grid grid-cols-2 gap-1.5">
                <button
                  type="button"
                  className="rounded-md border border-border-strong px-2 py-1.5 text-caption font-medium text-fg-secondary enabled:hover:bg-surface-muted disabled:cursor-not-allowed disabled:opacity-50"
                  disabled={!readModel.activeSheetPageBreaks.insertRowAtActiveCell.enabled}
                  onClick={() => actions.dispatchPrintCommand(
                    readModel.activeSheetPageBreaks.insertRowAtActiveCell.command,
                  )}
                  data-testid="manual-row-break-insert"
                >
                  {t("print.breaks.insertRow")}
                </button>
                <button
                  type="button"
                  className="rounded-md border border-border-strong px-2 py-1.5 text-caption font-medium text-fg-secondary enabled:hover:bg-surface-muted disabled:cursor-not-allowed disabled:opacity-50"
                  disabled={!readModel.activeSheetPageBreaks.insertColumnAtActiveCell.enabled}
                  onClick={() => actions.dispatchPrintCommand(
                    readModel.activeSheetPageBreaks.insertColumnAtActiveCell.command,
                  )}
                  data-testid="manual-column-break-insert"
                >
                  {t("print.breaks.insertColumn")}
                </button>
              </div>
              <div className="grid gap-1.5">
                {[
                  ...readModel.activeSheetPageBreaks.rowBreaks,
                  ...readModel.activeSheetPageBreaks.columnBreaks,
                ].map((item) => (
                  <ManualPageBreakControl
                    strings={strings}
                    key={`${item.axis}:${item.index}`}
                    dispatch={actions.dispatchPrintCommand}
                    item={item}
                    limit={item.axis === "row"
                      ? readModel.activeSheetPageBreaks.rowLimit
                      : readModel.activeSheetPageBreaks.columnLimit}
                  />
                ))}
              </div>
              <button
                type="button"
                className="rounded-md border border-border-strong px-2 py-1.5 text-caption font-medium text-fg-secondary enabled:hover:bg-surface-muted disabled:cursor-not-allowed disabled:opacity-50"
                disabled={!readModel.activeSheetPageBreaks.clearAll.enabled}
                onClick={() => actions.dispatchPrintCommand(
                  readModel.activeSheetPageBreaks.clearAll.command,
                )}
                data-testid="manual-page-breaks-clear"
              >
                {t("print.breaks.clear")}
              </button>
            </section>
            <section className="grid gap-2 rounded-md border border-border p-2.5" aria-label={t("print.titles")}>
              <h3 className="text-control font-semibold text-fg-secondary">{t("print.titles")}</h3>
              <div className="grid gap-1.5">
                <div className="flex items-center justify-between gap-2">
                  <span className="text-caption font-medium text-fg-secondary">{t("print.titles.rows")}</span>
                  <code className="text-caption text-fg-secondary" data-testid="repeat-title-rows-reference">
                    {readModel.activeSheetRepeatTitles.rows.rangeText || t("print.titles.none")}
                  </code>
                </div>
                <div className="grid grid-cols-2 gap-1.5">
                  <button
                    type="button"
                    className="rounded-md border border-border-strong px-2 py-1.5 text-caption font-medium text-fg-secondary enabled:hover:bg-surface-muted disabled:cursor-not-allowed disabled:opacity-50"
                    disabled={!readModel.activeSheetRepeatTitles.rows.setFromSelection.enabled}
                    onClick={() => actions.dispatchPrintCommand(
                      readModel.activeSheetRepeatTitles.rows.setFromSelection.command,
                    )}
                    data-testid="repeat-title-rows-set"
                  >
                    {t("print.titles.setRows")}
                  </button>
                  <button
                    type="button"
                    className="rounded-md border border-border-strong px-2 py-1.5 text-caption font-medium text-fg-secondary enabled:hover:bg-surface-muted disabled:cursor-not-allowed disabled:opacity-50"
                    disabled={!readModel.activeSheetRepeatTitles.rows.clear.enabled}
                    onClick={() => actions.dispatchPrintCommand(
                      readModel.activeSheetRepeatTitles.rows.clear.command,
                    )}
                    data-testid="repeat-title-rows-clear"
                  >
                    {t("print.titles.clearRows")}
                  </button>
                </div>
              </div>
              <div className="grid gap-1.5">
                <div className="flex items-center justify-between gap-2">
                  <span className="text-caption font-medium text-fg-secondary">{t("print.titles.columns")}</span>
                  <code className="text-caption text-fg-secondary" data-testid="repeat-title-columns-reference">
                    {readModel.activeSheetRepeatTitles.columns.rangeText || t("print.titles.none")}
                  </code>
                </div>
                <div className="grid grid-cols-2 gap-1.5">
                  <button
                    type="button"
                    className="rounded-md border border-border-strong px-2 py-1.5 text-caption font-medium text-fg-secondary enabled:hover:bg-surface-muted disabled:cursor-not-allowed disabled:opacity-50"
                    disabled={!readModel.activeSheetRepeatTitles.columns.setFromSelection.enabled}
                    onClick={() => actions.dispatchPrintCommand(
                      readModel.activeSheetRepeatTitles.columns.setFromSelection.command,
                    )}
                    data-testid="repeat-title-columns-set"
                  >
                    {t("print.titles.setColumns")}
                  </button>
                  <button
                    type="button"
                    className="rounded-md border border-border-strong px-2 py-1.5 text-caption font-medium text-fg-secondary enabled:hover:bg-surface-muted disabled:cursor-not-allowed disabled:opacity-50"
                    disabled={!readModel.activeSheetRepeatTitles.columns.clear.enabled}
                    onClick={() => actions.dispatchPrintCommand(
                      readModel.activeSheetRepeatTitles.columns.clear.command,
                    )}
                    data-testid="repeat-title-columns-clear"
                  >
                    {t("print.titles.clearColumns")}
                  </button>
                </div>
              </div>
              <button
                type="button"
                className="rounded-md border border-border-strong px-2 py-1.5 text-caption font-medium text-fg-secondary enabled:hover:bg-surface-muted disabled:cursor-not-allowed disabled:opacity-50"
                disabled={!readModel.activeSheetRepeatTitles.clearAll.enabled}
                onClick={() => actions.dispatchPrintCommand(
                  readModel.activeSheetRepeatTitles.clearAll.command,
                )}
                data-testid="repeat-titles-clear"
              >
                {t("print.titles.clear")}
              </button>
            </section>
            <section className="grid gap-2 rounded-md border border-border p-2.5" aria-label={t("print.headerFooter")}>
              <div className="flex items-center justify-between gap-2">
                <h3 className="text-control font-semibold text-fg-secondary">{t("print.headerFooter")}</h3>
                <button
                  type="button"
                  className="whitespace-nowrap text-caption font-medium text-fg-secondary enabled:hover:text-fg disabled:opacity-40"
                  disabled={!readModel.activeSheetHeaderFooter.clearAll.enabled}
                  onClick={() => actions.dispatchPrintCommand(
                    readModel.activeSheetHeaderFooter.clearAll.command,
                  )}
                  data-testid="header-footer-clear"
                >
                  {t("print.headerFooter.clearAll")}
                </button>
              </div>
              <div className="grid gap-1.5">
                <h4 className="text-caption font-semibold text-fg-secondary">{t("print.headerFooter.header")}</h4>
                <div className="grid gap-1.5">
                  {(["left", "center", "right"] as const).map((alignment) => (
                    <HeaderFooterFieldControl
                      strings={strings}
                      key={`header:${alignment}`}
                      dispatch={actions.dispatchPrintCommand}
                      item={readModel.activeSheetHeaderFooter.header[alignment]}
                    />
                  ))}
                </div>
              </div>
              <div className="grid gap-1.5">
                <h4 className="text-caption font-semibold text-fg-secondary">{t("print.headerFooter.footer")}</h4>
                <div className="grid gap-1.5">
                  {(["left", "center", "right"] as const).map((alignment) => (
                    <HeaderFooterFieldControl
                      strings={strings}
                      key={`footer:${alignment}`}
                      dispatch={actions.dispatchPrintCommand}
                      item={readModel.activeSheetHeaderFooter.footer[alignment]}
                    />
                  ))}
                </div>
              </div>
            </section>
            <label className="grid gap-1 text-control font-semibold text-fg-secondary">
              {t("print.orientation")}
              <select value={activeSettings.orientation} onChange={(event) => updateSettings({ orientation: event.target.value as WorksheetPrintSettings["orientation"] })} className="h-9 rounded-md border border-border-strong px-2 text-body font-normal" data-testid="print-orientation">
                <option value="portrait">{t("print.orientation.portrait")}</option>
                <option value="landscape">{t("print.orientation.landscape")}</option>
              </select>
            </label>
            <label className="grid gap-1 text-control font-semibold text-fg-secondary">
              {t("print.paperSize")}
              <select
                value={paperValue}
                onChange={(event) => {
                  const value = event.target.value;
                  const paperSize: PrintPaperSize = value === "custom"
                    ? { kind: "custom", widthMm: 210, heightMm: 297 }
                    : { kind: "preset", id: value as Extract<PrintPaperSize, { kind: "preset" }>["id"] };
                  updateSettings({ paperSize });
                }}
                className="h-9 rounded-md border border-border-strong px-2 text-body font-normal"
                data-testid="print-paper-size"
              >
                {PAPER_OPTIONS.map((option) => <option key={option.value} value={option.value}>{t(option.label)}</option>)}
              </select>
            </label>
            {customPaperSize ? (
              <div className="grid grid-cols-2 gap-2">
                <NumberField label={t("print.widthMm")} value={customPaperSize.widthMm} onChange={(widthMm) => updateSettings({ paperSize: { kind: "custom", widthMm, heightMm: customPaperSize.heightMm } })} />
                <NumberField label={t("print.heightMm")} value={customPaperSize.heightMm} onChange={(heightMm) => updateSettings({ paperSize: { kind: "custom", widthMm: customPaperSize.widthMm, heightMm } })} />
              </div>
            ) : null}
            <label className="grid gap-1 text-control font-semibold text-fg-secondary">
              {t("print.margins")}
              <select
                value={marginValue}
                onChange={(event) => {
                  const value = event.target.value;
                  const margins: PrintMargins = value === "custom"
                    ? { kind: "custom", topMm: 19.05, rightMm: 17.78, bottomMm: 19.05, leftMm: 17.78 }
                    : { kind: "preset", id: value as Extract<PrintMargins, { kind: "preset" }>["id"] };
                  updateSettings({ margins });
                }}
                className="h-9 rounded-md border border-border-strong px-2 text-body font-normal"
                data-testid="print-margins"
              >
                {MARGIN_OPTIONS.map((option) => <option key={option.value} value={option.value}>{t(option.label)}</option>)}
              </select>
            </label>
            {customMargins ? (
              <div className="grid grid-cols-2 gap-2">
                {(["top", "right", "bottom", "left"] as const).map((side) => (
                  <NumberField
                    key={side}
                    label={t(`print.margin.${side}` as UiMessageKey)}
                    value={customMargins[`${side}Mm`]}
                    onChange={(value) => updateSettings({ margins: { ...customMargins, [`${side}Mm`]: value } })}
                  />
                ))}
              </div>
            ) : null}
            <label className="grid gap-1 text-control font-semibold text-fg-secondary">
              {t("print.scaling")}
              <select
                value={activeSettings.scaling.kind}
                onChange={(event) => {
                  const kind = event.target.value as PrintScaling["kind"];
                  updateSettings({ scaling: kind === "percentage" ? { kind, percentage: 100 } : { kind } });
                }}
                className="h-9 rounded-md border border-border-strong px-2 text-body font-normal"
                data-testid="print-scaling"
              >
                {SCALING_OPTIONS.map((option) => <option key={option.value} value={option.value}>{t(option.label)}</option>)}
              </select>
            </label>
            {activeSettings.scaling.kind === "percentage" ? (
              <NumberField label="%" value={activeSettings.scaling.percentage} onChange={(percentage) => updateSettings({ scaling: { kind: "percentage", percentage } })} />
            ) : null}
            <label className="flex items-center gap-2 text-control text-fg-secondary">
              <input type="checkbox" checked={activeSettings.printGridlines} onChange={(event) => updateSettings({ printGridlines: event.target.checked })} data-testid="print-gridlines" />
              {t("print.gridlines")}
            </label>
            <label className="flex items-center gap-2 text-control text-fg-secondary">
              <input type="checkbox" checked={activeSettings.printHeadings} onChange={(event) => updateSettings({ printHeadings: event.target.checked })} data-testid="print-headings" />
              {t("print.headings")}
            </label>
            </fieldset>
          </div>
        </aside>
        <main className="msheet-print-pages flex min-w-0 flex-1 flex-col items-start gap-8 overflow-auto p-8 print:block print:overflow-visible print:p-0">
          {viewModel.pages.map((page) => (
            <div key={page.key} className="mx-auto flex w-max shrink-0 flex-col items-center gap-2 print:block">
              <div className="msheet-print-controls text-control font-medium text-fg-secondary">
                {page.sheetName} · {t("print.pageOf", { page: page.pageNumber, count: page.pageCount })}
                {page.manualRowBreakBefore ? (
                  <span className="ml-2 text-accent" data-testid="manual-page-break-indicator">
                    · {t("print.breaks.rowIndicator")}
                  </span>
                ) : null}
                {page.manualColumnBreakBefore ? (
                  <span className="ml-2 text-accent" data-testid="manual-page-break-indicator">
                    · {t("print.breaks.columnIndicator")}
                  </span>
                ) : null}
              </div>
              <PrintPage page={page} strings={strings} />
            </div>
          ))}
        </main>
      </div>
    </div>
  );
}

function PrintText({text}: {text: SpreadsheetPrintPreviewTextViewModel}) {
  return (
    <div
      className="absolute overflow-hidden"
      style={{
        left: `${text.clipLeftMm}mm`,
        top: `${text.topMm}mm`,
        width: `${text.clipWidthMm}mm`,
        height: `${text.heightMm}mm`,
        zIndex: 1,
      }}
      data-testid="print-cell-text-clip"
      data-row={text.row}
      data-col={text.col}
    >
      <div
        className="absolute flex"
        style={{
          left: `${text.textBoxLeftMm - text.clipLeftMm}mm`,
          top: 0,
          width: `${text.textBoxWidthMm}mm`,
          height: `${text.heightMm}mm`,
          color: text.textColor,
          paddingLeft: `${text.textPaddingMm}mm`,
          paddingRight: `${text.textPaddingMm}mm`,
          font: getPrintTextFontCss({family: text.fontFamily, sizePt: text.fontSizePt, weight: text.fontWeight, style: text.fontStyle}, text.lineHeightPt),
          textDecoration: text.segments ? "none" : text.textDecoration,
          justifyContent: text.paintTextAlign === "center" ? "center" : text.paintTextAlign === "right" ? "flex-end" : "flex-start",
          alignItems: text.verticalAlign === "top" ? "flex-start" : text.verticalAlign === "bottom" ? "flex-end" : "center",
          textAlign: text.paintTextAlign,
        }}
        data-testid="print-cell-text"
      >
        {text.fillLayout ? <>
          <span style={{flexShrink: 0, whiteSpace: "pre"}}>{text.fillLayout.before}</span>
          <span style={{flex: 1, minWidth: 0, overflow: "hidden", whiteSpace: "pre"}}>
            {text.fill?.char.repeat(text.fillLayout.repeatCount + 1)}
          </span>
          <span style={{flexShrink: 0, whiteSpace: "pre"}}>{text.fillLayout.after}</span>
        </> : <span
          style={{
            lineHeight: text.segments ? 0 : undefined,
            flexShrink: text.wrapStyle === "wrap" ? 1 : 0,
            overflowWrap: text.wrapStyle === "wrap" ? "anywhere" : "normal",
            minWidth: text.wrapStyle === "wrap" ? 0 : undefined,
            whiteSpace: text.wrapStyle === "wrap" ? "pre-wrap" : "pre",
            width: text.wrapStyle === "wrap" ? "100%" : undefined,
          }}
        >
          {text.segments ? text.segments.map((segment, index) => segment.baselineShiftPt !== 0 ? <span key={index} style={{
            // The nominal box aligns with base runs; only the reduced glyphs move.
            font: getPrintTextFontCss({...segment.font, sizePt: segment.nominalSizePt}, segment.lineHeightPt),
            verticalAlign: "baseline",
          }}><span style={{
            font: getPrintTextFontCss(segment.font, 0), color: segment.textColor,
            textDecoration: segment.textDecoration, verticalAlign: "baseline",
            position: "relative", top: `${-segment.baselineShiftPt}pt`,
          }}>{segment.text}</span></span> : <span key={index} style={{
            font: getPrintTextFontCss(segment.font, segment.lineHeightPt), color: segment.textColor,
            textDecoration: segment.textDecoration, verticalAlign: "baseline",
            position: "relative", top: `${-segment.baselineShiftPt}pt`,
          }}>{segment.text}</span>) : text.text}
        </span>}
      </div>
    </div>
  );
}
