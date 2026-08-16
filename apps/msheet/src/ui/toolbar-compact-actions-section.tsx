import {
  useEffect,
  useId,
  useRef,
  useState,
  type ReactNode,
} from "react";
import { MoreIcon } from "./icons";
import { FilterToolbarButton } from "./toolbar-filter-button";
import { ToolbarTablePicker } from "./toolbar-table-picker";
import { ToolButton, useDismissibleMenu } from "./toolbar-primitives";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";
import type {
  ToolbarActionsModel,
  ToolbarClearModel,
  ToolbarFilterModel,
  ToolbarFreezePaneModel,
  ToolbarGridlinesModel,
  ToolbarMergeModel,
  ToolbarTableModel,
} from "./use-toolbar-actions-model";
import type { ToolbarFormattingModel } from "./use-toolbar-formatting-model";
import { getSpreadsheetSemanticCommandId } from "./spreadsheet-command-ids";
import { handleMenuKeyboardNavigation } from "./menu-primitives";
import { focusMenuElement, getFocusableMenuElements } from "./menu-keyboard";

const FREEZE_LABEL_KEYS: Record<ToolbarFreezePaneModel["options"][number]["id"], UiMessageKey> = {
  "freeze-first-column": "toolbar.freezeFirstColumn",
  "freeze-panes": "toolbar.freezePanes",
  "freeze-top-row": "toolbar.freezeTopRow",
  unfreeze: "toolbar.unfreezePanes",
};
const CLEAR_LABEL_KEYS: Record<ToolbarClearModel["options"][number]["id"], UiMessageKey> = {
  all: "toolbar.clearAll",
  content: "toolbar.clearContent",
  formatting: "toolbar.clearFormatting",
};

function ToolbarOverflowMenuGroup({
  children,
  label,
  separated = false,
}: {
  children: ReactNode;
  label: string;
  separated?: boolean;
}) {
  return (
    <div
      role="group"
      aria-label={label}
      className={separated ? "mt-1 border-t border-gray-100 pt-1" : undefined}
    >
      <div
        aria-hidden="true"
        className="px-3 pb-1 pt-1.5 text-[10px] font-semibold uppercase tracking-[0.08em] text-gray-400"
      >
        {label}
      </div>
      {children}
    </div>
  );
}

function ToolbarOverflowDisclosure({
  children,
  label,
  menuItemClass,
}: {
  children: ReactNode;
  label: string;
  menuItemClass: string;
}) {
  const [open, setOpen] = useState(false);
  const triggerRef = useRef<HTMLButtonElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const menuId = useId();

  useEffect(() => {
    if (!open) return undefined;
    const frame = requestAnimationFrame(() => {
      focusMenuElement(getFocusableMenuElements(menuRef.current ?? document)[0]);
    });
    return () => cancelAnimationFrame(frame);
  }, [open]);

  return (
    <>
      <button
        ref={triggerRef}
        type="button"
        role="menuitem"
        aria-controls={menuId}
        aria-expanded={open}
        className={`${menuItemClass} justify-between`}
        onClick={() => setOpen((value) => !value)}
        onKeyDown={(event) => {
          if (event.key === "ArrowRight") {
            event.preventDefault();
            event.stopPropagation();
            if (open) {
              focusMenuElement(getFocusableMenuElements(menuRef.current ?? document)[0]);
            } else {
              setOpen(true);
            }
          } else if (event.key === "ArrowLeft" && open) {
            event.preventDefault();
            event.stopPropagation();
            setOpen(false);
          }
        }}
      >
        <span>{label}</span>
        <span
          aria-hidden="true"
          className={`transition-transform ${open ? "rotate-90" : ""}`}
        >
          ›
        </span>
      </button>
      {open ? (
        <div
          ref={menuRef}
          id={menuId}
          role="group"
          aria-label={label}
          className="pb-1 pl-2"
          onKeyDown={(event) => {
            if (event.key !== "ArrowLeft") return;
            event.preventDefault();
            event.stopPropagation();
            setOpen(false);
            triggerRef.current?.focus();
          }}
        >
          {children}
        </div>
      ) : null}
    </>
  );
}

interface ToolbarCompactActionsSectionProps {
  conditionalFormatPanelOpen: boolean;
  formatting: ToolbarFormattingModel;
  model: ToolbarActionsModel;
  onCreateTable: () => void;
  onFind: () => void;
  onInsertChart: () => void;
  onInsertPivotTable: () => void;
  onOpenSettings: () => void;
  onRemoveDuplicates: () => void;
  removeDuplicatesEnabled: boolean;
  onTrimWhitespace: () => void;
  trimWhitespaceEnabled: boolean;
  onTextToColumns: () => void;
  textToColumnsEnabled: boolean;
  onToggleConditionalFormatPanel: () => void;
}

export function ToolbarCompactActionsSection({
  conditionalFormatPanelOpen,
  formatting,
  model,
  onCreateTable,
  onFind,
  onInsertChart,
  onInsertPivotTable,
  onOpenSettings,
  onRemoveDuplicates,
  removeDuplicatesEnabled,
  onTrimWhitespace,
  trimWhitespaceEnabled,
  onTextToColumns,
  textToColumnsEnabled,
  onToggleConditionalFormatPanel,
}: ToolbarCompactActionsSectionProps) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const triggerRef = useRef<HTMLButtonElement>(null);
  const focusOnOpenRef = useRef<"first" | "last">("first");
  const menuId = useId();
  useDismissibleMenu(open, rootRef, setOpen, triggerRef);

  useEffect(() => {
    if (!open) return undefined;
    const frame = requestAnimationFrame(() => {
      const items = getFocusableMenuElements(menuRef.current ?? document);
      focusMenuElement(
        focusOnOpenRef.current === "last" ? items[items.length - 1] : items[0],
      );
      focusOnOpenRef.current = "first";
    });
    return () => cancelAnimationFrame(frame);
  }, [open]);

  const { actions, viewModel } = model;
  const clear: ToolbarClearModel = { ...viewModel.clear, ...actions.clear };
  const filter: ToolbarFilterModel = { ...viewModel.filter, ...actions.filter };
  const freeze: ToolbarFreezePaneModel = { ...viewModel.freeze, ...actions.freeze };
  const gridlines: ToolbarGridlinesModel = { ...viewModel.gridlines, ...actions.gridlines };
  const merge: ToolbarMergeModel = { ...viewModel.merge, ...actions.merge };
  const table: ToolbarTableModel = { ...viewModel.table, ...actions.table };
  const formattingModel = {
    ...formatting.viewModel.formatting,
    ...formatting.actions.formatting,
  };
  const strikethrough = formattingModel.textStyles.find(
    (option) => option.style === "strikethrough",
  );
  const alignmentOptions = [
    ["toolbar.alignLeft", formattingModel.horizontalAligns.find((option) => option.align === "left")],
    ["toolbar.alignCenter", formattingModel.horizontalAligns.find((option) => option.align === "center")],
    ["toolbar.alignRight", formattingModel.horizontalAligns.find((option) => option.align === "right")],
    ["toolbar.alignTop", formattingModel.verticalAligns.find((option) => option.verticalAlign === "top")],
    ["toolbar.alignMiddle", formattingModel.verticalAligns.find((option) => option.verticalAlign === "middle")],
    ["toolbar.alignBottom", formattingModel.verticalAligns.find((option) => option.verticalAlign === "bottom")],
  ] as const;
  const wrapLabelKeys = {
    clip: "toolbar.textWrapping.clip",
    overflow: "toolbar.textWrapping.overflow",
    wrap: "toolbar.textWrapping.wrap",
  } as const satisfies Record<typeof formattingModel.wrapStyles[number]["wrapStyle"], UiMessageKey>;
  const menuItemClass = "flex min-h-8 w-full items-center gap-2 rounded-md px-3 py-1.5 text-left text-[12px] text-gray-700 outline-none hover:bg-gray-100 focus:bg-gray-100 disabled:cursor-not-allowed disabled:text-gray-400 disabled:hover:bg-transparent";

  const run = (command: () => void) => {
    command();
    setOpen(false);
  };

  return (
    <>
      <FilterToolbarButton filter={filter} />
      <ToolbarTablePicker
        disabled={viewModel.isEditing}
        onCreateTable={onCreateTable}
        table={table}
      />
      <div ref={rootRef} className="relative">
        <ToolButton
          title={t("toolbar.moreTools")}
          active={open}
          buttonRef={triggerRef}
          ariaControls={menuId}
          ariaExpanded={open}
          ariaHasPopup="menu"
          onClick={() => {
            focusOnOpenRef.current = "first";
            setOpen((value) => !value);
          }}
          onKeyDown={(event) => {
            if (event.key !== "ArrowDown" && event.key !== "ArrowUp") return;
            event.preventDefault();
            focusOnOpenRef.current = event.key === "ArrowUp" ? "last" : "first";
            setOpen(true);
          }}
        >
          <MoreIcon />
        </ToolButton>
        {open ? (
          <div
            ref={menuRef}
            id={menuId}
            role="menu"
            aria-label={t("toolbar.moreTools")}
            data-testid="toolbar-more-tools-menu"
            className="absolute right-0 top-[30px] z-[100] max-h-[calc(100vh-84px)] w-[272px] overflow-y-auto rounded-lg border border-gray-200 bg-white p-1.5 shadow-[0_14px_36px_rgba(15,23,42,0.2)]"
            onKeyDown={(event) => {
              if (event.key === "Escape") return;
              event.stopPropagation();
              handleMenuKeyboardNavigation(event);
            }}
          >
            <ToolbarOverflowMenuGroup label={t("menu.data")}>
            <button
              type="button"
              data-command-id={getSpreadsheetSemanticCommandId(merge.primary.command)}
              role="menuitem"
              className={menuItemClass}
              disabled={!merge.primary.enabled}
              title={t(
                merge.primary.state === "splitSelection"
                  ? "toolbar.merge.splitSelection"
                  : merge.primary.state === "editingUnavailable"
                    ? "toolbar.merge.editingUnavailable"
                    : merge.primary.state === "singleRangeUnavailable"
                      ? "toolbar.merge.singleRangeUnavailable"
                      : merge.primary.state === "allUnavailable"
                        ? "toolbar.merge.allUnavailable"
                        : "toolbar.merge.selectedCells",
              )}
              onClick={() => run(() => merge.dispatchCommand(merge.primary.command))}
            >
              {t(
                merge.primary.state === "splitSelection"
                  ? "toolbar.merge.splitSelection"
                  : "toolbar.merge.selectedCells",
              )}
            </button>
            <button
              type="button"
              data-command-id={getSpreadsheetSemanticCommandId(filter.primary.command)}
              role="menuitem"
              className={menuItemClass}
              disabled={!filter.primary.enabled}
              onClick={() => run(() => filter.dispatchCommand(filter.primary.command))}
            >
              {filter.primary.active ? t("contextMenu.clearFilter") : t("contextMenu.createFilter")}
            </button>
            <button
              type="button"
              data-command-id="remove-duplicates"
              role="menuitem"
              className={menuItemClass}
              disabled={!removeDuplicatesEnabled}
              onClick={() => run(onRemoveDuplicates)}
            >
              {t("toolbar.removeDuplicates")}
            </button>
            <button
              type="button"
              data-command-id="trim-whitespace"
              role="menuitem"
              className={menuItemClass}
              disabled={!trimWhitespaceEnabled}
              onClick={() => run(onTrimWhitespace)}
            >
              {t("trimWhitespace.title")}
            </button>
            <button
              type="button"
              data-command-id="text-to-columns"
              role="menuitem"
              className={menuItemClass}
              disabled={!textToColumnsEnabled}
              onClick={() => run(onTextToColumns)}
            >
              {t("textToColumns.title")}
            </button>
            </ToolbarOverflowMenuGroup>
            <ToolbarOverflowMenuGroup label={t("menu.format")} separated>
            <button
              type="button"
              data-command-id={strikethrough
                ? getSpreadsheetSemanticCommandId(strikethrough.command)
                : undefined}
              role="menuitemcheckbox"
              aria-checked={strikethrough?.active ?? false}
              className={menuItemClass}
              disabled={!strikethrough?.enabled}
              onClick={() => strikethrough
                ? run(() => formattingModel.dispatchCommand(strikethrough.command))
                : undefined}
            >
              <span className="flex-1">{t("toolbar.strikethrough")}</span>
              {strikethrough?.active ? <span aria-hidden="true">✓</span> : null}
            </button>
            <button
              type="button"
              role="menuitemcheckbox"
              aria-checked={conditionalFormatPanelOpen}
              className={menuItemClass}
              disabled={viewModel.isEditing}
              onClick={() => run(onToggleConditionalFormatPanel)}
            >
              <span className="flex-1">{t("toolbar.conditionalFormatting")}</span>
              {conditionalFormatPanelOpen ? <span aria-hidden="true">✓</span> : null}
            </button>
            <ToolbarOverflowDisclosure
              label={t("toolbar.alignment")}
              menuItemClass={menuItemClass}
            >
                {alignmentOptions.map(([labelKey, option]) => option ? (
                  <button
                    key={labelKey}
                    type="button"
                    data-command-id={getSpreadsheetSemanticCommandId(option.command)}
                    role="menuitemradio"
                    aria-checked={option.active}
                    className={menuItemClass}
                    disabled={!option.enabled}
                    onClick={() => run(() => formattingModel.dispatchCommand(option.command))}
                  >
                    <span className="flex-1">{t(labelKey)}</span>
                    {option.active ? <span aria-hidden="true">✓</span> : null}
                  </button>
                ) : null)}
            </ToolbarOverflowDisclosure>
            <ToolbarOverflowDisclosure
              label={t("toolbar.textWrapping.label")}
              menuItemClass={menuItemClass}
            >
                {formattingModel.wrapStyles.map((option) => (
                  <button
                    key={option.wrapStyle}
                    type="button"
                    data-command-id={getSpreadsheetSemanticCommandId(option.command)}
                    role="menuitemradio"
                    aria-checked={option.active}
                    className={menuItemClass}
                    disabled={!option.enabled}
                    onClick={() => run(() => formattingModel.dispatchCommand(option.command))}
                  >
                    <span className="flex-1">{t(wrapLabelKeys[option.wrapStyle])}</span>
                    {option.active ? <span aria-hidden="true">✓</span> : null}
                  </button>
                ))}
            </ToolbarOverflowDisclosure>
            <ToolbarOverflowDisclosure
              label={t("toolbar.clearOptions")}
              menuItemClass={menuItemClass}
            >
                {clear.options.map((option) => (
                  <button
                    key={option.id}
                    type="button"
                    data-command-id={getSpreadsheetSemanticCommandId(option.command)}
                    role="menuitem"
                    className={menuItemClass}
                    disabled={!option.enabled}
                    onClick={() => run(() => clear.dispatchCommand(option.command))}
                  >
                    {t(CLEAR_LABEL_KEYS[option.id])}
                  </button>
                ))}
            </ToolbarOverflowDisclosure>
            </ToolbarOverflowMenuGroup>
            <ToolbarOverflowMenuGroup label={t("menu.view")} separated>
            <button
              type="button"
              data-command-id={getSpreadsheetSemanticCommandId(gridlines.command)}
              role="menuitemcheckbox"
              aria-checked={gridlines.checked}
              className={menuItemClass}
              disabled={!gridlines.enabled}
              onClick={() => run(() => gridlines.dispatchCommand(gridlines.command))}
            >
              <span className="flex-1">{t("toolbar.gridlines")}</span>
              {gridlines.checked ? <span aria-hidden="true">✓</span> : null}
            </button>
            <ToolbarOverflowDisclosure
              label={t("toolbar.freezePanesOptions")}
              menuItemClass={menuItemClass}
            >
                {freeze.options.map((option) => (
                  <button
                    key={option.id}
                    type="button"
                    data-command-id={getSpreadsheetSemanticCommandId(option.command)}
                    role="menuitem"
                    className={menuItemClass}
                    disabled={!option.enabled}
                    onClick={() => run(() => freeze.dispatchCommand(option.command))}
                  >
                    {t(FREEZE_LABEL_KEYS[option.id])}
                  </button>
                ))}
            </ToolbarOverflowDisclosure>
            </ToolbarOverflowMenuGroup>
            <ToolbarOverflowMenuGroup label={t("menu.insert")} separated>
            <button type="button" role="menuitem" data-command-id="insert-chart" className={menuItemClass} disabled={viewModel.isEditing} onClick={() => run(onInsertChart)}>
              {t("toolbar.insertChart")}
            </button>
            <button type="button" role="menuitem" data-command-id="insert-pivot-table" className={menuItemClass} disabled={viewModel.isEditing} onClick={() => run(onInsertPivotTable)}>
              {t("toolbar.insertPivotTable")}
            </button>
            </ToolbarOverflowMenuGroup>
            <div className="mt-1 border-t border-gray-100 pt-1" role="group" aria-label={t("toolbar.moreTools")}>
            <button type="button" role="menuitem" data-command-id="find" className={menuItemClass} disabled={viewModel.isEditing} onClick={() => run(onFind)}>
              {t("toolbar.find")}
            </button>
            <button type="button" role="menuitem" data-command-id="settings" className={menuItemClass} onClick={() => {
              setOpen(false);
              onOpenSettings();
            }}>
              {t("toolbar.settings")}
            </button>
            </div>
          </div>
        ) : null}
      </div>
    </>
  );
}
