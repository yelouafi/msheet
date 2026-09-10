import { Toolbar } from "./Toolbar";
import { FormulaBar } from "./FormulaBar";
import { Grid } from "./Grid";
import { SheetTabs } from "./SheetTabs";
import { ChartEditorPanel } from "./ChartEditorPanel";
import { ConditionalFormatPanel } from "./ConditionalFormatPanel";
import { CreateTableDialog } from "./CreateTableDialog";
import { CreatePivotTableDialog } from "./CreatePivotTableDialog";
import { FindDialog } from "./FindDialog";
import { GoToDialog } from "./GoToDialog";
import { PivotTableFieldListPanel } from "./PivotTableFieldListPanel";
import { useCallback, useEffect, useState } from "react";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useSheetObjectActions } from "./use-sheet-object-actions";
import { InspectorRail } from "./InspectorRail";
import { StatusBar } from "./StatusBar";
import { usePivotTableFieldListModel } from "./use-pivot-table-model";
import { useChartEditorModel } from "./use-chart-editor-model";
import { CommandFinder } from "./CommandFinder";
import { clampSpreadsheetZoom } from "./spreadsheet-zoom";
import { WorkbookHeader } from "./WorkbookHeader";
import { ToastViewport } from "./ToastViewport";
import { AppMenuBar } from "./AppMenuBar";
import { SettingsModal } from "./toolbar-settings-modal";
import { useDelimitedTextFileCommands } from "./use-delimited-text-file-commands";
import { useNativeWorkbookFileCommands } from "./use-native-workbook-file-commands";
import {
  matchesSpreadsheetCommandShortcut,
  useSpreadsheetCommandRegistry,
} from "./use-spreadsheet-command-registry";
import { PrintPreview } from "./PrintPreview";
import { DataValidationDialog } from "./DataValidationDialog";
import { DataValidationFeedback } from "./DataValidationFeedback";
import { useFormulaBarVisibility } from "./use-formula-bar-visibility";
import { useWorksheetHeadingsVisibility } from "./use-worksheet-headings-visibility";
import { useShowFormulas } from "./use-show-formulas";
import { useWorksheetViewMode } from "./use-worksheet-view-mode";
import { useSplitPanePreferences } from "./use-split-pane-preferences";
import { FillSeriesDialog } from "./FillSeriesDialog";
import { CellShiftDialog } from "./CellShiftDialog";
import { PasteSpecialDialog } from "./PasteSpecialDialog";
import { TextToColumnsDialog } from "./TextToColumnsDialog";
import { RemoveDuplicatesDialog } from "./RemoveDuplicatesDialog";
import { NamedRangeManagerDialog } from "./NamedRangeManagerDialog";
import { HyperlinkDialog } from "./HyperlinkDialog";
import { useHyperlinkHostEffects } from "./hyperlink-host";

type FindDialogMode = "find" | "replace";

function isEditableShortcutTarget(target: EventTarget | null): boolean {
  return target instanceof HTMLElement
    && Boolean(target.closest("input, textarea, select, [contenteditable='true']"));
}

export function Spreadsheet() {
  const showFormulaBar = useFormulaBarVisibility();
  const showFormulas = useShowFormulas();
  const showHeadings = useWorksheetHeadingsVisibility();
  const worksheetViewMode = useWorksheetViewMode();
  const splitPane = useSplitPanePreferences();
  const [conditionalFormatPanelOpen, setConditionalFormatPanelOpen] = useState(false);
  const [createPivotTableDialogOpen, setCreatePivotTableDialogOpen] = useState(false);
  const [createTableDialogOpen, setCreateTableDialogOpen] = useState(false);
  const [dataValidationDialogOpen, setDataValidationDialogOpen] = useState(false);
  const [deleteCellsDialogOpen, setDeleteCellsDialogOpen] = useState(false);
  const [findDialogOpen, setFindDialogOpen] = useState(false);
  const [fillSeriesDialogOpen, setFillSeriesDialogOpen] = useState(false);
  const [insertCellsDialogOpen, setInsertCellsDialogOpen] = useState(false);
  const [hyperlinkDialogOpen, setHyperlinkDialogOpen] = useState(false);
  const [namedRangeManagerOpen, setNamedRangeManagerOpen] = useState(false);
  const [pasteSpecialDialogOpen, setPasteSpecialDialogOpen] = useState(false);
  const [removeDuplicatesDialogOpen, setRemoveDuplicatesDialogOpen] = useState(false);
  const [textToColumnsDialogOpen, setTextToColumnsDialogOpen] = useState(false);
  const [findDialogMode, setFindDialogMode] = useState<FindDialogMode>("find");
  const [goToDialogOpen, setGoToDialogOpen] = useState(false);
  const [commandFinderOpen, setCommandFinderOpen] = useState(false);
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [printPreviewOpen, setPrintPreviewOpen] = useState(false);
  const [inspectorCollapsed, setInspectorCollapsed] = useState(false);
  const [zoom, setZoom] = useState(100);
  const returnFocusToGrid = useGridFocusReturn();
  const sheetObjectActions = useSheetObjectActions();
  const pivotTableFieldListModel = usePivotTableFieldListModel();
  const chartEditorModel = useChartEditorModel();
  const delimitedText = useDelimitedTextFileCommands();
  const nativeWorkbook = useNativeWorkbookFileCommands();
  useHyperlinkHostEffects();
  const inspectorKind = conditionalFormatPanelOpen
    ? "conditionalFormat"
    : chartEditorModel.viewModel
      ? "chart"
      : pivotTableFieldListModel.viewModel
        ? "pivotTable"
        : null;

  const closeConditionalFormatPanel = useCallback(() => {
    setConditionalFormatPanelOpen(false);
    returnFocusToGrid();
  }, [returnFocusToGrid]);

  const toggleConditionalFormatPanel = useCallback(() => {
    setConditionalFormatPanelOpen((open) => !open);
    returnFocusToGrid();
  }, [returnFocusToGrid]);

  const openCreateTable = useCallback(() => setCreateTableDialogOpen(true), []);
  const openDataValidation = useCallback(() => setDataValidationDialogOpen(true), []);
  const openDeleteCells = useCallback(() => setDeleteCellsDialogOpen(true), []);
  const openFind = useCallback(() => {
    setFindDialogMode("find");
    setFindDialogOpen(true);
  }, []);
  const openFillSeries = useCallback(() => setFillSeriesDialogOpen(true), []);
  const openInsertCells = useCallback(() => setInsertCellsDialogOpen(true), []);
  const openHyperlink = useCallback(() => setHyperlinkDialogOpen(true), []);
  const openNamedRangeManager = useCallback(() => setNamedRangeManagerOpen(true), []);
  const openPasteSpecial = useCallback(() => setPasteSpecialDialogOpen(true), []);
  const openRemoveDuplicates = useCallback(() => setRemoveDuplicatesDialogOpen(true), []);
  const openTextToColumns = useCallback(() => setTextToColumnsDialogOpen(true), []);
  const openReplace = useCallback(() => {
    setFindDialogMode("replace");
    setFindDialogOpen(true);
  }, []);
  const openGoTo = useCallback(() => setGoToDialogOpen(true), []);
  const openPivotTable = useCallback(() => setCreatePivotTableDialogOpen(true), []);
  const openCommandFinder = useCallback(() => setCommandFinderOpen(true), []);
  const openSettings = useCallback(() => setSettingsOpen(true), []);
  const openPrintPreview = useCallback(() => setPrintPreviewOpen(true), []);
  const changeZoom = useCallback((nextZoom: number) => {
    setZoom(clampSpreadsheetZoom(nextZoom));
  }, []);
  const changeSplitPaneRatio = useCallback((
    axis: "horizontal" | "vertical",
    ratio: number | null,
  ) => {
    splitPane.applyAxisRatio(axis, ratio);
  }, [splitPane.applyAxisRatio]);
  const commandRegistry = useSpreadsheetCommandRegistry({
    conditionalFormatPanelOpen,
    delimitedText,
    nativeWorkbook,
    onCreateTable: openCreateTable,
    onOpenDataValidation: openDataValidation,
    onOpenDeleteCells: openDeleteCells,
    onFind: openFind,
    onGoTo: openGoTo,
    onInsertChart: sheetObjectActions.insertChart,
    onInsertPivotTable: openPivotTable,
    onOpenFillSeries: openFillSeries,
    onOpenInsertCells: openInsertCells,
    onOpenHyperlink: openHyperlink,
    onOpenNamedRangeManager: openNamedRangeManager,
    onOpenPasteSpecial: openPasteSpecial,
    onOpenRemoveDuplicates: openRemoveDuplicates,
    onOpenTextToColumns: openTextToColumns,
    onOpenCommandFinder: openCommandFinder,
    onPrint: openPrintPreview,
    onOpenSettings: openSettings,
    onReplace: openReplace,
    onToggleConditionalFormatPanel: toggleConditionalFormatPanel,
    onZoomChange: changeZoom,
    onSplitPaneChange: splitPane.applyPreference,
    splitPane: splitPane.preference,
    zoom,
  });
  const { commands } = commandRegistry;

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      const command = commands.find((candidate) => (
        matchesSpreadsheetCommandShortcut(candidate, event)
      ));
      if (!command?.enabled) return;
      const isCommandFinderShortcut = command.id === "command-finder";

      if (
        isCommandFinderShortcut
        && !createTableDialogOpen
        && !createPivotTableDialogOpen
        && !goToDialogOpen
        && !printPreviewOpen
        && !settingsOpen
        && !dataValidationDialogOpen
        && !deleteCellsDialogOpen
        && !fillSeriesDialogOpen
        && !insertCellsDialogOpen
        && !hyperlinkDialogOpen
        && !namedRangeManagerOpen
        && !pasteSpecialDialogOpen
        && !removeDuplicatesDialogOpen
        && !textToColumnsDialogOpen
      ) {
        event.preventDefault();
        command.run();
        return;
      }

      if (
        commandFinderOpen
        || createTableDialogOpen
        || createPivotTableDialogOpen
        || findDialogOpen
        || fillSeriesDialogOpen
        || insertCellsDialogOpen
        || hyperlinkDialogOpen
        || namedRangeManagerOpen
        || pasteSpecialDialogOpen
        || removeDuplicatesDialogOpen
        || textToColumnsDialogOpen
        || goToDialogOpen
        || printPreviewOpen
        || settingsOpen
        || dataValidationDialogOpen
        || deleteCellsDialogOpen
        || isEditableShortcutTarget(event.target)
      ) {
        return;
      }
      event.preventDefault();
      command.run();
    };

    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [
    commands,
    commandFinderOpen,
    createPivotTableDialogOpen,
    createTableDialogOpen,
    dataValidationDialogOpen,
    deleteCellsDialogOpen,
    findDialogOpen,
    fillSeriesDialogOpen,
    insertCellsDialogOpen,
    hyperlinkDialogOpen,
    namedRangeManagerOpen,
    pasteSpecialDialogOpen,
    removeDuplicatesDialogOpen,
    textToColumnsDialogOpen,
    goToDialogOpen,
    printPreviewOpen,
    settingsOpen,
  ]);

  return (
    <div className="msheet-app-shell flex flex-col h-screen bg-white">
      <WorkbookHeader />
      <AppMenuBar commands={commands} />
      <input
        ref={nativeWorkbook.fileInputRef}
        type="file"
        accept=".msheet,.xlsx,application/vnd.msheet+json,application/json,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        className="hidden"
        onChange={nativeWorkbook.handleFileInputChange}
        data-testid="native-workbook-file-input"
      />
      <input
        ref={delimitedText.fileInputRef}
        type="file"
        accept=".csv,.tsv,text/csv,text/tab-separated-values"
        className="hidden"
        onChange={delimitedText.handleFileInputChange}
        data-testid="delimited-text-file-input"
      />
      <Toolbar
        conditionalFormatPanelOpen={conditionalFormatPanelOpen}
        delimitedTextImportError={delimitedText.importError}
        registry={commandRegistry}
      />
      {showFormulaBar ? <FormulaBar /> : null}
      <div className="flex min-h-0 flex-1">
        <Grid
          formatPainterActive={commandRegistry.toolbar.historyClipboard.formatPainterActive}
          showHeadings={showHeadings}
          showFormulas={showFormulas}
          pageViewMode={worksheetViewMode}
          splitPane={splitPane.preference}
          splitPaneSheetId={splitPane.sheetId}
          onSplitPaneRatioChange={changeSplitPaneRatio}
          onOpenPasteSpecial={openPasteSpecial}
          onOpenRemoveDuplicates={openRemoveDuplicates}
          onOpenHyperlink={openHyperlink}
          zoom={zoom / 100}
          viewportRevision={showFormulaBar ? 1 : 0}
        />
        <InspectorRail
          collapsed={inspectorCollapsed}
          kind={inspectorKind}
          onCollapsedChange={setInspectorCollapsed}
        >
          <PivotTableFieldListPanel
            model={pivotTableFieldListModel}
            onCollapse={() => setInspectorCollapsed(true)}
          />
          <ChartEditorPanel
            model={chartEditorModel}
            onCollapse={() => setInspectorCollapsed(true)}
          />
          {conditionalFormatPanelOpen ? (
            <ConditionalFormatPanel
              onClose={closeConditionalFormatPanel}
              onCollapse={() => setInspectorCollapsed(true)}
            />
          ) : null}
        </InspectorRail>
      </div>
      <SheetTabs />
      <StatusBar
        zoom={zoom}
        onZoomChange={changeZoom}
      />
      {commandFinderOpen ? (
        <CommandFinder
          commands={commands}
          displayLanguage={commandRegistry.settings.displayLanguage}
          onExecute={id => commands.find(command => command.id === id && command.enabled)?.run()}
          open
          onClose={() => setCommandFinderOpen(false)}
        />
      ) : null}
      {goToDialogOpen ? (
        <GoToDialog onClose={() => setGoToDialogOpen(false)} />
      ) : null}
      {namedRangeManagerOpen ? (
        <NamedRangeManagerDialog onClose={() => setNamedRangeManagerOpen(false)} />
      ) : null}
      {findDialogOpen ? (
        <FindDialog initialMode={findDialogMode} onClose={() => setFindDialogOpen(false)} />
      ) : null}
      {fillSeriesDialogOpen ? (
        <FillSeriesDialog onClose={() => setFillSeriesDialogOpen(false)} />
      ) : null}
      {insertCellsDialogOpen ? (
        <CellShiftDialog mode="insert" onClose={() => setInsertCellsDialogOpen(false)} />
      ) : null}
      {hyperlinkDialogOpen ? (
        <HyperlinkDialog onClose={() => setHyperlinkDialogOpen(false)} />
      ) : null}
      {deleteCellsDialogOpen ? (
        <CellShiftDialog mode="delete" onClose={() => setDeleteCellsDialogOpen(false)} />
      ) : null}
      {pasteSpecialDialogOpen ? (
        <PasteSpecialDialog onClose={() => setPasteSpecialDialogOpen(false)} />
      ) : null}
      {removeDuplicatesDialogOpen ? (
        <RemoveDuplicatesDialog onClose={() => setRemoveDuplicatesDialogOpen(false)} />
      ) : null}
      {textToColumnsDialogOpen ? (
        <TextToColumnsDialog onClose={() => setTextToColumnsDialogOpen(false)} />
      ) : null}
      {createTableDialogOpen ? (
        <CreateTableDialog onClose={() => setCreateTableDialogOpen(false)} />
      ) : null}
      {dataValidationDialogOpen ? (
        <DataValidationDialog onClose={() => setDataValidationDialogOpen(false)} />
      ) : null}
      {createPivotTableDialogOpen ? (
        <CreatePivotTableDialog
          onClose={() => setCreatePivotTableDialogOpen(false)}
        />
      ) : null}
      {settingsOpen ? (
        <SettingsModal
          initialSettings={commandRegistry.settings.settings}
          initialDisplayLanguage={commandRegistry.settings.displayLanguage}
          onCancel={() => setSettingsOpen(false)}
          onSave={(nextSettings, nextDisplayLanguage) => {
            commandRegistry.settings.dispatchCommand(
              commandRegistry.settings.createSetSettingsCommand(nextSettings),
            );
            commandRegistry.settings.setDisplayLanguage(nextDisplayLanguage);
            setSettingsOpen(false);
          }}
        />
      ) : null}
      {printPreviewOpen ? (
        <PrintPreview onClose={() => setPrintPreviewOpen(false)} />
      ) : null}
      <DataValidationFeedback />
      <ToastViewport />
    </div>
  );
}
