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

type FindDialogMode = "find" | "replace";

function isEditableShortcutTarget(target: EventTarget | null): boolean {
  return target instanceof HTMLElement
    && Boolean(target.closest("input, textarea, select, [contenteditable='true']"));
}

export function Spreadsheet() {
  const [conditionalFormatPanelOpen, setConditionalFormatPanelOpen] = useState(false);
  const [createPivotTableDialogOpen, setCreatePivotTableDialogOpen] = useState(false);
  const [createTableDialogOpen, setCreateTableDialogOpen] = useState(false);
  const [findDialogOpen, setFindDialogOpen] = useState(false);
  const [findDialogMode, setFindDialogMode] = useState<FindDialogMode>("find");
  const [goToDialogOpen, setGoToDialogOpen] = useState(false);
  const [commandFinderOpen, setCommandFinderOpen] = useState(false);
  const [inspectorCollapsed, setInspectorCollapsed] = useState(false);
  const [zoom, setZoom] = useState(100);
  const returnFocusToGrid = useGridFocusReturn();
  const sheetObjectActions = useSheetObjectActions();
  const pivotTableFieldListModel = usePivotTableFieldListModel();
  const chartEditorModel = useChartEditorModel();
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

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      const key = event.key.toLowerCase();
      const isCommandFinderShortcut = event.key === "/"
        && event.altKey
        && !event.ctrlKey
        && !event.metaKey
        && !event.shiftKey;

      if (
        isCommandFinderShortcut
        && !createTableDialogOpen
        && !createPivotTableDialogOpen
        && !goToDialogOpen
      ) {
        event.preventDefault();
        setCommandFinderOpen(true);
        return;
      }

      if (
        commandFinderOpen
        || createTableDialogOpen
        || createPivotTableDialogOpen
        || goToDialogOpen
        || isEditableShortcutTarget(event.target)
      ) {
        return;
      }

      const isCreateTableShortcut =
        key === "t" && (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey;
      const isFindShortcut =
        key === "f" && (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey;
      const isReplaceShortcut =
        key === "h" && (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey;
      const isGoToShortcut =
        (event.key === "F5" && !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey)
        || (key === "g" && (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey);
      if (isCreateTableShortcut) {
        event.preventDefault();
        setCreateTableDialogOpen(true);
        return;
      }

      if (isFindShortcut) {
        event.preventDefault();
        setFindDialogMode("find");
        setFindDialogOpen(true);
        return;
      }

      if (isReplaceShortcut) {
        event.preventDefault();
        setFindDialogMode("replace");
        setFindDialogOpen(true);
        return;
      }

      if (!isGoToShortcut) return;

      event.preventDefault();
      setGoToDialogOpen(true);
    };

    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [
    commandFinderOpen,
    createPivotTableDialogOpen,
    createTableDialogOpen,
    findDialogOpen,
    goToDialogOpen,
  ]);

  return (
    <div className="flex flex-col h-screen bg-white">
      <WorkbookHeader />
      <Toolbar
        conditionalFormatPanelOpen={conditionalFormatPanelOpen}
        onCreateTable={() => setCreateTableDialogOpen(true)}
        onFind={() => {
          setFindDialogMode("find");
          setFindDialogOpen(true);
        }}
        onInsertChart={sheetObjectActions.insertChart}
        onInsertPivotTable={() => setCreatePivotTableDialogOpen(true)}
        onOpenCommandFinder={() => setCommandFinderOpen(true)}
        onToggleConditionalFormatPanel={toggleConditionalFormatPanel}
      />
      <FormulaBar />
      <div className="flex min-h-0 flex-1">
        <Grid zoom={zoom / 100} />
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
        onZoomChange={(nextZoom) => setZoom(clampSpreadsheetZoom(nextZoom))}
      />
      {commandFinderOpen ? (
        <CommandFinder
          open
          conditionalFormatPanelOpen={conditionalFormatPanelOpen}
          zoom={zoom}
          onClose={() => setCommandFinderOpen(false)}
          onCreateTable={() => setCreateTableDialogOpen(true)}
          onFind={() => {
            setFindDialogMode("find");
            setFindDialogOpen(true);
          }}
          onReplace={() => {
            setFindDialogMode("replace");
            setFindDialogOpen(true);
          }}
          onGoTo={() => setGoToDialogOpen(true)}
          onInsertChart={sheetObjectActions.insertChart}
          onInsertPivotTable={() => setCreatePivotTableDialogOpen(true)}
          onToggleConditionalFormatPanel={toggleConditionalFormatPanel}
          onZoomChange={(nextZoom) => setZoom(clampSpreadsheetZoom(nextZoom))}
        />
      ) : null}
      {goToDialogOpen ? (
        <GoToDialog onClose={() => setGoToDialogOpen(false)} />
      ) : null}
      {findDialogOpen ? (
        <FindDialog initialMode={findDialogMode} onClose={() => setFindDialogOpen(false)} />
      ) : null}
      {createTableDialogOpen ? (
        <CreateTableDialog onClose={() => setCreateTableDialogOpen(false)} />
      ) : null}
      {createPivotTableDialogOpen ? (
        <CreatePivotTableDialog
          onClose={() => setCreatePivotTableDialogOpen(false)}
        />
      ) : null}
      <ToastViewport />
    </div>
  );
}
