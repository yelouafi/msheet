import { Toolbar } from "./Toolbar";
import { FormulaBar } from "./FormulaBar";
import { Grid } from "./Grid";
import { SheetTabs } from "./SheetTabs";
import { ConditionalFormatPanel } from "./ConditionalFormatPanel";
import { CreateTableDialog } from "./CreateTableDialog";
import { GoToDialog } from "./GoToDialog";
import { useEffect, useState } from "react";

function isEditableShortcutTarget(target: EventTarget | null): boolean {
  return target instanceof HTMLElement
    && Boolean(target.closest("input, textarea, select, [contenteditable='true']"));
}

export function Spreadsheet() {
  const [conditionalFormatPanelOpen, setConditionalFormatPanelOpen] = useState(false);
  const [createTableDialogOpen, setCreateTableDialogOpen] = useState(false);
  const [goToDialogOpen, setGoToDialogOpen] = useState(false);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (
        createTableDialogOpen
        || goToDialogOpen
        || isEditableShortcutTarget(event.target)
      ) {
        return;
      }

      const key = event.key.toLowerCase();
      const isCreateTableShortcut =
        key === "t" && (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey;
      const isGoToShortcut =
        (event.key === "F5" && !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey)
        || (key === "g" && (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey);
      if (isCreateTableShortcut) {
        event.preventDefault();
        setCreateTableDialogOpen(true);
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
  }, [createTableDialogOpen, goToDialogOpen]);

  return (
    <div className="flex flex-col h-screen bg-white">
      <Toolbar
        conditionalFormatPanelOpen={conditionalFormatPanelOpen}
        onCreateTable={() => setCreateTableDialogOpen(true)}
        onToggleConditionalFormatPanel={() => setConditionalFormatPanelOpen((open) => !open)}
      />
      <FormulaBar />
      <div className="flex min-h-0 flex-1">
        <Grid />
        {conditionalFormatPanelOpen ? (
          <ConditionalFormatPanel onClose={() => setConditionalFormatPanelOpen(false)} />
        ) : null}
      </div>
      <SheetTabs />
      {goToDialogOpen ? (
        <GoToDialog onClose={() => setGoToDialogOpen(false)} />
      ) : null}
      {createTableDialogOpen ? (
        <CreateTableDialog onClose={() => setCreateTableDialogOpen(false)} />
      ) : null}
    </div>
  );
}
