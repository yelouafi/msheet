import { Toolbar } from "./Toolbar";
import { FormulaBar } from "./FormulaBar";
import { Grid } from "./Grid";
import { SheetTabs } from "./SheetTabs";
import { ConditionalFormatPanel } from "./ConditionalFormatPanel";
import { GoToDialog } from "./GoToDialog";
import { useEffect, useState } from "react";

function isEditableShortcutTarget(target: EventTarget | null): boolean {
  return target instanceof HTMLElement
    && Boolean(target.closest("input, textarea, select, [contenteditable='true']"));
}

export function Spreadsheet() {
  const [conditionalFormatPanelOpen, setConditionalFormatPanelOpen] = useState(false);
  const [goToDialogOpen, setGoToDialogOpen] = useState(false);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (goToDialogOpen || isEditableShortcutTarget(event.target)) return;

      const key = event.key.toLowerCase();
      const isGoToShortcut =
        (event.key === "F5" && !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey)
        || (key === "g" && (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey);
      if (!isGoToShortcut) return;

      event.preventDefault();
      setGoToDialogOpen(true);
    };

    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [goToDialogOpen]);

  return (
    <div className="flex flex-col h-screen bg-white">
      <Toolbar
        conditionalFormatPanelOpen={conditionalFormatPanelOpen}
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
    </div>
  );
}
