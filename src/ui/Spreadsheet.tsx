import { Toolbar } from "./Toolbar";
import { FormulaBar } from "./FormulaBar";
import { Grid } from "./Grid";
import { SheetTabs } from "./SheetTabs";
import { ConditionalFormatPanel } from "./ConditionalFormatPanel";
import { useState } from "react";

export function Spreadsheet() {
  const [conditionalFormatPanelOpen, setConditionalFormatPanelOpen] = useState(false);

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
    </div>
  );
}
