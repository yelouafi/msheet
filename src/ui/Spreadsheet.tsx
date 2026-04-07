import { Toolbar } from "./Toolbar";
import { FormulaBar } from "./FormulaBar";
import { Grid } from "./Grid";
import { SheetTabs } from "./SheetTabs";

export function Spreadsheet() {
  return (
    <div className="flex flex-col h-screen bg-white">
      <Toolbar />
      <FormulaBar />
      <Grid />
      <SheetTabs />
    </div>
  );
}
