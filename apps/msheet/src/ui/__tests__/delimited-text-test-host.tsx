import {useWorkbookDelimitedTextControls, WorkbookDelimitedTextControlsView} from "../WorkbookDelimitedTextControls";
import {WorkbookMessageArea} from "../WorkbookMessageArea";
import type {WorkbookSession} from "../spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "../display-language";

/**
 * Test host for the CSV/TSV import and export controls outside the workspace: the File menu entries are stand-in
 * buttons running the same commands (`delimited-text-menu-button` reflects their shared availability).
 */
export function WorkbookDelimitedTextControls({session, displayLanguage}: {session: WorkbookSession; displayLanguage?: DisplayLanguageSetting}) {
  const controls = useWorkbookDelimitedTextControls(session, displayLanguage);
  const run = (id: string) => controls.commands.find(command => command.id === id && command.enabled)?.run();
  return <>
    <button type="button" data-testid="delimited-text-menu-button" disabled={controls.disabled}>File</button>
    <button type="button" data-testid="delimited-text-export-csv" disabled={controls.disabled} onClick={() => run("file-export-csv")}>Export CSV</button>
    <button type="button" data-testid="delimited-text-export-tsv" disabled={controls.disabled} onClick={() => run("file-export-tsv")}>Export TSV</button>
    <WorkbookDelimitedTextControlsView controls={controls} displayLanguage={displayLanguage} />
    <WorkbookMessageArea items={controls.notice ? [controls.notice] : []} displayLanguage={displayLanguage} />
  </>;
}
