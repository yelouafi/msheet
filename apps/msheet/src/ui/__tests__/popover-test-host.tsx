import {useRef, useState, useSyncExternalStore, type ComponentProps, type ReactNode, type RefObject} from "react";
import {WorkbookPasteSpecialDialog} from "../WorkbookPasteSpecialControls";
import {WorkbookCreateTableDialog} from "../WorkbookCreateTableControls";
import {getWorkbookCreateTableReadModel, getWorkbookPasteSpecialReadModel} from "../spreadsheet-ui-session";

/**
 * Test host for a controlled command popover (the workspace opens these from menu commands): a trigger button,
 * `${testId}-trigger`, toggles it and is its anchor.
 */
export function TriggeredPopover({testId, label, children}: {
  testId: string; label: string;
  children: (props: {open: boolean; anchorRef: RefObject<HTMLElement | null>; onClose(): void}) => ReactNode;
}) {
  const anchorRef = useRef<HTMLButtonElement>(null), [open, setOpen] = useState(false);
  return <>
    <button ref={anchorRef} type="button" data-testid={`${testId}-trigger`} aria-expanded={open} onClick={() => setOpen(value => !value)}>{label}</button>
    {children({open, anchorRef, onClose: () => setOpen(false)})}
  </>;
}

/** Test host for the Paste special dialog: `workbook-paste-special-open` stands in for Edit > Paste special > More paste options. */
export function PasteSpecialLauncher(props: Omit<ComponentProps<typeof WorkbookPasteSpecialDialog>, "onClose">) {
  const snapshot = useSyncExternalStore(props.session.subscribe, props.session.snapshot), [open, setOpen] = useState(false);
  return <>
    <button type="button" data-testid="workbook-paste-special-open" disabled={!getWorkbookPasteSpecialReadModel(snapshot).enabled} onClick={() => setOpen(true)}>Paste special</button>
    {open ? <WorkbookPasteSpecialDialog {...props} onClose={() => setOpen(false)} /> : null}
  </>;
}

/** Test host for the Create table dialog: the "Create table" button stands in for Insert > Table (create-table). */
export function CreateTableLauncher(props: Omit<ComponentProps<typeof WorkbookCreateTableDialog>, "onClose">) {
  const snapshot = useSyncExternalStore(props.session.subscribe, props.session.snapshot), [open, setOpen] = useState(false);
  return <>
    <button type="button" disabled={!getWorkbookCreateTableReadModel(snapshot).enabled} onClick={() => setOpen(true)}>Create table</button>
    {open ? <WorkbookCreateTableDialog {...props} onClose={() => setOpen(false)} /> : null}
  </>;
}
