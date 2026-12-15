import {useRef, useState, type ReactNode} from "react";
import {Badge} from "./Badge";
import {Button, IconButton, type ButtonVariant} from "./Button";
import {DataTable, DataTableCell, DataTableHead, DataTableHeaderCell, DataTableRow, type SortDirection} from "./DataTable";
import {Spinner} from "./Spinner";
import {Checkbox} from "./Checkbox";
import {Choice, ChoiceList} from "./ChoiceList";
import {Field} from "./Field";
import {InlineError} from "./InlineError";
import {DynamicMenuSubmenu, Menu, MenuGroup, MenuItem, MenuSeparator, MenuSubmenu} from "./Menu";
import {ModalDialog, type ModalDialogHandle} from "./ModalDialog";
import {Popover} from "./Popover";
import {PopoverMenu} from "./PopoverMenu";
import {NumberInput, Select, TextInput} from "./inputs";
import {RadioGroup} from "./RadioGroup";
import {ListBox} from "./ListBox";
import {SwatchGrid} from "./SwatchGrid";
import {PanelSection, PanelShell, PanelTabs} from "./PanelShell";
import {createLazySurface, LazySurfaceBoundary} from "./lazy-surface";
import {useCommitField} from "./use-commit-field";
import {CopyIcon} from "../icons";

// Dev-only page (`?kit` in `npm run dev`); main.tsx loads it behind import.meta.env.DEV, so production emits no chunk
// for it, and index.css excludes it from Tailwind scanning. Use only kit components and classes the scanned app already emits (this file is not scanned).

export type KitGalleryState = "default" | "focus" | "disabled" | "error";
export const kitGalleryStates: readonly KitGalleryState[] = ["default", "focus", "disabled", "error"];
const variants: readonly ButtonVariant[] = ["primary", "secondary", "danger", "danger-subtle", "ghost"];

function Row({state, children}: {state: KitGalleryState; children: ReactNode}) {
  return <section aria-label={state} data-testid={`kit-gallery-${state}`} className="flex flex-col gap-3 border-b border-border-strong p-4">
    <h2 className="text-control font-semibold text-fg">{state}</h2>
    <div className="flex flex-wrap items-start gap-4">{children}</div>
  </section>;
}

function StateRow({state}: {state: KitGalleryState}) {
  const [radio, setRadio] = useState<"left" | "right">("left");
  const disabled = state === "disabled", error = state === "error" ? "Enter a value" : undefined, focus = state === "focus";
  return <Row state={state}>
    {variants.map(variant => <Button key={variant} variant={variant} disabled={disabled}>{variant}</Button>)}
    <Button size="sm" disabled={disabled}>small</Button>
    <IconButton label="Copy" disabled={disabled}><CopyIcon /></IconButton>
    <span className="text-fg-secondary"><Spinner /></span>
    <Field label="Text" hint="Hint line" error={error}><TextInput autoFocus={focus} disabled={disabled} defaultValue="Sales" /></Field>
    <Field label="Number" error={error}><NumberInput disabled={disabled} defaultValue="1.5" /></Field>
    <Field label="Select" error={error}><Select disabled={disabled} defaultValue="b"><option value="a">Alpha</option><option value="b">Beta</option></Select></Field>
    <Checkbox label="Checkbox" disabled={disabled} defaultChecked />
    <RadioGroup legend="Radio group" value={radio} onChange={setRadio} disabled={disabled} error={error}
      options={[{value: "left", label: "Left", description: "An option with a one-line description"}, {value: "right", label: "Right"}]} />
    {error ? <InlineError>Inline error</InlineError> : null}
  </Row>;
}

type GalleryDialog = "form" | "confirmation" | "choices" | "picking";

function DialogDemo({kind, onClose}: {kind: GalleryDialog; onClose: () => void}) {
  const dialog = useRef<ModalDialogHandle>(null), [name, setName] = useState("Sales");
  if (kind === "confirmation") return <ModalDialog ref={dialog} title="Delete sheet?" dismissOnBackdrop onClose={onClose}
    footer={<><Button onClick={() => dialog.current?.close()}>Cancel</Button><Button variant="danger" onClick={() => dialog.current?.close()}>Delete sheet</Button></>}>
    <p className="my-3">Delete "Budget"? This can be undone.</p>
  </ModalDialog>;
  if (kind === "choices") return <ModalDialog ref={dialog} title="Open workbook" dismissOnBackdrop onClose={onClose}
    footer={<Button onClick={() => dialog.current?.close()}>Cancel</Button>}>
    <p className="mt-3">"Plan.xlsx" is already saved in this browser.</p>
    <ChoiceList className="mt-4">
      <Choice action={<Button variant="primary" onClick={() => dialog.current?.close()}>Open saved copy</Button>} description="Keep working on the saved copy." />
      <Choice action={<Button variant="danger-subtle" onClick={() => dialog.current?.close()}>Replace saved copy</Button>}
        description="Open the file and remove the saved copy." warning="Changes made to the saved copy will be lost." />
      <Choice action={<Button onClick={() => dialog.current?.close()}>Keep both</Button>} description="Open the file as a separate workbook." />
    </ChoiceList>
  </ModalDialog>;
  return <ModalDialog ref={dialog} title={kind === "picking" ? "Create table (picking)" : "Create table"} description="Applies to A1:F340"
    collapsed={kind === "picking"} onClose={onClose} onSubmit={() => dialog.current?.close()}
    footer={<><Button onClick={() => dialog.current?.close()}>Cancel</Button><Button type="submit" variant="primary">OK</Button></>}>
    <Field className="mt-4" label="Name" hint="Hint line"><TextInput value={name} onChange={event => setName(event.target.value)} /></Field>
    <Checkbox className="mt-3" label="My table has headers" defaultChecked />
  </ModalDialog>;
}

/** ModalDialog in its shapes: a form (no backdrop dismiss), a confirmation (backdrop dismisses), a choice list and picking. */
function Dialogs() {
  const [open, setOpen] = useState<GalleryDialog>();
  return <div data-testid="kit-dialog-demos" className="flex flex-col gap-3 p-4">
    <h2 className="text-control font-semibold text-fg">dialogs</h2>
    <div className="flex flex-wrap gap-2">
      <Button onClick={() => setOpen("form")}>Open form dialog</Button>
      <Button onClick={() => setOpen("confirmation")}>Open confirmation</Button>
      <Button onClick={() => setOpen("choices")}>Open choices dialog</Button>
      <Button onClick={() => setOpen("picking")}>Open picking dialog</Button>
    </div>
    {open ? <DialogDemo key={open} kind={open} onClose={() => setOpen(undefined)} /> : null}
  </div>;
}

/** Two workbooks of the same name, told apart by their secondary line; they arrive after a short load. */
const loadRecent = () => new Promise<readonly [string, string][]>(resolve => setTimeout(() => resolve([["Budget", "Mar 5, 2026, 2:30 PM"], ["Budget", "Jan 2, 2026, 9:05 AM"]]), 300));

/** Menu items in each state, a submenu, a submenu loaded when it opens, and a menu in an anchored Popover. */
function Menus() {
  const anchor = useRef<HTMLButtonElement>(null), [open, setOpen] = useState(false);
  const dialogAnchor = useRef<HTMLButtonElement>(null), [dialogOpen, setDialogOpen] = useState(false);
  const items = <>
    <MenuItem icon={<CopyIcon />} shortcut="Ctrl+C">Copy</MenuItem>
    <MenuItem role="menuitemradio" checked>Wrap</MenuItem>
    <MenuItem disabled>Unavailable</MenuItem>
    <MenuItem destructive>Delete sheet</MenuItem>
    <MenuSeparator />
    <MenuSubmenu label="Paste special" icon={<CopyIcon />} openOnHover><MenuItem>Values only</MenuItem><MenuItem>Formats only</MenuItem></MenuSubmenu>
    <DynamicMenuSubmenu label="Open recent" icon={null} openOnHover width={240} load={loadRecent}>{state => state.status === "ready"
      ? state.value.map(([name, saved]) => <MenuItem key={saved} icon={<CopyIcon />} title={name} description={saved} typeaheadLabel={name}>{name}</MenuItem>)
      : <MenuItem disabled>{state.status === "loading" ? "Loading…" : "Unavailable"}</MenuItem>}</DynamicMenuSubmenu>
  </>;
  return <div data-testid="kit-menu-demos" className="flex flex-col gap-3 p-4">
    <h2 className="text-control font-semibold text-fg">menus</h2>
    <div className="flex flex-wrap items-start gap-4">
      <Menu label="Menu items" className="w-60"><MenuGroup label="Clipboard">{items}</MenuGroup></Menu>
      <Button ref={anchor} aria-haspopup="menu" aria-expanded={open} onClick={() => setOpen(value => !value)}>Open popover menu</Button>
      <PopoverMenu open={open} anchorRef={anchor} onClose={() => setOpen(false)} label="Popover menu" popoverClassName="w-60">{items}</PopoverMenu>
      <Button ref={dialogAnchor} aria-haspopup="dialog" aria-expanded={dialogOpen} onClick={() => setDialogOpen(value => !value)}>Open popover dialog</Button>
      <Popover open={dialogOpen} anchorRef={dialogAnchor} onClose={() => setDialogOpen(false)} dialog label="Popover dialog" className="w-60">
        <div className="p-3"><Field label="Table name"><TextInput defaultValue="Table1" /></Field></div>
      </Popover>
    </div>
  </div>;
}

/** An inspector panel: header, captured target, tabs, a live commit field (Enter commits, Escape reverts) and a list. */
const swatches = ["#ffffff", "#d7e3fc", "#fce8e6", "#4285f4", "#ea4335", "#0f9d58", "#000000", "#fbbc04", "#7e57c2"];

function Panels() {
  const [tab, setTab] = useState<"setup" | "customize">("setup"), [title, setTitle] = useState("Sales by month"), [field, setField] = useState<string>("sales");
  const [swatch, setSwatch] = useState<string | undefined>("#4285f4");
  const [names, setNames] = useState<{value: readonly string[]; active?: string}>({value: ["east", "north"], active: "north"});
  const titleField = useCommitField({value: title, format: text => text, parse: text => text.trim() ? {ok: true, value: text} : {ok: false, error: "Enter a title"},
    commit: (text: string) => setTitle(text), failureMessage: "Could not apply"});
  return <div data-testid="kit-panel-demos" className="flex flex-col gap-3 p-4">
    <h2 className="text-control font-semibold text-fg">panels</h2>
    <div className="relative h-96 w-80">
      <PanelShell label="Chart" title="Chart" target="Chart 1 · Sheet1" onCollapse={() => {}} onClose={() => {}}
        tabs={<PanelTabs<"setup" | "customize"> active={tab} onChange={setTab} tabs={[{id: "setup", label: "Setup"}, {id: "customize", label: "Customize"}]} />}>
        <div className="flex flex-col gap-3 p-3">
          <Field label="Chart title" error={titleField.error}><TextInput {...titleField.inputProps} /></Field>
          <ListBox label="Fields" value={field} onChange={setField}
            options={[{value: "region", label: "Region"}, {value: "units", label: "Units", disabled: true}, {value: "sales", label: "Sales"}]} />
          <ListBox multiple label="Names (multi-select)" value={names.value} active={names.active} onChange={(value, active) => setNames({value, active})}
            options={[{value: "east", label: "East"}, {value: "west", label: "West"}, {value: "north", label: "North"}, {value: "table", label: "Table1", disabled: true}]} />
          <SwatchGrid colors={swatches} selected={swatch} onSelect={setSwatch} label={color => `Color ${color}`} none={{label: "No color"}} />
          <PanelSection title="Layout and style" collapsible defaultOpen><span className="text-control text-fg-muted">Section content</span></PanelSection>
          <PanelSection title="Group Sales" summary="0 to 30 by 10" collapsible><span>Hidden content</span></PanelSection>
        </div>
      </PanelShell>
    </div>
  </div>;
}

/** Lazily loaded slots while their module loads (it never does here) and after their load failed. */
const pendingSurface = createLazySurface<object>(() => new Promise(() => {}));
const failedSurface = createLazySurface<object>(() => Promise.reject(new Error("Gallery: load failed")));

function LazyPanels() {
  const [overlay, setOverlay] = useState<"modal" | "failed" | "fullscreen" | null>(null);
  return <div data-testid="kit-lazy-surface-demos" className="flex flex-col gap-3 p-4">
    <h2 className="text-control font-semibold text-fg">lazy surfaces</h2>
    <div className="flex flex-wrap gap-4">
      <div className="relative" style={{width: 320, height: 200}}><LazySurfaceBoundary kind="panel" title="Chart" onCollapse={() => {}} onClose={() => {}}><pendingSurface.Component /></LazySurfaceBoundary></div>
      <div className="relative" style={{width: 320, height: 200}}><LazySurfaceBoundary kind="panel" title="Chart" onCollapse={() => {}} onClose={() => {}}><failedSurface.Component /></LazySurfaceBoundary></div>
    </div>
    {/* Modal and full-screen slots cover the page and swallow input until Cancel or Escape. */}
    <div className="flex flex-wrap gap-2">
      <Button onClick={() => setOverlay("modal")}>Modal loading</Button>
      <Button onClick={() => setOverlay("failed")}>Modal failed</Button>
      <Button onClick={() => setOverlay("fullscreen")}>Full-screen loading</Button>
    </div>
    {overlay === "modal" ? <LazySurfaceBoundary kind="modal" title="Settings" onClose={() => setOverlay(null)}><pendingSurface.Component /></LazySurfaceBoundary> : null}
    {overlay === "failed" ? <LazySurfaceBoundary kind="modal" title="Settings" onClose={() => setOverlay(null)}><failedSurface.Component /></LazySurfaceBoundary> : null}
    {overlay === "fullscreen" ? <LazySurfaceBoundary kind="fullscreen" title="Print preview" onClose={() => setOverlay(null)}><pendingSurface.Component /></LazySurfaceBoundary> : null}
  </div>;
}

/** A sortable DataTable with badges; its body scrolls under the header once it holds more rows than fit. */
const tableRows = [{name: "Budget", kind: "Excel file", size: "12.3 kB", current: true}, {name: "Plan", kind: "msheet file", size: "1.5 MB", current: false},
  {name: "Scratch", kind: "Created here", size: "—", current: false}];

function Tables() {
  const [direction, setDirection] = useState<SortDirection>("ascending");
  const rows = [...tableRows].sort((a, b) => (direction === "ascending" ? 1 : -1) * a.name.localeCompare(b.name));
  return <div data-testid="kit-table-demos" className="flex flex-col gap-3 p-4">
    <h2 className="text-control font-semibold text-fg">tables</h2>
    <DataTable label="Workbooks" className="max-h-80 w-full max-w-md">
      <DataTableHead>
        <DataTableHeaderCell sort={direction} onSort={() => setDirection(value => value === "ascending" ? "descending" : "ascending")}>Name</DataTableHeaderCell>
        <DataTableHeaderCell>Source</DataTableHeaderCell>
        <DataTableHeaderCell numeric>Size</DataTableHeaderCell>
        <DataTableHeaderCell hideLabel>Actions</DataTableHeaderCell>
      </DataTableHead>
      <tbody>{rows.map(row => <DataTableRow key={row.name} tabIndex={0}>
        <DataTableCell><span className="flex items-center gap-2">{row.name}{row.current ? <Badge tone="accent">Current</Badge> : null}</span></DataTableCell>
        <DataTableCell><Badge>{row.kind}</Badge></DataTableCell>
        <DataTableCell numeric>{row.size}</DataTableCell>
        <DataTableCell><Button size="sm">Open</Button></DataTableCell>
      </DataTableRow>)}</tbody>
    </DataTable>
  </div>;
}

/** Every kit component in default, focus, disabled and error states, for review screenshots. */
export function KitGallery() {
  return <main aria-label="Kit gallery" className="h-full overflow-auto bg-surface text-fg">
    <h1 className="p-4 text-control font-semibold">Kit gallery</h1>
    {kitGalleryStates.map(state => <StateRow key={state} state={state} />)}
    <Dialogs />
    <Menus />
    <Tables />
    {/* The panel demo's body overflows its frame downward: the lazy slots go first so it covers nothing. */}
    <LazyPanels />
    <Panels />
  </main>;
}
