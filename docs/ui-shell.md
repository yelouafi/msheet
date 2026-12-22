# UI shell policy

How msheet's chrome is organized: which surface a task gets, how changes apply,
how dialogs stay compact, and which shared building blocks every surface uses.
Read this before adding or reshaping a toolbar control, menu entry, dialog or
inspector panel. Ownership rules from `/CLAUDE.md` still apply: spreadsheet
meaning, availability and **inferred defaults** come from session read models;
React owns visibility, focus and transient drafts.

## Owner decisions (2026-10-21)

- Look and feel stays as now: light, Sheets-like density. No ribbon.
- One accent color: **blue**. Green, and any second primary color, are removed.
- Settings stays a modal.
- Dialogs and settings are compact and practical. Prefer Excel's smart
  decisions (especially PivotTables) to verbose, literal command forms.
- Create PivotTable starts from a recommended layout, with an "Empty" option.
- An uncommitted panel field is committed if valid when its panel switches or
  closes (Sheets behavior).
- Data validation moves to the inspector as a Draft + Save panel.
- Icons stay on Tabler, with custom glyphs drawn to Tabler's grid.
- Range fields in creation modals pick from the grid by collapsing the modal to
  a strip, like Excel.

## Owner decision (2026-12-20): compact top chrome

In a browser the top chrome took too much height. The identity header and the
menu bar merge into one title and menu row, and View > Menus hides that row
(Google Sheets' "Hide menus", Ctrl+Shift+F / Cmd+Shift+F). No ribbon; the
toolbar is unchanged.

## Shell layout

Top to bottom, fixed: title and menu row (hideable) → one toolbar row → formula
bar → grid with the inspector rail on the right → sheet tabs → status bar. The message area floats over the grid's top edge, centered
and at most about 640px wide, like Sheets' notices (owner 2026-10-23): it never
pushes or resizes the grid, takes pointer events only on its own box and never
takes focus when it appears. It may cover the top rows or the cell editor while
shown; every notice can be dismissed.

- The title and menu row holds, left to right: the logo, the workbook name
  (rename in place; a rename error shows below the row, which grows while it
  does), the menu bar, the save state and Hide menus (a chevron). As the row
  narrows, the save state truncates to about 80px first, then the workbook name
  to about 96px. Categories then move rightmost first (Data first, File last)
  into the More menus icon at the end of the same menu bar. More menus lists
  them in menu bar order as submenus. The visible set stays fixed while a menu
  is open and updates on close. At the narrowest widths the name and save
  state can shrink further so the triggers fit on one line.
- View > Menus (also the command finder, the Hide menus chevron and
  Ctrl+Shift+F / Cmd+Shift+F, reserved for it) hides the whole row; the toolbar
  becomes the top row, with a Show menus chevron at its right edge after Find
  and the command finder. Hiding commits a workbook-name draft first, as Save
  does; a rejected name keeps the row with its error. Toggling returns focus to
  the grid. The choice is an app UI preference (default shown), never part of a
  workbook, and is unavailable while a cell is being edited, like the formula
  bar toggle.
- Save state ("Saved in this browser", save failures) lives in the title and
  menu row, not on its own row. The row offers Retry save only while the save
  failure banner (which carries Retry) waits behind another notice. With the
  menus hidden the banner alone carries Retry, and a failed save or a linked
  file that is behind shows a warning icon next to Show menus (its tooltip is
  the save state; clicking it shows the menus). Nothing shows there in other
  states.
- A command popover opened from the menu or finder anchors to its toolbar
  control when visible, then falls back to the first visible control in this
  order: its category trigger, More menus, Show menus, the command finder.
- Banners share one message area. Priority: command confirmation (Save; shown at once, on top, until it times out) > save failure > errors > validation
  feedback > file warnings > information. A save failure stays visible until a
  retry succeeds (`/CLAUDE.md`). The area collapses when empty; no feature adds
  its own row.
- The command finder (Alt+/) can reach every command; the menu bar can reach
  every command except grid-only gestures.

## Toolbar

- One row of frequent formatting and editing controls. No ribbon, no second row,
  no contextual toolbars: object-specific editing (chart, pivot, slicer, table
  design) happens in the inspector.
- The overflow ("More tools") contains only toolbar groups that collapsed at the
  current width, in the same order. It is never a home for commands that have no
  toolbar slot; those live in menus and the command finder.
- Order, left to right: history and clipboard, number format and font, text and
  cell style, alignment and wrap, the Insert group, then Σ (AutoSum). Find
  (magnifier) and the command finder (its own icon) sit at the right edge and
  never collapse.
- The Insert group holds Insert link, Insert chart and the filter toggle (Create
  filter / Clear filter, pressed while the sheet has a filter), as in Sheets
  (owner 2026-10-26). Each button runs the same command as its menu item.
- Groups collapse one at a time from the measured free width (lower-priority
  groups first, rightmost first), only as far as needed for the rest to fit.
  Collapse order: the number format shortcuts ($ % and decimals), then the
  Insert group, then the core formatting groups (Σ, alignment, color and
  borders, underline and strikethrough, font size steps and family,
  clipboard). Only when the row still does not fit (narrow windows) do Bold
  and Italic, the font size box and the number format box follow, in that
  order. Undo and redo, Find and the command finder never collapse. Every
  separator belongs to the group after it, so a collapsed group leaves none
  doubled or dangling. 360px is the narrowest window the row supports without
  overlap.
- Menu and command finder labels end with "…" when the command needs more input
  before anything happens (Excel's rule): dialogs, file pickers, the Find card,
  print preview, and panels that create nothing until edited. Popovers and
  submenus whose items apply on click get none, nor does a command that acts
  immediately (Insert chart).
- File, print, protection, named ranges, fill and similar commands are menu
  commands, not toolbar buttons.

## Which surface a task gets

| Surface | Use for | Apply semantics |
| --- | --- | --- |
| Inspector panel (right rail, one at a time) | Editing durable objects or rule sets while looking at the grid: conditional formatting, data validation, named ranges, charts, PivotTables, slicers, table design | Live, or Draft + Save (below) |
| Modal dialog | One-shot parameterized operations with a single commit: insert/delete cells, paste special, text to columns, remove duplicates, fill series, create table, create PivotTable, protection, settings, confirmations; also the workbook library, version history and Save as | Draft, then OK/Cancel; nothing changes before OK |
| Floating, non-blocking card | Tasks done while still working the grid: Find/Replace, Go To | Acts immediately |
| Full-screen view | Print preview | Own lifecycle |
| Popover/menu | Pickers and short choices anchored to a control or cell: color, borders, filters, context menu | Selecting an item applies it |

Rules:
- An editing task that needs reference picking in the grid is a panel. A
  creation modal may have range fields: while picking, the modal collapses to
  a strip showing only that field so the grid is usable (Excel's collapse
  button); Enter commits the pick and Escape cancels it, and both restore the
  full modal with its draft intact. This is the only non-blocking modal state.
- Only one modal is open at a time, and a control inside a panel never opens a
  modal. Item settings inside a panel (e.g. PivotTable value field settings)
  open inline or as an anchored popover; destructive confirmations inside a
  panel are inline, not modals.
- Creating an object may use a short modal; editing it afterwards uses its
  panel (create PivotTable → pivot panel).
- A panel edits a **captured target**: an object identity (chart, pivot, slicer,
  rule) or an "Applies to" range shown in the panel. Changing the grid
  selection never silently retargets or re-applies a panel's edit.
- The inspector may switch automatically from the selection (selecting a chart
  shows the chart panel), but never replaces a panel holding an uncommitted
  draft.

## Apply semantics

**Live panels** (chart, pivot, slicer, table design):
- Each committed change dispatches one command and one undo step; undo restores
  the exact prior version. No panel-level Apply or Cancel.
- Text fields commit on Enter or blur. Escape reverts the field's draft.
- Session decides no-ops: committing an unchanged value adds no history entry.
  The UI does not compare values to decide this.
- An invalid value keeps the draft, shows the error inline and dispatches
  nothing.
- When a panel switches, closes or loses its target with a dirty field, the
  field is committed first if valid (against the captured target and the
  revision it was edited on); otherwise the switch is blocked and the error is
  shown. Nothing commits on unmount.
- Continuous controls (color drag, sliders, steppers held down) commit once on
  release: one history entry per gesture.
- With focus in a panel control that has no uncommitted draft, Ctrl+Z / Ctrl+Y
  run workbook undo/redo, as in the grid.

**Draft + Save panels** (conditional-format rule editing, data validation, named
ranges): used when intermediate states are invalid. The draft lives in the
panel; Save dispatches one command; the panel shows its captured "Applies to"
range or the identity of the rule or name being edited.

**Dialogs** keep a draft and commit once on OK. Cancel and Escape discard it.
Backdrop clicks close only confirmations and read-only dialogs.

After a commit whose result is not visible (remove duplicates, text to columns
into another sheet, Go To Special), report the outcome in one line ("12
duplicates removed, 340 rows remain").

## Compact dialogs: infer, don't ask

Every dialog opens with the answer already filled in from context, so the common
case is a single OK. Inference is spreadsheet meaning, computed in session read
models (format logic such as delimiter sniffing lives with the standalone
delimited-text parser); never in React.

1. **Infer from context.** Source range from the table or current region around
   the selection; headers from the data; delimiters by sniffing content; series
   steps from the selected cells; field placement from data types. Each
   inference is deterministic and bounded (a fixed sample of rows).
2. **Skip the dialog when the answer is unambiguous.** The read model answers
   `direct(command)` or `choose(options)`; the direct path dispatches the same
   command with the same undo granularity as choosing in the dialog. Example:
   insert/delete cells with whole rows or columns selected.
3. **One screen, live preview.** No wizards. Show the effect (preview grid,
   target range, sample formatted value) instead of explaining it in prose.
4. **Progressive disclosure.** Show the few fields most users change. Put the
   rest under one "More options" disclosure. No explanatory paragraphs; one
   helper line at most.
5. **Pickers over text.** Ranges use the reference selector, formats use the
   format picker, locale-derived values (currency, separators) use pickers with
   an override. One control per value: never a picker and a raw text field for
   the same setting.
6. **Remember choices only where Excel does** (probe first, see
   [excel-probing.md](excel-probing.md)). Remembered choices are app session
   memory and are never persisted.
7. **Show what will be affected.** A dialog that acts on a range names it
   ("Applies to A1:F340") and lets the user change it.

## Excel decisions worth copying

PivotTables first, because that is where the gap is largest:
- Create PivotTable detects the source (table or current region), shows field
  and row counts, and defaults to a new sheet with the recommended layout:
  - exclude ID-like fields (distinct values in at least 90% of sampled rows);
  - Rows: up to two remaining text fields, fewest distinct values first, each
    with at most min(50, rows / 2) distinct values;
  - Values: the first numeric, non-ID-like field, summarized by Sum;
  - no automatic date grouping;
  - "Empty" creates a pivot with no fields.
- Field list: a checkbox per field places it by type (numbers → Values as Sum,
  text and dates → Rows); drag between a 2×2 grid of Filters, Columns, Rows and
  Values. Value field settings (summarize by, show values as, number format)
  open from the field chip. Layout changes recompute live (no "defer layout
  update" unless measurement shows a need).
- Filters are edited in one place (the grid field menu); the panel links to it
  instead of duplicating it.

Elsewhere:
- Create Table and Remove Duplicates detect headers and offer to expand a
  selection that is narrower than its region.
- Text import and Text to Columns sniff the delimiter (comma, semicolon, tab,
  pipe) and preview the result; the user can still override it.
- Fill Series infers what it can from the selected cells; the exact Excel
  defaults (step, type, date unit) are probed before implementing.
- Data validation defaults to "any value" and offers a list source from a nearby
  column.

## Design system

Styling comes from one token set, defined once as Tailwind v4 `@theme`
variables in `apps/msheet/src/index.css`. Feature code uses semantic tokens,
never raw palette classes (`gray-300`, `blue-600`), hex colors or arbitrary
values for color, type size, radius, shadow or z-index. The initial values are
today's dominant ones, so adopting tokens changes nothing visible.

- **Color** (semantic names, so a dark theme stays possible later): surface,
  surface-muted, surface-hover, border, border-strong, text, text-muted,
  text-subtle, accent (blue), accent-hover, accent-subtle, danger, warning,
  success, focus ring.
- **Type**: a small scale (about four sizes for chrome plus one title size)
  instead of the current thirteen.
- **Radius**: control, popover/card and dialog; **shadow**: popover and dialog.
- **Control heights**: compact, default and large, shared by inputs, selects and
  buttons so rows align.
- **Layers**: one z-index scale: grid overlays < inspector rail < floating
  cards < modal < command finder < toasts. Popovers and menus layer above the
  surface that opened them (a picker inside a modal is above the modal).
- Spacing uses Tailwind's default 4px scale.

## Reusable building blocks

Every recurring behavior has exactly one implementation. A feature composes
building blocks; when one is missing, it is added to the right layer below,
with its own tests, before the feature uses it. Feature code never restyles a
primitive: `className` on a primitive is limited to layout (margin, width,
grid placement).

**Kit** (`apps/msheet/src/ui/kit/`): presentational, no session imports, styled
only with tokens.
- Button (primary, secondary, danger, ghost), IconButton with tooltip, Tooltip.
- Field (label, hint, error wired with `aria-describedby`), TextInput,
  NumberInput, Select, Checkbox, RadioGroup (an option may carry a one-line
  `description`, read with it), SegmentedControl, InlineError.
- ListBox (selectable list with keyboard and listbox semantics), EmptyState,
  Section header, Badge (a short status or kind label).
- DataTable (head, rows, cells; numeric cells right-aligned) whose header cells
  may sort: a sortable header is a button showing the direction and setting
  `aria-sort`.
- ChoiceList/Choice: the alternative actions of a decision dialog, each with
  its consequence (and an optional warning) wired to it; Cancel stays in the
  footer.
- DropOverlay: the full-window "drop to open" target while files are dragged
  over the page; it never takes focus or pointer events.
- Spinner (indeterminate activity, still under reduced motion) and Scrim (the
  dimming layer over a locked workspace, e.g. while a file opens).
- Lazy surfaces (`kit/lazy-surface.tsx`): `createLazySurface(load)` wraps a
  rarely used surface's dynamic import; once loaded it renders synchronously,
  like an eager import, so focus and opener capture do not change.
  `LazySurfaceBoundary` is its slot: while the module loads, a panel shows its
  frame (header with Collapse and Close) with a Spinner and a status line. A
  modal or full-screen view swallows keys, paste, cut and drops in the window's
  capture phase from the first moment, so nothing reaches the grid or a
  workspace shortcut, and holds the pointer with a transparent layer; after
  150 ms it shows a loading card (a modal) or the view's own frame titled like
  the view (full-screen), each with the status line and Cancel (Esc), the one
  control that takes input. Escape and Cancel run the surface's own close
  action. None of it takes focus, so the surface still finds its opener when it
  mounts. After a failed load a panel shows the error with a centred Retry (its
  header keeps Close); a modal or full-screen view shows a small dialog,
  "Couldn't open {name}", with Close and Retry (Close returns focus like the
  surface would). After Retry focus moves to the loading line, then into the
  surface once it mounts. Retry, like the next open, loads again; the loader is
  told how many loads failed, because WebKit never fetches a module URL whose
  load failed
  again, even after a reload. Give each surface its own boundary inside its
  rail or modal slot, keyed by its target. The workspace registers its rarely
  used surfaces (dialogs, print preview and the inspector panels) in
  `workspace-surfaces.ts` (one shared chunk, preloaded when the
  browser is idle after the grid is usable; after a failure the production
  build imports the chunk under a new query string). `npm run
  check:bundle-size` fails if their modules ship before the grid is usable or
  the chunk depends on a chunk that does not.
- ModalDialog (backdrop, focus scope, Escape, footer actions, the backdrop rule
  above), Popover, Menu, PanelShell (header, close, sections, captured-target
  line), SwatchGrid.
- Menu submenus: each menu level keeps at most one submenu open. Hovering a
  hover-opening submenu trigger opens it at once when none of that level is
  open; while one is open, hovering another trigger or item switches or closes
  it only after `SUBMENU_HOVER_DELAY_MS` (250 ms), so the pointer can cross
  siblings on its way to the open submenu. The pending change is cancelled when
  the pointer enters the open submenu or returns to its trigger; a later hover
  replaces it. Keys, focus moves and clicks act at once and cancel it. If the
  delayed change closes the submenu holding focus, focus moves to the hovered
  item, or to that submenu's trigger when the item cannot take focus. Removing
  the open submenu's trigger resets the level. No geometric safe triangle.
- MenuItem `description`: a secondary line under the label (truncated, part of
  the accessible name). DynamicMenuSubmenu loads its items each time it opens
  and renders loading, ready (or empty) and failed states as disabled status
  rows; a stale load never replaces a newer one, and only the current load
  reports a failure. ArrowRight while loading focuses the submenu, then its
  first item once the items arrive. In the app menu schema a submenu with a
  `source` gets its items from the host's source of that name (items, enabled
  state, empty and failed labels); opening the menu that holds it starts the
  first load.

**Behavior hooks** (`apps/msheet/src/ui/kit/` or next to it): DOM, focus and
draft mechanics only.
- `useFocusScope({mode: "modal" | "popover"})`, `useDismissibleLayer`,
  `useMenu` (roving focus, aria wiring).
- `useCommitField` (Enter commits, Escape reverts, blur commits; the apply
  rules above), `useOwnedDraft` (a draft tied to a captured target),
  `useSessionSubmit` (busy, error, unmount-safe dispatch).
- `usePointerGesture` (capture, Escape cancels, lost capture cleans up) for sheet
  objects, tab and field drags and rail resizing.
- `useUiStrings` from one root language provider; no per-feature language
  contexts.

**Spreadsheet controls** (`apps/msheet/src/ui/controls/`): composites backed by
one session read model each, reused by toolbar, panels and dialogs.
- **ReferenceField**: a range or formula field with grid picking. Picking is
  one session API (begin for a target and mode, project the live selection to
  reference text including sheet prefix and multiple ranges, commit, cancel,
  restore the prior selection) with Escape and Enter owned by interaction.
  Every range input in the app is a ReferenceField; there are no plain text
  range inputs.
- **FormulaField**: formula entry with the same assist (autocomplete, signature
  help, IME handling) as the formula bar, from one shared assist read model.
- Format controls: number/display format, font family and size, color, wrap,
  alignment, borders. Option lists and validation come from session read models
  that work outside the selection context, so the toolbar and the
  conditional-format editor use the same controls.
- **SheetObjectFrame**: selection, move and resize chrome shared by charts,
  images and slicers.

Placement for popovers and menus (flip, clamp, submenus) is one pure function
in `kit/placement.ts`. It is DOM mechanics over viewport rectangles; grid
anchors still come from renderer view models.

## Drift checks

`npm run check:ui` (part of `npm run check`) enforces the rules above, outside
the token file, `kit/` and `controls/`:
- no raw palette color classes, hex colors or arbitrary color, type-size,
  radius, shadow or z-index values;
- no hand-written backdrops (`fixed inset-0`), `role="dialog"` or `<details>`
  menus;
- no icon-library imports outside `icons.tsx`, and no per-feature language
  contexts.

It is a ratchet: a committed baseline records today's violations per file and
rule; counts may only go down, and new files start at zero. Lowering the
baseline is part of each migration slice; raising it needs owner approval.

A dev-only kit gallery page shows every primitive and control in each state
(default, hover, focus, disabled, error, picking). `ux-reviewer` screenshots it
whenever the kit changes.

## Icons

- All icons go through `apps/msheet/src/ui/icons.tsx`; nothing else imports an
  icon library.
- Icons come from Tabler. Spreadsheet-specific glyphs Tabler lacks (border
  variants, merge types, freeze panes, wrap/overflow/clip, decimals, pivot
  areas) are drawn to Tabler's grid: 24×24 viewBox, 2px padding, round caps and
  joins, the same stroke width. Review them in a screenshot next to Tabler
  icons at real size.
- One stroke width for all chrome icons, set in `icons.tsx`.
- Unicode characters are not used as icons.
- Every icon-only control has an accessible name and a tooltip.

## Ownership

- What is open (at most one modal, one inspector panel, one floating card) is a
  single piece of app state, changed only by host commands. Components do not
  keep their own open flags. Checked state for view and panel commands comes
  from read models, not per-entry React logic.
- Menus, toolbar, context menus, the command finder and keyboard shortcuts
  dispatch the same command ids (roadmap rule 7).
- Shortcuts are one table keyed by command id. Interaction consumes it for grid
  and editor keys; the app consumes it for chrome host commands; menu and
  tooltip labels derive from it. No layer re-interprets a key another layer
  owns.
- Availability and inferred defaults come from session read models. UI code
  does not repeat those checks per entry point.

## Non-goals

A ribbon, contextual toolbar tabs, user-customizable toolbars, multiple themes
for chrome, and wizard-style dialogs.
