import {useId, useState, useSyncExternalStore, type KeyboardEvent, type ReactNode} from "react";
import {ChevronRightIcon, CloseIcon} from "../icons";
import {Button, IconButton} from "./Button";
import {cx} from "./class-names";
import {InlineError} from "./InlineError";
import {useUiStrings} from "./ui-language";
import {useCommitFieldScope, type CommitFieldScope} from "./use-commit-field";

/** Inspector panel header: title, optional subtitle and status, then actions, Collapse and Close. */
export function PanelHeader({title, subtitle, status, actions, onCollapse, onClose}: {
  title: ReactNode; subtitle?: ReactNode; status?: ReactNode; actions?: ReactNode; onCollapse(): void; onClose?(): void;
}) {
  const {t} = useUiStrings();
  return <div className="flex min-h-12 shrink-0 items-start gap-2 border-b border-border bg-surface px-3 py-2.5">
    <div className="min-w-0 flex-1">
      <h2 className="truncate text-heading font-semibold text-fg">{title}</h2>
      {subtitle ? <p className="mt-0.5 truncate text-caption text-fg-muted">{subtitle}</p> : null}
      {status ? <div className="mt-0.5 min-h-4 text-caption font-medium text-accent">{status}</div> : null}
    </div>
    {actions ? <div className="relative flex shrink-0 items-center gap-1">{actions}</div> : null}
    <IconButton label={t("inspector.collapse")} onClick={onCollapse}><ChevronRightIcon /></IconButton>
    {onClose ? <IconButton label={t("inspector.close")} onClick={onClose}><CloseIcon /></IconButton> : null}
  </div>;
}

/** Tabs under the header. Arrow keys move between tabs (automatic activation). */
export function PanelTabs<const Id extends string>({active, onChange, tabs}: {
  active: Id; onChange(id: Id): void; tabs: readonly {id: Id; label: string}[];
}) {
  const move = (event: KeyboardEvent<HTMLDivElement>) => {
    const step = event.key === "ArrowRight" ? 1 : event.key === "ArrowLeft" ? -1 : 0;
    if (!step) return;
    event.preventDefault();
    const index = tabs.findIndex(tab => tab.id === active), next = tabs[(index + step + tabs.length) % tabs.length];
    onChange(next.id);
    event.currentTarget.querySelector<HTMLElement>(`[data-inspector-tab="${next.id}"]`)?.focus();
  };
  return <div className="grid shrink-0 auto-cols-fr grid-flow-col border-b border-border bg-surface-muted px-3 pt-2" role="tablist" onKeyDown={move}>
    {tabs.map(tab => <button key={tab.id} type="button" role="tab" data-inspector-tab={tab.id} aria-selected={active === tab.id}
      tabIndex={active === tab.id ? 0 : -1}
      className={cx("border-b-2 px-3 py-2 text-control font-medium outline-none focus-visible:ring-2 focus-visible:ring-focus/30",
        active === tab.id ? "border-accent text-accent" : "border-transparent text-fg-secondary hover:text-fg")}
      onClick={() => onChange(tab.id)}>{tab.label}</button>)}
  </div>;
}

/**
 * A titled group of panel controls. `collapsible` makes the title a disclosure button (`aria-expanded`); the content
 * mounts only while open, so a section's read models are not derived until it is shown. `summary` is a line under a
 * collapsible title (the section's current setting). `className` is for layout only.
 */
export function PanelSection({title, summary, children, className, collapsible = false, open, defaultOpen = false, onOpenChange, testId}: {
  title?: string; summary?: ReactNode; children: ReactNode; className?: string;
  collapsible?: boolean; open?: boolean; defaultOpen?: boolean; onOpenChange?(open: boolean): void; testId?: string;
}) {
  const [own, setOwn] = useState(defaultOpen), contentId = useId();
  const expanded = open ?? own;
  if (!collapsible) return <section aria-label={title} data-testid={testId} className={cx("flex flex-col gap-2", className)}>
    {title ? <h3 className="text-control font-medium text-fg-secondary">{title}</h3> : null}
    {children}
  </section>;
  return <section aria-label={title} data-testid={testId} data-open={expanded || undefined} className={cx("flex flex-col gap-2", className)}>
    <button type="button" aria-expanded={expanded} aria-controls={contentId} aria-describedby={summary ? `${contentId}-summary` : undefined} data-panel-section-toggle=""
      className="flex min-w-0 items-start gap-1 rounded-control text-left text-control font-medium text-fg-secondary outline-none hover:text-fg focus-visible:ring-2 focus-visible:ring-focus/30"
      onClick={() => {const next = !expanded; setOwn(next); onOpenChange?.(next);}}>
      <ChevronRightIcon className={cx("mt-0.5 size-3.5 shrink-0 transition-transform", expanded && "rotate-90")} />
      <span className="min-w-0">{title}{summary ? <span id={`${contentId}-summary`} aria-hidden className="block font-normal text-fg-muted">{summary}</span> : null}</span>
    </button>
    {expanded ? <div id={contentId} className="flex flex-col gap-2">{children}</div> : null}
  </section>;
}

const noScope = () => () => {};
function BlockedDraftLine({scope, message}: {scope: CommitFieldScope | null; message?: string}) {
  const {t} = useUiStrings();
  const blocked = useSyncExternalStore(scope?.subscribe ?? noScope, () => scope?.blocked() ?? false);
  if (!scope || !blocked) return null;
  return <div className="flex shrink-0 items-center gap-2 border-b border-border bg-danger-subtle px-3 py-2" data-testid="panel-draft-blocked">
    <InlineError className="min-w-0 flex-1">{message ?? t("inspector.draftBlocked")}</InlineError>
    <Button size="sm" onClick={() => scope.revertAll()}>{t("inspector.revertDraft")}</Button>
  </div>;
}

/**
 * An inspector panel (docs/ui-shell.md, "Which surface a task gets"): header, the captured target it edits, optional
 * tabs and alerts, then a scrolling body. While a requested switch waits on a draft that cannot commit, it shows that
 * with a Revert button (from the enclosing commit-field scope).
 */
export function PanelShell({label, title, subtitle, target, targetAction, targetHint, status, actions, tabs, alerts, busy, testId, blockedMessage, onCollapse, onClose, children}: {
  /** Accessible name of the panel landmark. */
  label: string;
  title: ReactNode;
  subtitle?: ReactNode;
  /** The captured target line: what the panel edits, independent of the grid selection. */
  target?: ReactNode;
  /** A control at the end of the target line (e.g. re-capture the target). */
  targetAction?: ReactNode;
  /** One helper line under the target line (e.g. how to recover a lost target). */
  targetHint?: ReactNode;
  status?: ReactNode;
  actions?: ReactNode;
  tabs?: ReactNode;
  alerts?: ReactNode;
  busy?: boolean;
  testId?: string;
  /** The line shown while a switch waits on the panel's draft (Draft + Save panels: "Save or revert"). */
  blockedMessage?: string;
  onCollapse(): void;
  onClose?(): void;
  children: ReactNode;
}) {
  const scope = useCommitFieldScope();
  return <aside role="complementary" aria-label={label} aria-busy={busy} data-testid={testId}
    className="absolute inset-0 z-(--layer-rail) flex h-full w-full min-w-0 flex-col border-l border-border-strong bg-surface">
    <PanelHeader title={title} subtitle={subtitle} status={status} actions={actions} onCollapse={onCollapse} onClose={onClose} />
    {target ? <div className="flex shrink-0 flex-col gap-1 border-b border-border px-3 py-1.5">
      <div className="flex min-w-0 items-center gap-2">
        <p className="min-w-0 flex-1 truncate text-caption text-fg-muted" data-testid="panel-target">{target}</p>
        {targetAction}
      </div>
      {targetHint ? <p className="text-caption text-warning" data-testid="panel-target-hint">{targetHint}</p> : null}
    </div> : null}
    <BlockedDraftLine scope={scope} message={blockedMessage} />
    {alerts}
    {tabs}
    {children}
  </aside>;
}
