import {Component, Suspense, createContext, createElement, lazy, useContext, useLayoutEffect, useRef, type ComponentType, type LazyExoticComponent, type ReactNode} from "react";
import {Button} from "./Button";
import {InlineError} from "./InlineError";
import {ModalDialog, type ModalDialogHandle} from "./ModalDialog";
import {PanelHeader} from "./PanelShell";
import {Spinner} from "./Spinner";
import {useUiStrings} from "./ui-language";

/** A surface whose code failed to load; {@link LazySurfaceBoundary} shows it instead of the surface. */
export class LazySurfaceLoadError extends Error {
  constructor(readonly reason: unknown) {
    super("A lazily loaded surface could not be loaded.");
    this.name = "LazySurfaceLoadError";
  }
}

/** A surface component whose module loads on first use (docs/ui-shell.md, "Reusable building blocks"). */
export interface LazySurface<P extends object> {
  /** Renders the surface; it suspends until the module has loaded, and renders synchronously once it has. */
  readonly Component: ComponentType<P>;
  /** Starts loading (once) and settles when the module has loaded; it rejects with a {@link LazySurfaceLoadError}. */
  preload(): Promise<void>;
  /** Whether the module has loaded (the surface renders synchronously). */
  ready(): boolean;
}

type LoadState<P> =
  | {status: "idle"}
  | {status: "pending"; promise: Promise<void>}
  | {status: "ready"; component: ComponentType<P>};

/**
 * One {@link LazySurfaceBoundary} instance. Each slot renders its own load attempt: a failed attempt stays failed in the
 * slot that showed it (React re-renders a failed tree before showing the error, and that must not start new loads),
 * while the next slot, the next open, starts a new one.
 */
class SurfaceSlot {
  attempts = new WeakMap<object, unknown>();
}
const SlotContext = createContext<SurfaceSlot | null>(null);
const unslotted = new SurfaceSlot();

/**
 * Wraps a dynamic import so the surface renders synchronously once loaded, like an eagerly imported one: the same
 * first render, focus and opener capture (plain React.lazy suspends at least once). Before that it suspends inside a
 * {@link LazySurfaceBoundary}, which shows a failed load with Retry; the next open or Retry tries again. `load` gets
 * the number of earlier failed loads, so a retry can load the module under another URL: WebKit keeps a failed module
 * in its module map, even across a reload, and never fetches that URL again (probed 2026-11-02 with Bun.WebView: the
 * default WebKit backend made no new request on a second import or after a reload of the app; the `chrome` backend
 * refetched; a changed query string loaded in both).
 */
export function createLazySurface<P extends object>(load: (failures: number) => Promise<ComponentType<P>>): LazySurface<P> {
  let state: LoadState<P> = {status: "idle"}, failures = 0;
  const identity = {};
  function preload(): Promise<void> {
    if (state.status === "ready") return Promise.resolve();
    if (state.status === "pending") return state.promise;
    const promise = load(failures).then(component => {state = {status: "ready", component};}, reason => {
      state = {status: "idle"};
      failures++;
      throw new LazySurfaceLoadError(reason);
    });
    state = {status: "pending", promise};
    return promise;
  }
  function LazySurfaceComponent(props: P) {
    const slot = useContext(SlotContext) ?? unslotted;
    if (state.status === "ready") return createElement(state.component, props);
    let attempt = slot.attempts.get(identity) as LazyExoticComponent<ComponentType<P>> | undefined;
    if (!attempt) {
      attempt = lazy(() => preload().then(() => ({default: (state as Extract<LoadState<P>, {status: "ready"}>).component})));
      slot.attempts.set(identity, attempt);
    }
    return createElement(attempt, props);
  }
  return {Component: LazySurfaceComponent, preload, ready: () => state.status === "ready"};
}

interface PanelBoundaryProps {
  kind: "panel";
  /** The panel's title, shown while it loads or after it failed. */
  title: string;
  onCollapse(): void;
  onClose(): void;
}
interface OverlayBoundaryProps {
  /** A modal dialog or a full-screen view (print preview). */
  kind: "modal" | "fullscreen";
  /** The surface's title, shown while it loads or after it failed. */
  title: string;
  /** The surface's own close action (closing its modal or full-screen slot); Escape runs it while the surface loads. */
  onClose(): void;
  /** Where focus goes once the failed surface is closed (the surface's own return-focus target). */
  onReturnFocus?(): void;
}
export type LazySurfaceBoundaryProps = (PanelBoundaryProps | OverlayBoundaryProps) & {
  /** The surface's target (an object id): after a failed load, a new target loads again. */
  resetKey?: unknown;
  children: ReactNode;
};

function PanelFrame({title, onCollapse, onClose, children}: Omit<PanelBoundaryProps, "kind"> & {children: ReactNode}) {
  return <div data-testid="lazy-surface-frame" className="absolute inset-0 flex h-full w-full min-w-0 flex-col border-l border-border-strong bg-surface">
    <PanelHeader title={title} onCollapse={onCollapse} onClose={onClose} />
    <div className="flex flex-col gap-2 p-3">{children}</div>
  </div>;
}

function Pending({title}: {title: string}) {
  const {t} = useUiStrings();
  return <div role="status" aria-busy="true" data-testid="lazy-surface-pending" className="flex items-center gap-2 text-control text-fg-muted">
    <Spinner />{t("lazySurface.loading", {name: title})}
  </div>;
}

function FailedActions({onRetry, onClose}: {onRetry(): void; onClose(): void}) {
  const {t} = useUiStrings();
  return <>
    <Button size="sm" variant="primary" onClick={onRetry}>{t("lazySurface.retry")}</Button>
    <Button size="sm" onClick={onClose}>{t("lazySurface.close")}</Button>
  </>;
}
function Failed({title, onRetry, onClose}: {title: string; onRetry(): void; onClose(): void}) {
  const {t} = useUiStrings();
  return <div data-testid="lazy-surface-error" className="flex flex-col gap-2">
    <InlineError>{t("lazySurface.failed", {name: title})}</InlineError>
    <div className="flex gap-2"><FailedActions onRetry={onRetry} onClose={onClose} /></div>
  </div>;
}

/**
 * A modal or full-screen surface while its module loads: a dimming layer with a status line. It never takes focus, so
 * the surface still finds its opener focused when it mounts. Until then it swallows input in the window's capture
 * phase, ahead of every other listener: keys (Cmd/Ctrl shortcuts such as Ctrl+N, Ctrl+O and, in browsers that let a
 * page cancel it, Cmd+R reload included), paste, cut and drops never reach the grid or the workspace. Escape runs
 * the surface's own close action instead.
 */
function OverlayPending({title, onClose}: {title: string; onClose(): void}) {
  const close = useRef(onClose);
  close.current = onClose;
  useLayoutEffect(() => {
    const swallow = (event: Event) => {
      event.preventDefault();
      event.stopImmediatePropagation();
      if (event.type === "keydown" && (event as KeyboardEvent).key === "Escape") close.current();
    };
    const types = ["keydown", "keypress", "beforeinput", "paste", "cut", "drop"] as const;
    for (const type of types) window.addEventListener(type, swallow, true);
    return () => {for (const type of types) window.removeEventListener(type, swallow, true);};
  }, []);
  return <div data-testid="lazy-surface-frame" className="fixed inset-0 z-(--layer-modal) flex cursor-progress items-center justify-center bg-backdrop">
    <div className="rounded-dialog bg-surface p-4 shadow-dialog"><Pending title={title} /></div>
  </div>;
}

function OverlayFailed({title, onRetry, onClose, onReturnFocus}: Omit<OverlayBoundaryProps, "kind"> & {onRetry(): void}) {
  const {t} = useUiStrings(), dialog = useRef<ModalDialogHandle>(null);
  // Close goes through the dialog, like Escape, so focus returns to the surface's target.
  return <ModalDialog ref={dialog} title={title} size="sm" testId="lazy-surface-error" onClose={onClose} onReturnFocus={onReturnFocus}
    footer={<FailedActions onRetry={onRetry} onClose={() => dialog.current?.close()} />}>
    <InlineError>{t("lazySurface.failed", {name: title})}</InlineError>
  </ModalDialog>;
}

type LoadErrorBoundaryProps = {resetKey?: unknown; fallback(retry: () => void): ReactNode; children: ReactNode};
class LoadErrorBoundary extends Component<LoadErrorBoundaryProps, {error?: unknown}> {
  state: {error?: unknown} = {};
  private readonly slot = new SurfaceSlot();
  static getDerivedStateFromError(error: unknown) {
    return {error};
  }
  /** A new target (resetKey) starts a new load, like Retry, without remounting a loaded surface. */
  componentDidUpdate(previous: LoadErrorBoundaryProps) {
    if (previous.resetKey !== this.props.resetKey && this.state.error !== undefined) this.retry();
  }
  /** Retry: forget this slot's failed attempts and render the surface again, which starts a new load. */
  private readonly retry = () => {
    this.slot.attempts = new WeakMap();
    this.setState({error: undefined});
  };
  render() {
    const {error} = this.state;
    if (error === undefined) return <SlotContext value={this.slot}>{this.props.children}</SlotContext>;
    // Only load failures belong here; any other error goes on to the next boundary.
    if (!(error instanceof LazySurfaceLoadError)) throw error;
    return this.props.fallback(this.retry);
  }
}

/**
 * The slot of one lazily loaded surface. A panel shows its frame (header with Collapse and Close) with a Spinner and a
 * status line while its module loads, and an inline error with Retry and Close if loading failed. A modal or
 * full-screen surface shows a dimming layer with the status line and swallows input until it mounts (Escape closes
 * it), and a small dialog with the error, Retry and Close if loading failed. Give each surface its own boundary,
 * keyed by its target, so a new target starts fresh.
 */
export function LazySurfaceBoundary({children, resetKey, ...frame}: LazySurfaceBoundaryProps) {
  if (frame.kind === "panel") {
    const {kind: _kind, ...panel} = frame;
    return <LoadErrorBoundary resetKey={resetKey} fallback={retry => <PanelFrame {...panel}><Failed title={panel.title} onRetry={retry} onClose={panel.onClose} /></PanelFrame>}>
      <Suspense fallback={<PanelFrame {...panel}><Pending title={panel.title} /></PanelFrame>}>{children}</Suspense>
    </LoadErrorBoundary>;
  }
  const {kind: _kind, ...overlay} = frame;
  return <LoadErrorBoundary resetKey={resetKey} fallback={retry => <OverlayFailed {...overlay} onRetry={retry} />}>
    <Suspense fallback={<OverlayPending title={overlay.title} onClose={overlay.onClose} />}>{children}</Suspense>
  </LoadErrorBoundary>;
}
