import {Component, Suspense, createContext, createElement, lazy, useContext, useEffect, useLayoutEffect, useRef, useState, type ComponentType, type LazyExoticComponent, type ReactNode, type RefObject} from "react";
import {Button} from "./Button";
import {cx} from "./class-names";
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
  /** Set by Retry until the surface or its loading line has taken focus. */
  retried = false;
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
  /** The surface's own close action (closing its modal or full-screen slot); Cancel and Escape run it while it loads. */
  onClose(): void;
  /** Where focus goes once the failed surface is closed (the surface's own return-focus target). */
  onReturnFocus?(): void;
}
export type LazySurfaceBoundaryProps = (PanelBoundaryProps | OverlayBoundaryProps) & {
  /** The surface's target (an object id): after a failed load, a new target loads again. */
  resetKey?: unknown;
  children: ReactNode;
};

/** A loading or failed state shows its visuals only after this delay, so a fast load does not flash. */
export const LAZY_SURFACE_VISUAL_DELAY_MS = 150;

function useDelayedVisibility() {
  const [visible, setVisible] = useState(false);
  useEffect(() => {
    const timer = window.setTimeout(() => setVisible(true), LAZY_SURFACE_VISUAL_DELAY_MS);
    return () => window.clearTimeout(timer);
  }, []);
  return visible;
}

function PanelFrame({title, onCollapse, onClose, children}: Omit<PanelBoundaryProps, "kind"> & {children: ReactNode}) {
  return <div data-testid="lazy-surface-frame" className="absolute inset-0 flex h-full w-full min-w-0 flex-col border-l border-border-strong bg-surface">
    <PanelHeader title={title} onCollapse={onCollapse} onClose={onClose} />
    <div className="flex flex-col gap-2 p-3">{children}</div>
  </div>;
}

/** The loading line. After a Retry it takes focus (the Retry button it replaced is gone), so focus never drops to the page. */
function Pending({title}: {title: string}) {
  const {t} = useUiStrings(), slot = useContext(SlotContext), status = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => {if (slot?.retried) status.current?.focus({preventScroll: true});}, [slot]);
  return <div ref={status} role="status" aria-busy="true" tabIndex={-1} data-testid="lazy-surface-pending"
    className="flex items-center gap-2 text-control text-fg-muted outline-none">
    <Spinner />{t("lazySurface.loading", {name: title})}
  </div>;
}

/** The failed load message, at the loading line's size. */
function FailedMessage({children}: {children: ReactNode}) {
  return <p role="alert" className="text-control text-danger">{children}</p>;
}

/**
 * After a Retry, moves focus into the surface once it has mounted, unless the surface already took it (a dialog takes
 * its initial focus itself). Rendered after the surface inside its Suspense, so it runs when the surface commits. The
 * surface's nodes are the siblings between two hidden markers: no wrapper element, so layout and print rules that
 * select the surface as a direct child keep working.
 */
function FocusAfterRetry({start, end}: {start: RefObject<HTMLSpanElement | null>; end: RefObject<HTMLSpanElement | null>}) {
  const slot = useContext(SlotContext);
  useEffect(() => {
    if (!slot?.retried) return undefined;
    slot.retried = false;
    // Focus that left the page (the unmounted Retry or loading line) still waits for the surface; anywhere else it stays.
    const lost = () => {
      const active = document.activeElement;
      return !active || active === document.body || !active.isConnected || !!active.closest('[data-testid="lazy-surface-pending"]');
    };
    const place = () => {
      if (!lost()) return true;
      for (let node = start.current?.nextElementSibling; node && node !== end.current; node = node.nextElementSibling) {
        const target = node.matches(FOCUSABLE) ? node : node.querySelector(FOCUSABLE);
        if (target instanceof HTMLElement) {target.focus(); return true;}
      }
      return false;
    };
    if (place()) return undefined;
    // A surface can render its controls a moment after it mounts (an editor created in an effect): wait for them.
    const parent = start.current?.parentNode;
    if (!parent) return undefined;
    const observer = new MutationObserver(() => {if (place()) stop();});
    const timer = window.setTimeout(() => stop(), 2_000);
    const stop = () => {observer.disconnect(); window.clearTimeout(timer);};
    observer.observe(parent, {childList: true, subtree: true});
    return stop;
  }, [slot, start, end]);
  return null;
}
const FOCUSABLE = "button:not(:disabled), input:not(:disabled), select:not(:disabled), textarea:not(:disabled), [tabindex]:not([tabindex='-1'])";

function SurfaceContent({children}: {children: ReactNode}) {
  const start = useRef<HTMLSpanElement>(null), end = useRef<HTMLSpanElement>(null);
  return <><span ref={start} hidden />{children}<span ref={end} hidden /><FocusAfterRetry start={start} end={end} /></>;
}

/*
 * The failed state offers Retry: the loader learns how many loads failed and can load the module under a new URL
 * (createLazySurface). A panel keeps its header (Collapse and the close X) and shows Retry centred below the message.
 */
function PanelFailed({title, onRetry}: {title: string; onRetry(): void}) {
  const {t} = useUiStrings();
  return <div data-testid="lazy-surface-error" className="flex flex-col items-center gap-3 py-2 text-center">
    <FailedMessage>{t("lazySurface.failed", {name: title})}</FailedMessage>
    <Button size="sm" variant="primary" onClick={onRetry}>{t("lazySurface.retry")}</Button>
  </div>;
}

/**
 * Swallows input in the window's capture phase, ahead of every other listener, while a modal or full-screen surface
 * loads: keys (Cmd/Ctrl shortcuts such as Ctrl+N, Ctrl+O and, in browsers that let a page cancel it, Cmd+R reload
 * included), paste, cut and drops never reach the grid or the workspace. Escape runs the surface's close action.
 * Pointer input is held by the layer that covers the page; only its Cancel button takes a click.
 */
function useSwallowInput(onEscape: () => void) {
  const escape = useRef(onEscape);
  escape.current = onEscape;
  useLayoutEffect(() => {
    const swallow = (event: Event) => {
      event.preventDefault();
      event.stopImmediatePropagation();
      if (event.type === "keydown" && (event as KeyboardEvent).key === "Escape") escape.current();
    };
    const types = ["keydown", "keypress", "beforeinput", "paste", "cut", "drop"] as const;
    for (const type of types) window.addEventListener(type, swallow, true);
    return () => {for (const type of types) window.removeEventListener(type, swallow, true);};
  }, []);
}

function CancelLoading({onClose}: {onClose(): void}) {
  const {t} = useUiStrings();
  return <Button size="sm" data-testid="lazy-surface-cancel" onClick={onClose}>
    {t("lazySurface.cancel")}<kbd className="font-sans text-caption text-fg-muted">{t("lazySurface.escapeKey")}</kbd>
  </Button>;
}

/**
 * A modal while its module loads. It takes no focus, so the surface still finds its opener focused when it mounts. A
 * transparent layer holds the pointer from the first moment; after a short delay it dims and shows a card with the
 * status line and Cancel (Escape too).
 */
function ModalPending({title, onClose}: {title: string; onClose(): void}) {
  useSwallowInput(onClose);
  const visible = useDelayedVisibility();
  return <div data-testid="lazy-surface-frame" data-visible={visible || undefined}
    className={cx("fixed inset-0 z-(--layer-modal) flex cursor-progress items-center justify-center", visible && "bg-backdrop")}>
    {visible ? <div className="flex items-center gap-4 rounded-dialog bg-surface p-4 shadow-dialog">
      <Pending title={title} /><CancelLoading onClose={onClose} />
    </div> : null}
  </div>;
}

/** A full-screen view while its module loads: the view's own frame (title and Cancel) over the page, with the status line. */
function FullscreenPending({title, onClose}: {title: string; onClose(): void}) {
  useSwallowInput(onClose);
  const visible = useDelayedVisibility();
  return <div data-testid="lazy-surface-frame" data-visible={visible || undefined}
    className={cx("fixed inset-0 z-(--layer-modal) flex cursor-progress flex-col", visible && "bg-surface")}>
    {visible ? <>
      <div className="flex min-h-12 shrink-0 items-center gap-2 border-b border-border px-4 py-2.5">
        <h2 className="min-w-0 flex-1 truncate text-title font-semibold text-fg">{title}</h2>
        <CancelLoading onClose={onClose} />
      </div>
      <div className="flex flex-1 items-center justify-center"><Pending title={title} /></div>
    </> : null}
  </div>;
}

function OverlayFailed({title, onRetry, onClose, onReturnFocus}: Omit<OverlayBoundaryProps, "kind"> & {onRetry(): void}) {
  const {t} = useUiStrings(), dialog = useRef<ModalDialogHandle>(null);
  // Close goes through the dialog, like Escape, so focus returns to the surface's target.
  return <ModalDialog ref={dialog} title={t("lazySurface.failedTitle", {name: title})} size="sm" testId="lazy-surface-error" onClose={onClose}
    onReturnFocus={onReturnFocus} footer={<>
      <Button size="sm" onClick={() => dialog.current?.close()}>{t("lazySurface.close")}</Button>
      <Button size="sm" variant="primary" onClick={onRetry}>{t("lazySurface.retry")}</Button>
    </>}>
    <FailedMessage>{t("lazySurface.failedHint")}</FailedMessage>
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
    if (previous.resetKey !== this.props.resetKey && this.state.error !== undefined) this.reload(false);
  }
  private reload(retried: boolean) {
    this.slot.attempts = new WeakMap();
    this.slot.retried = retried;
    this.setState({error: undefined});
  }
  /** Retry: forget this slot's failed attempts and render the surface again, which starts a new load. */
  private readonly retry = () => this.reload(true);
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
 * status line while its module loads, and the error with Retry if loading failed. A modal or full-screen surface
 * swallows input until it mounts and, after a short delay, shows a loading card (a full-screen frame for a full-screen
 * view) with Cancel; if loading failed, a small dialog with the error, Close and Retry. Give each surface its own
 * boundary, keyed by its target, so a new target starts fresh.
 */
export function LazySurfaceBoundary({children, resetKey, ...frame}: LazySurfaceBoundaryProps) {
  if (frame.kind === "panel") {
    const {kind: _kind, ...panel} = frame;
    return <LoadErrorBoundary resetKey={resetKey} fallback={retry => <PanelFrame {...panel}><PanelFailed title={panel.title} onRetry={retry} /></PanelFrame>}>
      <Suspense fallback={<PanelFrame {...panel}><Pending title={panel.title} /></PanelFrame>}><SurfaceContent>{children}</SurfaceContent></Suspense>
    </LoadErrorBoundary>;
  }
  const {kind, ...overlay} = frame;
  // Cancelling a load returns focus like closing the surface would (the Cancel button that had it is gone).
  const cancel = () => {overlay.onClose(); overlay.onReturnFocus?.();};
  const pending = kind === "fullscreen" ? <FullscreenPending title={overlay.title} onClose={cancel} />
    : <ModalPending title={overlay.title} onClose={cancel} />;
  return <LoadErrorBoundary resetKey={resetKey} fallback={retry => <OverlayFailed {...overlay} onRetry={retry} />}>
    <Suspense fallback={pending}><SurfaceContent>{children}</SurfaceContent></Suspense>
  </LoadErrorBoundary>;
}
