// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {Component, StrictMode, useEffect, useRef, useState, type ReactNode} from "react";
import {afterEach, describe, expect, it, vi} from "vitest";
import {createLazySurface, LazySurfaceBoundary, LazySurfaceLoadError} from "../kit/lazy-surface";
import {UiLanguageProvider} from "../kit/ui-language";
import type {DisplayLanguageSetting} from "../display-language";

afterEach(cleanup);

function deferred<T>() {
  let resolve!: (value: T) => void, reject!: (reason: unknown) => void;
  const promise = new Promise<T>((done, fail) => {resolve = done; reject = fail;});
  return {promise, resolve, reject};
}
function Body({text}: {text: string}) {
  return <p data-testid="surface-body">{text}</p>;
}
function Editable() {
  return <div><p>Panel</p><input data-testid="surface-field" aria-label="Field" /></div>;
}
/** Like a panel that creates its editor in an effect: nothing on the first render, its controls right after. */
function LateControls() {
  const [ready, setReady] = useState(false);
  useEffect(() => {const timer = setTimeout(() => setReady(true), 20); return () => clearTimeout(timer);}, []);
  return ready ? <div><input data-testid="late-field" aria-label="Late" /></div> : null;
}
function SelfFocusing() {
  const ref = useRef<HTMLInputElement>(null);
  useEffect(() => {ref.current?.focus();}, []);
  return <div><button type="button">First</button><input ref={ref} data-testid="self-focused" aria-label="Focused" /></div>;
}
function slot(children: ReactNode, {onClose = () => {}, onCollapse = () => {}, language = "en"}: {
  onClose?: () => void; onCollapse?: () => void; language?: DisplayLanguageSetting;
} = {}) {
  return <UiLanguageProvider displayLanguage={language}>
    <LazySurfaceBoundary kind="panel" title="Chart" onClose={onClose} onCollapse={onCollapse}>{children}</LazySurfaceBoundary>
  </UiLanguageProvider>;
}

describe("createLazySurface with LazySurfaceBoundary", () => {
  it("shows the panel frame with a loading status until the module loads, then the surface", async () => {
    const module = deferred<typeof Body>(), onClose = vi.fn(), onCollapse = vi.fn();
    const surface = createLazySurface(() => module.promise);
    const view = render(slot(<surface.Component text="loaded" />, {onClose, onCollapse}));
    const status = view.getByRole("status");
    expect(status.getAttribute("aria-busy")).toBe("true");
    expect(status.textContent).toBe("Loading Chart…");
    expect(view.getByRole("heading", {level: 2}).textContent).toBe("Chart");
    expect(view.queryByTestId("surface-body")).toBeNull();
    fireEvent.click(view.getByRole("button", {name: "Collapse inspector"}));
    expect(onCollapse).toHaveBeenCalledOnce();
    await act(async () => module.resolve(Body));
    expect((await view.findByTestId("surface-body")).textContent).toBe("loaded");
    expect(view.queryByRole("status")).toBeNull();
    expect(view.queryByTestId("lazy-surface-frame")).toBeNull();
  });

  it("renders synchronously, without a loading state, once preloaded", async () => {
    const load = vi.fn(() => Promise.resolve(Body));
    const surface = createLazySurface(load);
    await surface.preload();
    const view = render(slot(<surface.Component text="ready" />));
    expect(view.getByTestId("surface-body").textContent).toBe("ready");
    expect(view.queryByRole("status")).toBeNull();
    expect(load).toHaveBeenCalledTimes(1);
  });

  it("loads the module once for repeated preloads and a StrictMode double mount", async () => {
    const module = deferred<typeof Body>(), load = vi.fn(() => module.promise);
    const surface = createLazySurface(load);
    const first = surface.preload(), second = surface.preload();
    expect(second).toBe(first);
    const view = render(<StrictMode>{slot(<surface.Component text="strict" />)}</StrictMode>);
    expect(view.getByRole("status").textContent).toBe("Loading Chart…");
    await act(async () => module.resolve(Body));
    expect((await view.findByTestId("surface-body")).textContent).toBe("strict");
    expect(load).toHaveBeenCalledTimes(1);
  });

  it("shows a failed load with Retry (the header keeps Close), and a later open loads again", async () => {
    const attempts = [deferred<typeof Body>(), deferred<typeof Body>()];
    let call = 0;
    const surface = createLazySurface(() => attempts[call++].promise), onClose = vi.fn();
    const view = render(slot(<surface.Component text="second" />, {onClose}));
    await act(async () => attempts[0].reject(new TypeError("Importing a module script failed.")));
    const error = await view.findByTestId("lazy-surface-error");
    expect(within(error).getByRole("alert").textContent).toBe("Chart could not be loaded. Check your connection and try again.");
    expect(within(error).getAllByRole("button").map(button => button.textContent)).toEqual(["Retry"]);
    expect(view.queryByRole("status")).toBeNull();
    fireEvent.click(view.getByRole("button", {name: "Close inspector"}));
    expect(onClose).toHaveBeenCalledOnce();
    view.unmount();

    const reopened = render(slot(<surface.Component text="second" />));
    expect(reopened.getByRole("status").textContent).toBe("Loading Chart…");
    await act(async () => attempts[1].resolve(Body));
    expect((await reopened.findByTestId("surface-body")).textContent).toBe("second");
    expect(call).toBe(2);
  });

  it("loads again on Retry, telling the loader how many loads failed", async () => {
    const attempts = [deferred<typeof Body>(), deferred<typeof Body>()], seen: number[] = [];
    const surface = createLazySurface(failures => {seen.push(failures); return attempts[seen.length - 1].promise;});
    const view = render(slot(<surface.Component text="retried" />));
    await act(async () => attempts[0].reject(new TypeError("Importing a module script failed.")));
    fireEvent.click(within(await view.findByTestId("lazy-surface-error")).getByRole("button", {name: "Retry"}));
    expect(view.getByRole("status").textContent).toBe("Loading Chart…");
    expect(view.queryByTestId("lazy-surface-error")).toBeNull();
    await act(async () => attempts[1].resolve(Body));
    expect((await view.findByTestId("surface-body")).textContent).toBe("retried");
    expect(seen).toEqual([0, 1]);
  });

  it("moves focus to the loading line after Retry, then into the surface once it loads", async () => {
    const attempts = [deferred<typeof Editable>(), deferred<typeof Editable>()];
    let call = 0;
    const surface = createLazySurface(() => attempts[call++].promise);
    const view = render(slot(<surface.Component />));
    await act(async () => attempts[0].reject(new TypeError("Importing a module script failed.")));
    const retry = within(await view.findByTestId("lazy-surface-error")).getByRole("button", {name: "Retry"});
    retry.focus();
    fireEvent.click(retry);
    expect(document.activeElement).toBe(view.getByRole("status"));
    await act(async () => attempts[1].resolve(Editable));
    await view.findByTestId("surface-field");
    await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("surface-field")));
  });

  it("moves focus after Retry into a surface whose controls appear a moment after it mounts", async () => {
    const attempts = [deferred<typeof LateControls>(), deferred<typeof LateControls>()];
    let call = 0;
    const surface = createLazySurface(() => attempts[call++].promise);
    const view = render(slot(<surface.Component />));
    await act(async () => attempts[0].reject(new TypeError("Importing a module script failed.")));
    const retry = within(await view.findByTestId("lazy-surface-error")).getByRole("button", {name: "Retry"});
    retry.focus();
    fireEvent.click(retry);
    await act(async () => attempts[1].resolve(LateControls));
    const field = await view.findByTestId("late-field");
    await waitFor(() => expect(document.activeElement).toBe(field));
  });

  it("shows a modal's loading card only after 150 ms, and never when the module loads sooner", async () => {
    vi.useFakeTimers();
    try {
      const slow = deferred<typeof Body>(), fast = deferred<typeof Body>();
      for (const [module, settleAt] of [[slow, 400], [fast, 100]] as const) {
        const surface = createLazySurface(() => module.promise);
        const view = render(<UiLanguageProvider displayLanguage="en"><LazySurfaceBoundary kind="modal" title="Settings" onClose={() => {}}>
          <surface.Component text="mounted" /></LazySurfaceBoundary></UiLanguageProvider>);
        const frame = () => view.queryByTestId("lazy-surface-frame");
        await act(async () => {vi.advanceTimersByTime(settleAt === 100 ? 99 : 149);});
        expect([frame()?.hasAttribute("data-visible"), view.queryByRole("status")]).toEqual([false, null]);
        if (settleAt === 100) {
          await act(async () => {module.resolve(Body);});
          await act(async () => {vi.advanceTimersByTime(400);});
          expect([frame(), view.queryByRole("status"), view.getByTestId("surface-body").textContent]).toEqual([null, null, "mounted"]);
        } else {
          await act(async () => {vi.advanceTimersByTime(1);});
          expect([frame()?.getAttribute("data-visible"), view.getByRole("status").textContent]).toEqual(["true", "Loading Settings…"]);
          await act(async () => {module.resolve(Body);});
        }
        view.unmount();
      }
    } finally {vi.useRealTimers();}
  });

  it("leaves focus where an opening surface put it after Retry", async () => {
    const attempts = [deferred<typeof SelfFocusing>(), deferred<typeof SelfFocusing>()];
    let call = 0;
    const surface = createLazySurface(() => attempts[call++].promise);
    const view = render(slot(<surface.Component />));
    await act(async () => attempts[0].reject(new TypeError("Importing a module script failed.")));
    fireEvent.click(within(await view.findByTestId("lazy-surface-error")).getByRole("button", {name: "Retry"}));
    await act(async () => attempts[1].resolve(SelfFocusing));
    await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("self-focused")));
  });

  it("loads again when a failed slot gets a new target, keeping the slot mounted", async () => {
    const attempts = [deferred<typeof Body>(), deferred<typeof Body>()];
    let call = 0;
    const surface = createLazySurface(() => attempts[call++].promise);
    const target = (resetKey: string) => <UiLanguageProvider displayLanguage="en"><LazySurfaceBoundary kind="panel" title="Chart" resetKey={resetKey}
      onClose={() => {}} onCollapse={() => {}}><surface.Component text={resetKey} /></LazySurfaceBoundary></UiLanguageProvider>;
    const view = render(target("chart-1"));
    await act(async () => attempts[0].reject(new TypeError("Importing a module script failed.")));
    expect(await view.findByTestId("lazy-surface-error")).toBeTruthy();
    view.rerender(target("chart-1"));
    expect(view.getByTestId("lazy-surface-error")).toBeTruthy();
    view.rerender(target("chart-2"));
    expect(view.getByRole("status").textContent).toBe("Loading Chart…");
    await act(async () => attempts[1].resolve(Body));
    expect((await view.findByTestId("surface-body")).textContent).toBe("chart-2");
    expect(call).toBe(2);
  });

  it("starts a new load on the next open when the load failed after its slot was closed", async () => {
    const attempts = [deferred<typeof Body>(), deferred<typeof Body>()];
    let call = 0;
    const surface = createLazySurface(() => attempts[call++].promise);
    const cancelled = render(slot(<surface.Component text="after cancel" />));
    expect(cancelled.getByRole("status").textContent).toBe("Loading Chart…");
    cancelled.unmount();
    await act(async () => attempts[0].reject(new TypeError("Importing a module script failed.")));
    const reopened = render(slot(<surface.Component text="after cancel" />));
    expect(reopened.getByRole("status").textContent).toBe("Loading Chart…");
    await act(async () => attempts[1].resolve(Body));
    expect((await reopened.findByTestId("surface-body")).textContent).toBe("after cancel");
    expect(reopened.queryByTestId("lazy-surface-error")).toBeNull();
    expect(call).toBe(2);
  });

  it("rejects preload with a LazySurfaceLoadError that keeps the import failure", async () => {
    const failure = new TypeError("Importing a module script failed.");
    const surface = createLazySurface(() => Promise.reject(failure));
    const rejection = await surface.preload().catch((error: unknown) => error);
    expect(rejection).toBeInstanceOf(LazySurfaceLoadError);
    expect((rejection as LazySurfaceLoadError).reason).toBe(failure);
  });

  it("leaves errors thrown by the loaded surface to the enclosing error boundary", async () => {
    class Outer extends Component<{children: ReactNode}, {message?: string}> {
      state: {message?: string} = {};
      static getDerivedStateFromError(error: Error) {return {message: error.message};}
      render() {return this.state.message ? <p data-testid="outer-error">{this.state.message}</p> : this.props.children;}
    }
    function Broken(): ReactNode {throw new Error("surface bug");}
    const surface = createLazySurface(() => Promise.resolve(Broken));
    await surface.preload();
    vi.spyOn(console, "error").mockImplementation(() => {});
    const view = render(<Outer>{slot(<surface.Component />)}</Outer>);
    expect(view.getByTestId("outer-error").textContent).toBe("surface bug");
    expect(view.queryByTestId("lazy-surface-error")).toBeNull();
    vi.restoreAllMocks();
  });

  it("uses the display language for the loading and failure lines", async () => {
    const module = deferred<typeof Body>();
    const surface = createLazySurface(() => module.promise);
    const view = render(slot(<surface.Component text="fr" />, {language: "fr"}));
    expect(view.getByRole("status").textContent).toBe("Chargement : Chart…");
    await act(async () => module.reject(new TypeError("failed")));
    expect((await view.findByRole("alert")).textContent).toBe("Impossible de charger « Chart ». Vérifiez votre connexion et réessayez.");
    expect(view.getByRole("button", {name: "Réessayer"})).toBeTruthy();
    expect(view.queryByRole("button", {name: "Fermer"})).toBeNull();
  });
});
