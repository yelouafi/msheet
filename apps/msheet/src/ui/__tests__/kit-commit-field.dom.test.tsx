// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {useState} from "react";
import {afterEach, describe, expect, it, vi} from "vitest";
import {CommitFieldScopeProvider, createCommitFieldScope, useCommitField, useCommitFieldRegistration, useCommitOnRelease, useDraftBase, useOwnedDraft,
  type CommitFieldScope} from "../kit/use-commit-field";

afterEach(cleanup);

const parseNumber = (text: string) => {
  const value = Number(text);
  return text.trim() && Number.isFinite(value) ? {ok: true as const, value} : {ok: false as const, error: "Enter a number."};
};

function NumberField({value, commit, testId = "field"}: {value: number; commit(value: number): unknown; testId?: string}) {
  const field = useCommitField({value, format: String, parse: parseNumber, commit, failureMessage: "Could not apply."});
  return <label>{testId}
    <input data-testid={testId} {...field.inputProps} />
    {field.error ? <span role="alert" data-testid={`${testId}-error`}>{field.error}</span> : null}
    <span data-testid={`${testId}-dirty`}>{String(field.dirty)}</span>
  </label>;
}

const input = (view: ReturnType<typeof render>, testId = "field") => view.getByTestId(testId) as HTMLInputElement;

describe("useCommitField", () => {
  it("commits the parsed draft on Enter and shows it until the published value catches up", async () => {
    const commit = vi.fn(() => true);
    const view = render(<NumberField value={1} commit={commit} />);
    fireEvent.change(input(view), {target: {value: "42"}});
    expect(view.getByTestId("field-dirty").textContent).toBe("true");
    fireEvent.keyDown(input(view), {key: "Enter"});
    expect(commit.mock.calls).toEqual([[42]]);
    await waitFor(() => expect(view.getByTestId("field-dirty").textContent).toBe("false"));
    expect(input(view).value).toBe("42");
    view.rerender(<NumberField value={42} commit={commit} />);
    expect(input(view).value).toBe("42");
    view.rerender(<NumberField value={7} commit={commit} />);
    expect(input(view).value).toBe("7");
  });

  it("commits on blur", async () => {
    const commit = vi.fn(() => true);
    const view = render(<NumberField value={1} commit={commit} />);
    fireEvent.change(input(view), {target: {value: "3"}});
    fireEvent.blur(input(view));
    expect(commit.mock.calls).toEqual([[3]]);
  });

  it("reverts the draft on Escape without dispatching, and leaves Escape to others when clean", () => {
    const commit = vi.fn(() => true), outer = vi.fn();
    const view = render(<div onKeyDown={event => outer(event.key)}><NumberField value={5} commit={commit} /></div>);
    fireEvent.change(input(view), {target: {value: "8"}});
    fireEvent.keyDown(input(view), {key: "Escape"});
    expect(input(view).value).toBe("5");
    expect(view.getByTestId("field-dirty").textContent).toBe("false");
    expect(outer.mock.calls).toEqual([]);
    fireEvent.blur(input(view));
    fireEvent.keyDown(input(view), {key: "Escape"});
    expect(outer.mock.calls).toEqual([["Escape"]]);
    expect(commit).not.toHaveBeenCalled();
  });

  it("dispatches nothing when the draft equals the published text", () => {
    const commit = vi.fn(() => true);
    const view = render(<NumberField value={5} commit={commit} />);
    fireEvent.change(input(view), {target: {value: "50"}});
    fireEvent.change(input(view), {target: {value: "5"}});
    expect(view.getByTestId("field-dirty").textContent).toBe("true");
    fireEvent.keyDown(input(view), {key: "Enter"});
    expect(commit).not.toHaveBeenCalled();
    expect(view.getByTestId("field-dirty").textContent).toBe("false");
  });

  it("keeps an invalid draft with an inline error and dispatches nothing", () => {
    const commit = vi.fn(() => true);
    const view = render(<NumberField value={5} commit={commit} />);
    fireEvent.change(input(view), {target: {value: "abc"}});
    fireEvent.keyDown(input(view), {key: "Enter"});
    fireEvent.blur(input(view));
    expect(commit).not.toHaveBeenCalled();
    expect(input(view).value).toBe("abc");
    expect(input(view).getAttribute("aria-invalid")).toBe("true");
    expect(view.getByTestId("field-error").textContent).toBe("Enter a number.");
    fireEvent.change(input(view), {target: {value: "9"}});
    fireEvent.keyDown(input(view), {key: "Enter"});
    expect(commit.mock.calls).toEqual([[9]]);
    expect(view.queryByRole("alert")).toBeNull();
  });

  it("keeps the draft and shows the failure when the commit throws or rejects, and retries", async () => {
    const commit = vi.fn<(value: number) => unknown>(() => {throw new Error("Sheet is protected.");});
    const view = render(<NumberField value={5} commit={commit} />);
    fireEvent.change(input(view), {target: {value: "6"}});
    fireEvent.blur(input(view));
    expect(view.getByTestId("field-error").textContent).toBe("Sheet is protected.");
    expect(input(view).value).toBe("6");
    commit.mockImplementationOnce(() => Promise.reject(new Error("The workbook changed.")));
    fireEvent.blur(input(view));
    await waitFor(() => expect(view.getByTestId("field-error").textContent).toBe("The workbook changed."));
    expect(view.getByTestId("field-dirty").textContent).toBe("true");
    commit.mockImplementationOnce(() => Promise.reject("opaque"));
    fireEvent.keyDown(input(view), {key: "Enter"});
    await waitFor(() => expect(view.getByTestId("field-error").textContent).toBe("Could not apply."));
    commit.mockImplementationOnce(() => Promise.resolve(true));
    fireEvent.blur(input(view));
    await waitFor(() => expect(view.queryByRole("alert")).toBeNull());
    expect(commit.mock.calls).toEqual([[6], [6], [6], [6]]);
  });

  it("shows the published value again when the commit reports nothing changed", async () => {
    const view = render(<NumberField value={5} commit={() => Promise.resolve(false)} />);
    fireEvent.change(input(view), {target: {value: "5.0"}});
    fireEvent.keyDown(input(view), {key: "Enter"});
    await waitFor(() => expect(input(view).value).toBe("5"));
    expect(view.getByTestId("field-dirty").textContent).toBe("false");
  });

  it("dispatches a pending draft once when blur and Enter race", async () => {
    let resolve!: (value: boolean) => void;
    const commit = vi.fn(() => new Promise<boolean>(done => {resolve = done;}));
    const view = render(<NumberField value={1} commit={commit} />);
    fireEvent.change(input(view), {target: {value: "2"}});
    fireEvent.blur(input(view));
    fireEvent.keyDown(input(view), {key: "Enter"});
    expect(commit).toHaveBeenCalledOnce();
    await act(async () => resolve(true));
    expect(view.getByTestId("field-dirty").textContent).toBe("false");
  });

  it("commits nothing on unmount", () => {
    const committed: number[] = [];
    const view = render(<NumberField value={1} commit={value => committed.push(value)} />);
    fireEvent.change(input(view), {target: {value: "2"}});
    expect(view.getByTestId("field-dirty").textContent).toBe("true");
    view.unmount();
    expect(committed).toEqual([]);
  });
});

describe("commit field scope", () => {
  function Panel({scope, commitA, commitB}: {scope: CommitFieldScope; commitA(value: number): unknown; commitB(value: number): unknown}) {
    return <CommitFieldScopeProvider value={scope}>
      <NumberField testId="a" value={1} commit={commitA} />
      <NumberField testId="b" value={2} commit={commitB} />
    </CommitFieldScopeProvider>;
  }

  it("reports dirty changes, finds fields by element and flushes every dirty field in order", async () => {
    const changes: boolean[] = [], order: string[] = [];
    const scope = createCommitFieldScope(dirty => changes.push(dirty));
    const view = render(<Panel scope={scope} commitA={value => order.push(`a${value}`)} commitB={value => order.push(`b${value}`)} />);
    fireEvent.change(input(view, "b"), {target: {value: "20"}});
    fireEvent.change(input(view, "a"), {target: {value: "10"}});
    expect(changes).toEqual([true]);
    expect(scope.isDirty()).toBe(true);
    expect(scope.fieldFor(input(view, "a"))?.isDirty()).toBe(true);
    expect(scope.fieldFor(document.body)).toBeUndefined();
    let flushed: boolean | undefined;
    await act(async () => {flushed = await scope.flush();});
    expect(flushed).toBe(true);
    expect(order).toEqual(["a10", "b20"]);
    expect(changes).toEqual([true, false]);
  });

  it("does not flush clean an invalid field, and revertAll clears it and the blocked state", async () => {
    const changes: boolean[] = [];
    const scope = createCommitFieldScope(dirty => changes.push(dirty));
    const commitA = vi.fn(() => true);
    const view = render(<Panel scope={scope} commitA={commitA} commitB={() => true} />);
    fireEvent.change(input(view, "a"), {target: {value: "x"}});
    let flushed: boolean | undefined;
    await act(async () => {flushed = await scope.flush();});
    expect(flushed).toBe(false);
    expect(commitA).not.toHaveBeenCalled();
    scope.setBlocked(true);
    expect(scope.blocked()).toBe(true);
    act(() => scope.revertAll());
    expect(input(view, "a").value).toBe("1");
    expect(scope.blocked()).toBe(false);
    expect(changes).toEqual([true, false]);
  });

  it("reports clean when a dirty field unmounts, without committing it", () => {
    const changes: boolean[] = [], commit = vi.fn(() => true);
    const scope = createCommitFieldScope(dirty => changes.push(dirty));
    const view = render(<CommitFieldScopeProvider value={scope}><NumberField value={1} commit={commit} /></CommitFieldScopeProvider>);
    fireEvent.change(input(view), {target: {value: "2"}});
    view.rerender(<CommitFieldScopeProvider value={scope}>{null}</CommitFieldScopeProvider>);
    expect(changes).toEqual([true, false]);
    expect(commit).not.toHaveBeenCalled();
  });

  it("registers other draft holders", async () => {
    const scope = createCommitFieldScope(), commit = vi.fn(async () => true);
    function Holder({dirty}: {dirty: boolean}) {
      useCommitFieldRegistration({element: () => null, isDirty: () => dirty, commit, revert: () => {}}, dirty);
      return null;
    }
    const view = render(<CommitFieldScopeProvider value={scope}><Holder dirty={false} /></CommitFieldScopeProvider>);
    expect(scope.isDirty()).toBe(false);
    view.rerender(<CommitFieldScopeProvider value={scope}><Holder dirty /></CommitFieldScopeProvider>);
    expect(scope.isDirty()).toBe(true);
    await scope.flush();
    expect(commit).toHaveBeenCalledOnce();
  });
});

describe("useCommitOnRelease", () => {
  function Slider({value, commit}: {value: number; commit(value: number): unknown}) {
    const gesture = useCommitOnRelease({value, commit});
    return <input type="range" data-testid="slider" min={0} max={100} value={gesture.value}
      onChange={event => gesture.change(Number(event.target.value))} onPointerUp={gesture.release} onKeyUp={gesture.release} />;
  }

  it("previews a drag locally and commits once with the last value on release", () => {
    const commit = vi.fn(() => true);
    const view = render(<Slider value={10} commit={commit} />);
    const slider = view.getByTestId("slider") as HTMLInputElement;
    for (const value of ["20", "30", "45"]) fireEvent.change(slider, {target: {value}});
    expect(slider.value).toBe("45");
    expect(commit).not.toHaveBeenCalled();
    fireEvent.pointerUp(slider);
    expect(commit.mock.calls).toEqual([[45]]);
    fireEvent.pointerUp(slider);
    fireEvent.keyUp(slider, {key: "Tab"});
    expect(commit).toHaveBeenCalledOnce();
  });

  it("dispatches a gesture once while its commit is in flight, then shows the published value", async () => {
    let resolve!: (value: boolean) => void;
    const calls: number[] = [];
    const commit = (value: number) => {calls.push(value); return new Promise<boolean>(done => {resolve = done;});};
    function Released({value}: {value: number}) {
      const gesture = useCommitOnRelease({value, commit});
      return <input type="range" data-testid="slider" min={0} max={100} value={gesture.value}
        onChange={event => gesture.change(Number(event.target.value))} onPointerUp={gesture.release} onKeyUp={gesture.release} onBlur={gesture.release} />;
    }
    const view = render(<Released value={10} />);
    const slider = view.getByTestId("slider") as HTMLInputElement;
    fireEvent.change(slider, {target: {value: "45"}});
    fireEvent.pointerUp(slider); fireEvent.blur(slider); fireEvent.keyUp(slider, {key: "ArrowRight"});
    expect(calls).toEqual([45]);
    expect(slider.value).toBe("45");
    await act(async () => resolve(true));
    view.rerender(<Released value={45} />);
    expect(slider.value).toBe("45");
    view.rerender(<Released value={10} />);
    expect(slider.value).toBe("10");
    expect(calls).toEqual([45]);
  });
});

describe("useCommitField after commit", () => {
  it("follows the published value after an undo and a redo", async () => {
    const view = render(<NumberField value={1} commit={() => true} />);
    fireEvent.change(input(view), {target: {value: "42"}});
    fireEvent.keyDown(input(view), {key: "Enter"});
    await waitFor(() => expect(view.getByTestId("field-dirty").textContent).toBe("false"));
    view.rerender(<NumberField value={42} commit={() => true} />);
    expect(input(view).value).toBe("42");
    // Undo publishes the value from before the commit again.
    view.rerender(<NumberField value={1} commit={() => true} />);
    expect(input(view).value).toBe("1");
    view.rerender(<NumberField value={42} commit={() => true} />);
    expect(input(view).value).toBe("42");
  });

  it("follows an undo published while the commit was still settling", async () => {
    let resolve!: (value: unknown) => void;
    const commit = () => new Promise(done => {resolve = done;});
    const view = render(<NumberField value={1} commit={commit} />);
    fireEvent.change(input(view), {target: {value: "42"}});
    fireEvent.blur(input(view));
    // The commit publishes, and an undo publishes the prior value again, before the commit's promise settles.
    view.rerender(<NumberField value={42} commit={commit} />);
    expect(input(view).value).toBe("42");
    view.rerender(<NumberField value={1} commit={commit} />);
    await act(async () => resolve(true));
    expect(view.getByTestId("field-dirty").textContent).toBe("false");
    expect(input(view).value).toBe("1");
    view.rerender(<NumberField value={42} commit={commit} />);
    expect(input(view).value).toBe("42");
  });

  it("stays clean on the published value when a commit rejects after Escape reverted it", async () => {
    let reject!: (error: Error) => void;
    const view = render(<NumberField value={5} commit={() => new Promise((_resolve, fail) => {reject = fail;})} />);
    fireEvent.change(input(view), {target: {value: "6"}});
    fireEvent.keyDown(input(view), {key: "Enter"});
    fireEvent.keyDown(input(view), {key: "Escape"});
    expect(input(view).value).toBe("5");
    await act(async () => reject(new Error("The workbook changed.")));
    expect(input(view).value).toBe("5");
    expect(view.getByTestId("field-dirty").textContent).toBe("false");
    expect(view.queryByRole("alert")).toBeNull();
  });
});

describe("useOwnedDraft", () => {
  function Owned({owner, initial}: {owner: string; initial: string}) {
    const [value, setValue, reset, dirty] = useOwnedDraft(owner, initial);
    return <><input data-testid="owned" value={value} onChange={event => setValue(event.target.value)} />
      <span data-testid="owned-dirty">{String(dirty)}</span><button type="button" onClick={reset}>reset</button></>;
  }

  it("drops the draft when the owner changes and falls back to the initial value", () => {
    const view = render(<Owned owner="pivot-1" initial="Report" />);
    fireEvent.change(view.getByTestId("owned"), {target: {value: "Draft"}});
    view.rerender(<Owned owner="pivot-1" initial="Report 2" />);
    expect((view.getByTestId("owned") as HTMLInputElement).value).toBe("Draft");
    expect(view.getByTestId("owned-dirty").textContent).toBe("true");
    view.rerender(<Owned owner="pivot-2" initial="Other" />);
    expect((view.getByTestId("owned") as HTMLInputElement).value).toBe("Other");
    expect(view.getByTestId("owned-dirty").textContent).toBe("false");
    view.rerender(<Owned owner="pivot-1" initial="Report" />);
    expect((view.getByTestId("owned") as HTMLInputElement).value).toBe("Report");
    fireEvent.change(view.getByTestId("owned"), {target: {value: "Again"}});
    fireEvent.click(view.getByRole("button", {name: "reset"}));
    expect((view.getByTestId("owned") as HTMLInputElement).value).toBe("Report");
  });
});

describe("useDraftBase", () => {
  function Based({revision, commit}: {revision: number; commit(text: string, revision: number): unknown}) {
    const field = useCommitField({value: "A", format: text => text, parse: text => ({ok: true, value: text}),
      commit: (text: string): unknown => commit(text, base), failureMessage: "x"});
    const base: number = useDraftBase(field.dirty, revision);
    return <><input data-testid="based" {...field.inputProps} /><span data-testid="base">{base}</span></>;
  }

  it("keeps the revision the draft began on until the field is clean again", async () => {
    const commit = vi.fn(() => true);
    const view = render(<Based revision={1} commit={commit} />);
    fireEvent.change(view.getByTestId("based"), {target: {value: "B"}});
    view.rerender(<Based revision={2} commit={commit} />);
    expect(view.getByTestId("base").textContent).toBe("1");
    await act(async () => {fireEvent.keyDown(view.getByTestId("based"), {key: "Enter"});});
    expect(commit.mock.calls).toEqual([["B", 1]]);
    view.rerender(<Based revision={3} commit={commit} />);
    expect(view.getByTestId("base").textContent).toBe("3");
    fireEvent.change(view.getByTestId("based"), {target: {value: "C"}});
    fireEvent.keyDown(view.getByTestId("based"), {key: "Escape"});
    view.rerender(<Based revision={4} commit={commit} />);
    expect(view.getByTestId("base").textContent).toBe("4");
    fireEvent.change(view.getByTestId("based"), {target: {value: "D"}});
    await act(async () => {fireEvent.keyDown(view.getByTestId("based"), {key: "Enter"});});
    expect(commit.mock.calls).toEqual([["B", 1], ["D", 4]]);
  });
});

it("keeps state per field instance (sanity: two fields do not share drafts)", () => {
  function Two() {
    const [value] = useState(3);
    return <><NumberField testId="x" value={value} commit={() => true} /><NumberField testId="y" value={value} commit={() => true} /></>;
  }
  const view = render(<Two />);
  fireEvent.change(input(view, "x"), {target: {value: "4"}});
  expect(input(view, "y").value).toBe("3");
});
