// @vitest-environment jsdom
import {useRef} from "react";
import {act, cleanup, render} from "@testing-library/react";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {FormulaAutocompleteMenu} from "../FormulaAutocompleteMenu";
import {FormulaSignatureHelp} from "../FormulaSignatureHelp";

afterEach(() => {cleanup(); vi.restoreAllMocks();});

let anchorRect = {left: 100, top: 100, right: 400, bottom: 124, width: 300, height: 24};
beforeEach(() => {
  anchorRect = {left: 100, top: 100, right: 400, bottom: 124, width: 300, height: 24};
  const original = Element.prototype.getBoundingClientRect;
  vi.spyOn(Element.prototype, "getBoundingClientRect").mockImplementation(function(this: Element) {
    return (this.tagName === "INPUT" ? anchorRect : original.call(this)) as DOMRect;
  });
});
const move = (left: number, top: number) => {anchorRect = {left, top, right: left + 300, bottom: top + 24, width: 300, height: 24};};

const suggestions = (count: number) => Array.from({length: count}, (_, index) => ({key: `f${index}`, kind: "function" as const, label: `F${index}`, detail: ""}));
const result = (count: number) => ({query: "F", replaceStart: 1, replaceEnd: 2, suggestions: suggestions(count)});

function Editor({children}: {children(anchor: React.RefObject<HTMLInputElement | null>): React.ReactNode}) {
  const anchor = useRef<HTMLInputElement>(null);
  return <div data-testid="scroller"><input ref={anchor} aria-label="Editor" defaultValue="=SUM(F" />{children(anchor)}</div>;
}
const focusEditor = (view: ReturnType<typeof render>) => {
  const editor = view.getByRole("textbox", {name: "Editor"}) as HTMLInputElement;
  act(() => {editor.focus(); editor.setSelectionRange(5, 5);});
  return editor;
};
const position = (element: HTMLElement) => [element.style.left, element.style.top];

it("follows its editor on an ancestor scroll and on window resize, leaving focus and caret in the editor", () => {
  const menu = (count: number, visible = true) => <Editor>{anchor => <FormulaAutocompleteMenu anchorRef={anchor} result={result(count)} activeIndex={0}
    visible={visible} onHover={() => {}} onSelect={() => {}} />}</Editor>;
  const view = render(menu(3)), editor = focusEditor(view), surface = () => view.getByTestId("formula-autocomplete-menu");
  expect(position(surface())).toEqual(["100px", "128px"]);
  expect([surface().style.width, surface().style.maxHeight]).toEqual(["360px", "256px"]);
  move(200, 300);
  act(() => {view.getByTestId("scroller").dispatchEvent(new Event("scroll"));});
  expect(position(surface())).toEqual(["200px", "328px"]);
  move(150, 200);
  act(() => {window.dispatchEvent(new Event("resize"));});
  expect(position(surface())).toEqual(["150px", "228px"]);
  expect(document.activeElement).toBe(editor);
  expect([editor.selectionStart, editor.selectionEnd]).toEqual([5, 5]);
});

it("keeps the side it opened on while suggestions narrow, and chooses again when shown again", () => {
  const menu = (count: number, visible = true) => <Editor>{anchor => <FormulaAutocompleteMenu anchorRef={anchor} result={result(count)} activeIndex={0}
    visible={visible} onHover={() => {}} onSelect={() => {}} />}</Editor>;
  // 132px fit below a 600px-high editor in the 768px jsdom viewport: too little for ten suggestions, enough for one.
  move(100, 600);
  const view = render(menu(10)), surface = () => view.getByTestId("formula-autocomplete-menu");
  expect([...position(surface()), surface().style.maxHeight]).toEqual(["100px", "340px", "256px"]);
  view.rerender(menu(1));
  expect([...position(surface()), surface().style.maxHeight]).toEqual(["100px", "540px", "256px"]);
  view.rerender(menu(1, false));
  expect(view.queryByTestId("formula-autocomplete-menu")).toBeNull();
  view.rerender(menu(1));
  expect([...position(surface()), surface().style.maxHeight]).toEqual(["100px", "628px", "132px"]);
});

it("places signature help against its editor and follows it on ancestor scroll and window resize", () => {
  // A parameter without options: the help is 40px high.
  const help = {functionId: "SUM", sourceName: "SUM", argumentIndex: 0, argumentStart: 5, argumentEnd: 5, activeParameterIndex: 0,
    signature: {functionId: "SUM", displayName: "SUM", parameters: [{id: "number1", label: "number1", optional: false}], repeatableParameterStart: 0}};
  const view = render(<Editor>{anchor => <FormulaSignatureHelp anchorRef={anchor} help={help} visible />}</Editor>);
  const editor = focusEditor(view), surface = () => view.getByTestId("formula-signature-help");
  expect([...position(surface()), surface().style.width]).toEqual(["100px", "128px", "520px"]);
  move(300, 300);
  act(() => {view.getByTestId("scroller").dispatchEvent(new Event("scroll"));});
  expect(position(surface())).toEqual(["300px", "328px"]);
  move(600, 200);
  act(() => {window.dispatchEvent(new Event("resize"));});
  // Clamped to the 1024px viewport: 1024 - 520 - 8.
  expect(position(surface())).toEqual(["496px", "228px"]);
  expect(document.activeElement).toBe(editor);
  expect([editor.selectionStart, editor.selectionEnd]).toEqual([5, 5]);
});
