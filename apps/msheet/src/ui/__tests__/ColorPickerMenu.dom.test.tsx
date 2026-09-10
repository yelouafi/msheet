// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {ColorPickerMenu} from "../color-picker-menu";
afterEach(cleanup);
it("keeps a failed custom-color edit retryable without remembering an unapplied color", async () => {
  let reject!: (error: Error) => void;
  const pending = new Promise<boolean>((_resolve, fail) => {reject = fail;});
  const onChange = vi.fn().mockReturnValueOnce(pending).mockResolvedValue(true);
  const remember = vi.fn().mockResolvedValue(true), close = vi.fn();
  const view = render(<ColorPickerMenu id="colors" menuLabel="Fill colors" getSwatchAriaLabel={color => color}
    moreColorsInputLabel="Custom fill" moreColorsLabel="More colors" customColorsLabel="Custom colors" resetLabel="Reset"
    moreColorsInputTestId="custom-fill" normalizedColor={undefined} defaultColor="#ffffff" customColors={[]}
    placement="bottom" layout={{left: 0, top: 0, width: 300}} onChange={onChange} onClose={close} onRememberCustomColor={remember} />);
  fireEvent.change(view.getByTestId("custom-fill"), {target: {value: "#ff8800"}});
  expect(onChange).toHaveBeenCalledWith("#ff8800"); expect(remember).not.toHaveBeenCalled(); expect(close).not.toHaveBeenCalled();
  await act(async () => reject(Error("The chart changed. Try again.")));
  expect(view.getByRole("alert").textContent).toContain("The chart changed");
  expect(remember).not.toHaveBeenCalled(); expect(close).not.toHaveBeenCalled();
  fireEvent.change(view.getByTestId("custom-fill"), {target: {value: "#ff8801"}});
  await waitFor(() => expect(close).toHaveBeenCalledOnce());
  expect(remember).toHaveBeenCalledExactlyOnceWith("#ff8801"); expect(view.queryByRole("alert")).toBeNull();
});
it("closes normally when the chosen color is already applied", async () => {
  const onChange = vi.fn().mockResolvedValue(false), remember = vi.fn(), close = vi.fn();
  const view = render(<ColorPickerMenu id="colors" menuLabel="Fill colors" getSwatchAriaLabel={color => color}
    moreColorsInputLabel="Custom fill" moreColorsLabel="More colors" customColorsLabel="Custom colors" resetLabel="Reset"
    moreColorsInputTestId="custom-fill" normalizedColor="#4285f4" defaultColor="#ffffff" customColors={[]}
    placement="bottom" layout={{left: 0, top: 0, width: 300}} onChange={onChange} onClose={close} onRememberCustomColor={remember} />);
  fireEvent.click(view.getByRole("menuitemradio", {name: "#4285f4"}));
  await waitFor(() => expect(close).toHaveBeenCalledOnce());
  expect(onChange).toHaveBeenCalledExactlyOnceWith("#4285f4"); expect(remember).not.toHaveBeenCalled();
  expect(view.queryByRole("alert")).toBeNull();
});
