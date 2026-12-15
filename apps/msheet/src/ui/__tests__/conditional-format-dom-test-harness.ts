import {expect} from "vitest";
import {act, fireEvent, waitFor, within} from "@testing-library/react";
import type userEvent from "@testing-library/user-event";
export async function chooseConditionalFormatRule(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  label: string,
) {
  const chooser = within(panel).getByTestId("conditional-format-rule-chooser");
  const familyButton = within(chooser).getByTestId("conditional-format-rule-family-select");
  const optionButton = within(chooser).getByTestId("conditional-format-rule-option-select");

  await user.click(optionButton);
  let option = within(document.body).queryByRole("menuitemradio", { name: label });
  if (!option) {
    await user.click(familyButton);
    let familyMenu = await within(document.body).findByTestId("conditional-format-rule-family-menu");
    const familyLabels = within(familyMenu)
      .getAllByRole("menuitemradio")
      .map((familyOption) => familyOption.textContent ?? "")
      .filter((familyLabel) => familyLabel.length > 0);

    for (const [index, familyLabel] of familyLabels.entries()) {
      if (index > 0) {
        await user.click(familyButton);
        familyMenu = await within(document.body).findByTestId("conditional-format-rule-family-menu");
      }
      await user.click(
        within(familyMenu).getByRole("menuitemradio", { name: familyLabel }),
      );
      await user.click(optionButton);
      option = within(document.body).queryByRole("menuitemradio", { name: label });
      if (option) {
        break;
      }
    }
  }
  expect(option).toBeTruthy();
  await user.click(option!);
}

export async function setConditionalFormatColor(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  buttonName: string,
  inputTestId: string,
  color: string,
) {
  await user.click(within(panel).getByRole("button", { name: buttonName }));
  await act(async () => {
    fireEvent.change(within(panel).getByTestId(inputTestId), {
      target: { value: color },
    });
  });
  // Remembering a custom color is asynchronous and temporarily disables the
  // panel. A subsequent user click must wait until the panel accepts input.
  await waitFor(() => expect(panel.querySelector("fieldset")?.disabled).toBe(false));
}

export async function resetConditionalFormatColor(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  buttonName: string,
) {
  await user.click(within(panel).getByRole("button", { name: buttonName }));
  await user.click(within(panel).getByRole("button", { name: "Reset" }));
}

export async function chooseConditionalFormatDisplayFormat(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  label: string,
) {
  await user.click(within(panel).getByRole("button", { name: /^Number format:/ }));
  await user.click(within(panel).getByRole("menuitemradio", { name: new RegExp(label) }));
}

export async function chooseConditionalFormatFontFamily(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  label: string,
) {
  const picker = within(panel).getByRole("combobox", { name: "Font family" }) as HTMLSelectElement;
  const option = Array.from(picker.options).find((candidate) => candidate.textContent === label);
  expect(option).toBeTruthy();
  await user.selectOptions(picker, option!.value);
}

export async function chooseConditionalFormatTextWrapping(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  label: string,
) {
  await user.click(within(panel).getByRole("button", { name: "Text wrapping" }));
  await user.click(within(panel).getByRole("menuitemradio", { name: label }));
}
