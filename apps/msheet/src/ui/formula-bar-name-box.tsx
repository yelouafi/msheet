import { useEffect, useState } from "react";
import type { SpreadsheetNameBoxCommitResult } from "./spreadsheet-ui-session";

interface FormulaBarNameBoxProps {
  commitNameBoxValue: (value: string) => SpreadsheetNameBoxCommitResult;
  isEditing: boolean;
  nameBoxDisplay: string;
}

export function FormulaBarNameBox({
  commitNameBoxValue: commitNameBoxCommand,
  isEditing,
  nameBoxDisplay,
}: FormulaBarNameBoxProps) {
  const [isNameBoxFocused, setIsNameBoxFocused] = useState(false);
  const [isNameBoxInvalid, setIsNameBoxInvalid] = useState(false);
  const [nameBoxValue, setNameBoxValue] = useState(nameBoxDisplay);

  useEffect(() => {
    if (isNameBoxFocused) return;
    setNameBoxValue(nameBoxDisplay);
    setIsNameBoxInvalid(false);
  }, [isNameBoxFocused, nameBoxDisplay]);

  const resetNameBox = () => {
    setNameBoxValue(nameBoxDisplay);
    setIsNameBoxInvalid(false);
  };

  const commitDraftValue = (
    nextValue: string,
    preserveInvalidState: boolean,
  ): boolean => {
    const result = commitNameBoxCommand(nextValue);
    if (result.ok) {
      setIsNameBoxInvalid(false);
      return true;
    }

    if (preserveInvalidState) {
      setIsNameBoxInvalid(true);
      return false;
    }

    resetNameBox();
    return false;
  };

  return (
    <input
      data-testid="active-cell-label"
      aria-label="Name box"
      aria-invalid={isNameBoxInvalid ? "true" : undefined}
      className={`h-7 w-[96px] self-start border-r bg-gray-50 px-2 text-center text-[13px] font-medium outline-none transition-colors ${
        isNameBoxInvalid ? "border-red-400 text-red-700" : "border-gray-300 focus:bg-white"
      } ${isEditing ? "cursor-default text-gray-400" : "text-gray-700"}`}
      disabled={isEditing}
      spellCheck={false}
      title={isEditing ? "Finish editing before using the name box" : "Type a cell reference, range, or name"}
      value={nameBoxValue}
      onChange={(event) => {
        setNameBoxValue(event.target.value);
        setIsNameBoxInvalid(false);
      }}
      onFocus={(event) => {
        setIsNameBoxFocused(true);
        setIsNameBoxInvalid(false);
        requestAnimationFrame(() => event.currentTarget.select());
      }}
      onBlur={(event) => {
        setIsNameBoxFocused(false);
        if (nameBoxValue !== nameBoxDisplay) {
          commitDraftValue(event.currentTarget.value, false);
        }
      }}
      onKeyDown={(event) => {
        if (event.key === "Enter") {
          event.preventDefault();
          if (commitDraftValue(event.currentTarget.value, true)) {
            event.currentTarget.blur();
          } else {
            requestAnimationFrame(() => event.currentTarget.select());
          }
          return;
        }

        if (event.key === "Escape") {
          event.preventDefault();
          resetNameBox();
          event.currentTarget.blur();
        }
      }}
    />
  );
}
