import { useEffect, useRef, type ReactNode } from "react";
import type { DisplayLanguageSetting } from "./display-language";
import { resolveDisplayLanguage } from "./display-language";
import type { FormulaSignatureHelpResult } from "./spreadsheet-ui-session";
import { getUiMessage } from "./ui-messages";

const HELP_MIN_HEIGHT = 40;
const HELP_OPTIONS_MAX_HEIGHT = 208;
const HELP_OPTION_ROW_HEIGHT = 32;

type FormulaSignatureOption = ReturnType<typeof getActiveParameterOptions>[number];

interface FormulaSignatureHelpContentProps {
  activeOptionIndex: number;
  argumentSeparator: string;
  displayLanguage?: DisplayLanguageSetting;
  help: FormulaSignatureHelpResult;
  onHoverOption?: (index: number) => void;
  onSelectOption?: (value: string) => void;
}

export function getActiveParameterOptions(
  help: FormulaSignatureHelpResult,
) {
  if (help.activeParameterIndex === null) return [];
  return help.signature.parameters[help.activeParameterIndex]?.options ?? [];
}

export function getFormulaSignatureHelpContentHeight(help: FormulaSignatureHelpResult): number {
  const options = getActiveParameterOptions(help);
  if (options.length === 0) return HELP_MIN_HEIGHT;

  return HELP_MIN_HEIGHT + 12 + Math.min(
    HELP_OPTIONS_MAX_HEIGHT,
    (options.length * HELP_OPTION_ROW_HEIGHT) + 8,
  );
}

export function getFormulaSignatureSelectedOptionIndex(
  help: FormulaSignatureHelpResult,
  activeOptionIndex: number,
): number {
  const activeParameterOptions = getActiveParameterOptions(help);
  if (activeParameterOptions.length === 0) return -1;
  return Math.max(0, Math.min(activeOptionIndex, activeParameterOptions.length - 1));
}

function getOptionAnnotationLabel(
  annotation: NonNullable<FormulaSignatureOption["annotation"]>,
  displayLanguage?: DisplayLanguageSetting,
): string {
  const uiLanguage = resolveDisplayLanguage({ displayLanguage });
  switch (annotation) {
    case "ignore_hidden_rows":
      return getUiMessage(uiLanguage, "signature.option.ignoreHiddenRows");
  }
}

function formatOptionLabel(
  option: FormulaSignatureOption,
  displayLanguage?: DisplayLanguageSetting,
): string {
  if (!option.annotation) return option.label;
  return `${option.label} (${getOptionAnnotationLabel(option.annotation, displayLanguage)})`;
}

function renderParameterLabel(
  label: string,
  parameterIndex: number,
  isOptional: boolean,
  isActive: boolean,
): ReactNode {
  return (
    <span key={parameterIndex}>
      {isOptional ? <span>[</span> : null}
      <span
        data-testid={`formula-signature-parameter-${parameterIndex}`}
        aria-current={isActive ? "true" : undefined}
        className={isActive ? "font-semibold text-accent-hover" : ""}
      >
        {label}
      </span>
      {isOptional ? <span>]</span> : null}
    </span>
  );
}

function renderSignatureParameters(
  help: FormulaSignatureHelpResult,
  argumentSeparator: string,
): ReactNode[] {
  const nodes: ReactNode[] = [];
  const { parameters, repeatableParameterStart } = help.signature;
  const separator = `${argumentSeparator} `;

  const appendParameterSequence = (start: number, end: number) => {
    for (let index = start; index < end; index += 1) {
      if (nodes.length > 0) nodes.push(<span key={`separator-${index}`}>{separator}</span>);
      const parameter = parameters[index]!;
      nodes.push(renderParameterLabel(
        parameter.label,
        index,
        parameter.optional,
        help.activeParameterIndex === index,
      ));
    }
  };

  if (repeatableParameterStart === null) {
    appendParameterSequence(0, parameters.length);
    return nodes;
  }

  appendParameterSequence(0, repeatableParameterStart);

  const repeatingParameters = parameters.slice(repeatableParameterStart);
  if (repeatingParameters.length === 0) {
    if (nodes.length > 0) nodes.push(<span key="ellipsis-separator">{separator}</span>);
    nodes.push(<span key="ellipsis">...</span>);
    return nodes;
  }

  if (nodes.length > 0) nodes.push(<span key="repeatable-separator">{separator}</span>);
  const allOptional = repeatingParameters.every((parameter) => parameter.optional);
  if (allOptional) nodes.push(<span key="repeatable-open">[</span>);
  repeatingParameters.forEach((parameter, offset) => {
    if (offset > 0) {
      nodes.push(<span key={`repeatable-inner-separator-${offset}`}>{separator}</span>);
    }
    const parameterIndex = repeatableParameterStart + offset;
    nodes.push(renderParameterLabel(
      parameter.label,
      parameterIndex,
      false,
      help.activeParameterIndex === parameterIndex,
    ));
  });
  if (allOptional) nodes.push(<span key="repeatable-close">]</span>);
  nodes.push(<span key="repeatable-ellipsis">{`${separator}...`}</span>);

  return nodes;
}

export function FormulaSignatureHelpContent({
  activeOptionIndex,
  argumentSeparator,
  displayLanguage,
  help,
  onHoverOption,
  onSelectOption,
}: FormulaSignatureHelpContentProps) {
  const optionsRef = useRef<HTMLDivElement | null>(null);
  const activeParameterOptions = getActiveParameterOptions(help);
  const selectedOptionIndex = getFormulaSignatureSelectedOptionIndex(help, activeOptionIndex);

  useEffect(() => {
    const container = optionsRef.current;
    if (!container || selectedOptionIndex < 0) return;

    const activeOption = container.querySelector<HTMLElement>(
      `[data-option-index="${selectedOptionIndex}"]`,
    );
    if (typeof activeOption?.scrollIntoView === "function") {
      activeOption.scrollIntoView({ block: "nearest" });
    }
  }, [selectedOptionIndex]);

  return (
    <>
      <span className="font-semibold text-accent-hover">{help.signature.displayName}</span>
      <span>(</span>
      {renderSignatureParameters(help, argumentSeparator)}
      <span>)</span>
      {activeParameterOptions.length > 0 ? (
        <div
          ref={optionsRef}
          data-testid="formula-signature-options"
          role="listbox"
          aria-label={getUiMessage(resolveDisplayLanguage({ displayLanguage }), "signature.options")}
          className="mt-2 max-h-[208px] overflow-y-auto rounded border border-border bg-surface-muted p-1"
        >
          {activeParameterOptions.map((option, index) => {
            const isActive = index === selectedOptionIndex;
            return (
              <button
                key={option.value}
                type="button"
                role="option"
                aria-selected={isActive}
                data-option-index={index}
                data-testid={`formula-signature-option-${option.value}`}
                className={`flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-control ${
                  isActive ? "bg-accent-subtle text-accent-hover" : "text-fg-secondary hover:bg-surface"
                }`}
                onMouseDown={(event) => {
                  event.preventDefault();
                }}
                onMouseEnter={() => {
                  onHoverOption?.(index);
                }}
                onClick={() => {
                  onSelectOption?.(option.value);
                }}
              >
                <span className="shrink-0 font-mono text-caption font-semibold text-accent-hover">
                  {option.value}
                </span>
                <span className="min-w-0 truncate">{formatOptionLabel(option, displayLanguage)}</span>
              </button>
            );
          })}
        </div>
      ) : null}
    </>
  );
}
