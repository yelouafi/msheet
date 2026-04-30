import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type ReactNode,
  type RefObject,
} from "react";
import { createPortal } from "react-dom";
import type { FormulaSignatureHelpResult } from "@msheet/workbook/formula/signature-help";
import type { FormulaAutocompleteMenuPlacement } from "./FormulaAutocompleteMenu";
import type { DisplayLanguageSetting } from "./display-language";
import { resolveDisplayLanguage } from "./display-language";
import { getUiMessage } from "./ui-i18n";

const HELP_MAX_WIDTH = 520;
const HELP_MIN_WIDTH = 220;
const HELP_MIN_HEIGHT = 40;
const HELP_OFFSET = 4;
const VIEWPORT_PADDING = 8;
const HELP_OPTIONS_MAX_HEIGHT = 208;
const HELP_OPTION_ROW_HEIGHT = 32;

interface HelpLayout {
  left: number;
  top: number;
  width: number;
}

interface FormulaSignatureHelpProps {
  anchorRef: RefObject<HTMLElement | null>;
  help: FormulaSignatureHelpResult | null;
  visible: boolean;
  preferredPlacement?: FormulaAutocompleteMenuPlacement | null;
  argumentSeparator?: string;
  displayLanguage?: DisplayLanguageSetting;
  activeOptionIndex?: number;
  onHoverOption?: (index: number) => void;
  onSelectOption?: (value: string) => void;
}

function getPreferredPlacement(
  anchor: HTMLElement,
  preferredPlacement: FormulaAutocompleteMenuPlacement | null,
  contentHeight: number,
): FormulaAutocompleteMenuPlacement {
  const rect = anchor.getBoundingClientRect();
  const availableBelow = Math.max(0, window.innerHeight - rect.bottom - VIEWPORT_PADDING);
  const availableAbove = Math.max(0, rect.top - VIEWPORT_PADDING);

  if (preferredPlacement === "above" && availableAbove >= contentHeight + HELP_OFFSET) {
    return "above";
  }
  if (preferredPlacement === "below" && availableBelow >= contentHeight + HELP_OFFSET) {
    return "below";
  }

  return availableBelow >= contentHeight || availableBelow >= availableAbove
    ? "below"
    : "above";
}

function computeLayout(
  anchor: HTMLElement,
  placement: FormulaAutocompleteMenuPlacement,
  contentHeight: number,
): HelpLayout {
  const rect = anchor.getBoundingClientRect();
  const width = Math.min(HELP_MAX_WIDTH, Math.max(HELP_MIN_WIDTH, window.innerWidth - (VIEWPORT_PADDING * 2)));
  const left = Math.min(
    window.innerWidth - width - VIEWPORT_PADDING,
    Math.max(VIEWPORT_PADDING, rect.left),
  );
  const top = placement === "above"
    ? Math.max(VIEWPORT_PADDING, rect.top - contentHeight - HELP_OFFSET)
    : Math.min(window.innerHeight - contentHeight - VIEWPORT_PADDING, rect.bottom + HELP_OFFSET);

  return { left, top, width };
}

function getActiveParameterOptions(
  help: FormulaSignatureHelpResult,
) {
  if (help.activeParameterIndex === null) return [];
  return help.signature.parameters[help.activeParameterIndex]?.options ?? [];
}

function getHelpContentHeight(help: FormulaSignatureHelpResult): number {
  const options = getActiveParameterOptions(help);
  if (options.length === 0) return HELP_MIN_HEIGHT;

  return HELP_MIN_HEIGHT + 12 + Math.min(
    HELP_OPTIONS_MAX_HEIGHT,
    (options.length * HELP_OPTION_ROW_HEIGHT) + 8,
  );
}

function getOptionAnnotationLabel(
  annotation: NonNullable<ReturnType<typeof getActiveParameterOptions>[number]["annotation"]>,
  displayLanguage?: DisplayLanguageSetting,
): string {
  const uiLanguage = resolveDisplayLanguage({ displayLanguage });
  switch (annotation) {
    case "ignore_hidden_rows":
      return getUiMessage(uiLanguage, "signature.option.ignoreHiddenRows");
  }
}

function formatOptionLabel(
  option: ReturnType<typeof getActiveParameterOptions>[number],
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
        className={isActive ? "font-semibold text-blue-700" : ""}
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

export function FormulaSignatureHelp({
  anchorRef,
  help,
  visible,
  preferredPlacement = null,
  argumentSeparator = ",",
  displayLanguage,
  activeOptionIndex = -1,
  onHoverOption,
  onSelectOption,
}: FormulaSignatureHelpProps) {
  const [layout, setLayout] = useState<HelpLayout | null>(null);
  const optionsRef = useRef<HTMLDivElement | null>(null);
  const activeParameterOptions = help ? getActiveParameterOptions(help) : [];
  const selectedOptionIndex = activeParameterOptions.length === 0
    ? -1
    : Math.max(0, Math.min(activeOptionIndex, activeParameterOptions.length - 1));

  useLayoutEffect(() => {
    if (!visible || !help || typeof window === "undefined") {
      setLayout(null);
      return;
    }

    const updateLayout = () => {
      const anchor = anchorRef.current;
      if (!anchor) {
        setLayout(null);
        return;
      }

      const contentHeight = getHelpContentHeight(help);
      const placement = getPreferredPlacement(anchor, preferredPlacement, contentHeight);
      setLayout(computeLayout(anchor, placement, contentHeight));
    };

    updateLayout();
    window.addEventListener("resize", updateLayout);
    window.addEventListener("scroll", updateLayout, true);

    let resizeObserver: ResizeObserver | null = null;
    if ("ResizeObserver" in window && anchorRef.current) {
      resizeObserver = new ResizeObserver(updateLayout);
      resizeObserver.observe(anchorRef.current);
    }

    return () => {
      window.removeEventListener("resize", updateLayout);
      window.removeEventListener("scroll", updateLayout, true);
      resizeObserver?.disconnect();
    };
  }, [anchorRef, help, preferredPlacement, visible]);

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

  if (!visible || !help || !layout || typeof document === "undefined") {
    return null;
  }

  return createPortal(
    <div
      data-testid="formula-signature-help"
      role="note"
      aria-label="Function signature"
      className="fixed z-[55] max-w-[520px] rounded-md border border-gray-300 bg-white px-3 py-2 text-[12px] leading-5 text-gray-600 shadow-md"
      style={{
        left: `${layout.left}px`,
        top: `${layout.top}px`,
        width: `${layout.width}px`,
      }}
    >
      <span className="font-semibold text-blue-700">{help.signature.displayName}</span>
      <span>(</span>
      {renderSignatureParameters(help, argumentSeparator)}
      <span>)</span>
      {activeParameterOptions.length > 0 ? (
        <div
          ref={optionsRef}
          data-testid="formula-signature-options"
          role="listbox"
          aria-label={getUiMessage(resolveDisplayLanguage({ displayLanguage }), "signature.options")}
          className="mt-2 max-h-[208px] overflow-y-auto rounded border border-gray-200 bg-gray-50 p-1"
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
                className={`flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-[12px] ${
                  isActive ? "bg-blue-50 text-blue-700" : "text-gray-700 hover:bg-white"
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
                <span className="shrink-0 font-mono text-[11px] font-semibold text-blue-700">
                  {option.value}
                </span>
                <span className="min-w-0 truncate">{formatOptionLabel(option, displayLanguage)}</span>
              </button>
            );
          })}
        </div>
      ) : null}
    </div>,
    document.body,
  );
}
