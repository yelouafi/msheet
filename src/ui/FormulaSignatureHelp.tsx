import { useLayoutEffect, useState, type ReactNode, type RefObject } from "react";
import { createPortal } from "react-dom";
import type { FormulaSignatureHelpResult } from "../engine/formula/signature-help";
import type { FormulaAutocompleteMenuPlacement } from "./FormulaAutocompleteMenu";

const HELP_MAX_WIDTH = 520;
const HELP_MIN_WIDTH = 220;
const HELP_MIN_HEIGHT = 40;
const HELP_OFFSET = 4;
const VIEWPORT_PADDING = 8;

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
}

function getPreferredPlacement(
  anchor: HTMLElement,
  preferredPlacement: FormulaAutocompleteMenuPlacement | null,
): FormulaAutocompleteMenuPlacement {
  const rect = anchor.getBoundingClientRect();
  const availableBelow = Math.max(0, window.innerHeight - rect.bottom - VIEWPORT_PADDING);
  const availableAbove = Math.max(0, rect.top - VIEWPORT_PADDING);

  if (preferredPlacement === "above" && availableAbove >= HELP_MIN_HEIGHT + HELP_OFFSET) {
    return "above";
  }
  if (preferredPlacement === "below" && availableBelow >= HELP_MIN_HEIGHT + HELP_OFFSET) {
    return "below";
  }

  return availableBelow >= HELP_MIN_HEIGHT || availableBelow >= availableAbove
    ? "below"
    : "above";
}

function computeLayout(
  anchor: HTMLElement,
  placement: FormulaAutocompleteMenuPlacement,
): HelpLayout {
  const rect = anchor.getBoundingClientRect();
  const width = Math.min(HELP_MAX_WIDTH, Math.max(HELP_MIN_WIDTH, window.innerWidth - (VIEWPORT_PADDING * 2)));
  const left = Math.min(
    window.innerWidth - width - VIEWPORT_PADDING,
    Math.max(VIEWPORT_PADDING, rect.left),
  );
  const top = placement === "above"
    ? Math.max(VIEWPORT_PADDING, rect.top - HELP_MIN_HEIGHT - HELP_OFFSET)
    : Math.min(window.innerHeight - HELP_MIN_HEIGHT - VIEWPORT_PADDING, rect.bottom + HELP_OFFSET);

  return { left, top, width };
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
}: FormulaSignatureHelpProps) {
  const [layout, setLayout] = useState<HelpLayout | null>(null);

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

      const placement = getPreferredPlacement(anchor, preferredPlacement);
      setLayout(computeLayout(anchor, placement));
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
    </div>,
    document.body,
  );
}
