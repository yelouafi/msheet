import type {
  CSSProperties,
  ChangeEventHandler,
  FocusEventHandler,
  KeyboardEventHandler,
  MouseEventHandler,
  PointerEventHandler,
  RefObject,
  CompositionEventHandler,
  ClipboardEventHandler,
  ReactEventHandler,
} from "react";
import { CELL_EDITOR_BORDER_WIDTH } from "./cell-text-layout";
import type { WorkbookEditorReadModel } from "./spreadsheet-ui-session";

interface CellEditorSurfaceProps {
  cellHeight: number;
  cellWidth: number;
  editValue: string;
  editorContainerStyle: CSSProperties;
  editorHeight: number;
  editorTextStyle: CSSProperties;
  editorWidth: number;
  formulaRefTextSegments: WorkbookEditorReadModel["formulaAssist"]["refTextSegments"];
  inputRef: RefObject<HTMLTextAreaElement | null>;
  textColor: string;
  onBlur: FocusEventHandler<HTMLTextAreaElement>;
  onChange: ChangeEventHandler<HTMLTextAreaElement>;
  onClick: MouseEventHandler<HTMLTextAreaElement>;
  onFocus: FocusEventHandler<HTMLTextAreaElement>;
  onKeyDown: KeyboardEventHandler<HTMLTextAreaElement>;
  onKeyUp: KeyboardEventHandler<HTMLTextAreaElement>;
  onPointerDown: PointerEventHandler<HTMLTextAreaElement>;
  onCompositionStart?: CompositionEventHandler<HTMLTextAreaElement>;
  onCompositionEnd?: CompositionEventHandler<HTMLTextAreaElement>;
  onPaste?: ClipboardEventHandler<HTMLTextAreaElement>;
  onSelect?: ReactEventHandler<HTMLTextAreaElement>;
  readOnly?: boolean;
  borderWidth?: number;
}

export function CellEditorSurface({
  cellHeight,
  cellWidth,
  editValue,
  editorContainerStyle,
  editorHeight,
  editorTextStyle,
  editorWidth,
  formulaRefTextSegments,
  inputRef,
  textColor,
  onBlur,
  onChange,
  onClick,
  onFocus,
  onKeyDown,
  onKeyUp,
  onPointerDown,
  onCompositionStart,
  onCompositionEnd,
  onPaste,
  onSelect,
  readOnly,
  borderWidth = CELL_EDITOR_BORDER_WIDTH,
}: CellEditorSurfaceProps) {
  const hasColoredRefs = formulaRefTextSegments.length > 0;

  return (
    <div
      className="pointer-events-auto absolute z-(--layer-grid-overlay)"
      style={{
        ...editorContainerStyle,
        pointerEvents: "auto",
        position: "absolute",
        zIndex: 10,
      }}
    >
      {hasColoredRefs ? (
        <div
          aria-hidden="true"
          className="absolute inset-0 pointer-events-none overflow-hidden whitespace-pre"
          style={{
            ...editorTextStyle,
            position: "absolute",
            inset: 0,
            pointerEvents: "none",
            overflow: "hidden",
            boxSizing: "border-box",
            border: `${borderWidth}px solid #2563eb`,
            color: textColor,
            backgroundColor: "white",
          }}
        >
          {formulaRefTextSegments.map((seg, index) => (
            <span key={index} style={{ color: seg.color ?? textColor }}>
              {seg.text}
            </span>
          ))}
        </div>
      ) : null}
      <textarea
        ref={inputRef}
        aria-label="Cell editor"
        wrap="off"
        className="absolute left-0 top-0 resize-none overflow-hidden whitespace-pre outline-none"
        rows={1}
        spellCheck={false}
        style={{
          ...editorTextStyle,
          border: `${borderWidth}px solid #2563eb`,
          boxSizing: "border-box",
          minWidth: `${cellWidth}px`,
          width: `${editorWidth}px`,
          minHeight: `${cellHeight}px`,
          height: `${editorHeight}px`,
          color: hasColoredRefs ? "transparent" : textColor,
          caretColor: textColor,
          pointerEvents: "auto",
          position: "absolute",
          left: 0,
          top: 0,
          resize: "none",
          overflow: "hidden",
          outline: "none",
          backgroundColor: hasColoredRefs ? "transparent" : "white",
        }}
        value={editValue}
        readOnly={readOnly}
        onCompositionStart={onCompositionStart}
        onCompositionEnd={onCompositionEnd}
        onPaste={onPaste}
        onSelect={onSelect}
        onBlur={onBlur}
        onChange={onChange}
        onClick={onClick}
        onFocus={onFocus}
        onKeyDown={onKeyDown}
        onKeyUp={onKeyUp}
        onPointerDown={onPointerDown}
      />
    </div>
  );
}
