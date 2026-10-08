import {
  type CellFormat,
  type CellWrapStyle,
} from "./spreadsheet-ui-session";
import { ConditionalFormatValidationError } from "./conditional-format-validation-error";
import { useConditionalFormatUiStrings } from "./conditional-format-ui-language";

interface ConditionalFormatRegularStylePreviewProps {
  fillColor: string | undefined;
  fontFamily: string | undefined;
  fontSize: number | undefined;
  horizontalAlign: CellFormat["align"] | undefined;
  previewColor: string | undefined;
  previewText: string;
  regularStyleOutputInvalid: boolean;
  styleBold: boolean;
  styleItalic: boolean;
  styleStrikethrough: boolean;
  styleUnderline: boolean;
  textColor: string | undefined;
  verticalAlign: CellFormat["verticalAlign"] | undefined;
  wrapStyle: CellWrapStyle | undefined;
}

export function ConditionalFormatRegularStylePreview({
  fillColor,
  fontFamily,
  fontSize,
  horizontalAlign,
  previewColor,
  previewText,
  regularStyleOutputInvalid,
  styleBold,
  styleItalic,
  styleStrikethrough,
  styleUnderline,
  textColor,
  verticalAlign,
  wrapStyle,
}: ConditionalFormatRegularStylePreviewProps) {
  const { t } = useConditionalFormatUiStrings();

  return (
    <>
      <div
        className="flex min-h-[42px] rounded-md border border-gray-200 px-3 py-2 text-[13px] font-medium"
        style={{
          alignItems: verticalAlign === "top"
            ? "flex-start"
            : verticalAlign === "bottom"
              ? "flex-end"
              : "center",
          backgroundColor: fillColor ?? "#ffffff",
          color: textColor ?? previewColor ?? "#111827",
          fontFamily: fontFamily ?? undefined,
          fontSize: fontSize ? `${fontSize}px` : undefined,
          fontWeight: styleBold ? 700 : 500,
          fontStyle: styleItalic ? "italic" : undefined,
          justifyContent: horizontalAlign === "center"
            ? "center"
            : horizontalAlign === "right"
              ? "flex-end"
              : "flex-start",
          textAlign: horizontalAlign ?? "left",
          textDecorationLine: [
            styleUnderline ? "underline" : "",
            styleStrikethrough ? "line-through" : "",
          ].filter(Boolean).join(" ") || undefined,
          overflow: wrapStyle === "clip" ? "hidden" : undefined,
          textOverflow: wrapStyle === "clip" ? "clip" : undefined,
          whiteSpace: wrapStyle === "wrap" ? "normal" : "nowrap",
        }}
      >
        {previewText}
      </div>
      <ConditionalFormatValidationError
        id="conditional-format-style-error"
        invalid={regularStyleOutputInvalid}
        message={t("conditionalFormat.styleRequired")}
      />
    </>
  );
}
