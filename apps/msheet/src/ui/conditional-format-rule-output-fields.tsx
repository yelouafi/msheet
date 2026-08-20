import { ConditionalFormatColorScaleFields } from "./conditional-format-color-scale-fields";
import { ConditionalFormatDataBarFields } from "./conditional-format-data-bar-fields";
import { ConditionalFormatIconSetFields } from "./conditional-format-icon-set-fields";
import { ConditionalFormatRegularStyleFields } from "./conditional-format-regular-style-fields";
import type {
  ConditionalFormatRuleFormActions,
  ConditionalFormatRuleFormDerived,
  ConditionalFormatRuleFormFormatSettings,
  ConditionalFormatRuleFormReferenceEditing,
  ConditionalFormatRuleFormValidation,
  ConditionalFormatRuleFormValues,
} from "./conditional-format-rule-form-contract";

interface ConditionalFormatRuleOutputFieldsProps {
  actions: ConditionalFormatRuleFormActions;
  derived: ConditionalFormatRuleFormDerived;
  formatSettings: ConditionalFormatRuleFormFormatSettings;
  referenceEditing: ConditionalFormatRuleFormReferenceEditing;
  validation: ConditionalFormatRuleFormValidation;
  values: ConditionalFormatRuleFormValues;
}

export function ConditionalFormatRuleOutputFields({
  actions,
  derived,
  formatSettings,
  referenceEditing,
  validation,
  values,
}: ConditionalFormatRuleOutputFieldsProps) {
  const {
    colorScaleStops,
    customColors,
    dataBarAxisColor,
    dataBarColor,
    dataBarNegativeColor,
    dataBarShowValue,
    displayFormat,
    fillColor,
    fontFamily,
    fontSize,
    horizontalAlign,
    iconSet,
    iconSetReverse,
    iconSetShowValue,
    maxColor,
    maxStopType,
    maxStopValue,
    midColor,
    midStopType,
    midStopValue,
    minColor,
    minStopType,
    minStopValue,
    styleBold,
    styleItalic,
    styleStrikethrough,
    styleUnderline,
    textColor,
    verticalAlign,
    wrapStyle,
  } = values;
  const {
    maxStopInvalid,
    midStopInvalid,
    minStopInvalid,
    regularStyleOutputInvalid,
  } = validation;
  const {
    needsColorScale,
    needsDataBar,
    needsIconSet,
  } = derived;
  const {
    currencySymbol,
    dateOrderPreference,
    decimalSeparator,
    functionLanguage,
    locale,
    thousandsSeparator,
  } = formatSettings;
  const {
    clearReferenceTarget,
    focusReferenceTarget,
    getReferenceInputClass,
    handleReferenceInputActivity,
    handleReferenceInputChange,
    registerReferenceInput,
    pickingReferenceTarget,
    toggleReferencePicking,
  } = referenceEditing;
  const {
    onRememberCustomColor,
    selectColorScaleStopType,
    setColorScaleStops,
    setDataBarAxisColor,
    setDataBarColor,
    setDataBarNegativeColor,
    setDataBarShowValue,
    setDisplayFormat,
    setFillColor,
    setFontFamily,
    setFontSize,
    setIconSet,
    setIconSetReverse,
    setIconSetShowValue,
    setMaxColor,
    setMaxStopValue,
    setMidColor,
    setMidStopValue,
    setMinColor,
    setMinStopValue,
    setStyleBold,
    setStyleItalic,
    setStyleStrikethrough,
    setStyleUnderline,
    setTextColor,
    setWrapStyle,
    toggleHorizontalAlign,
    toggleVerticalAlign,
  } = actions;

  return (
    <div className="space-y-3 rounded-md border border-blue-100 bg-blue-50/45 px-3 py-3 shadow-[inset_3px_0_0_rgba(59,130,246,0.28)]">
      {needsColorScale ? (
        <ConditionalFormatColorScaleFields
          colorScaleStops={colorScaleStops}
          maxColor={maxColor}
          maxStopInvalid={maxStopInvalid}
          maxStopType={maxStopType}
          maxStopValue={maxStopValue}
          midColor={midColor}
          midStopInvalid={midStopInvalid}
          midStopType={midStopType}
          midStopValue={midStopValue}
          minColor={minColor}
          minStopInvalid={minStopInvalid}
          minStopType={minStopType}
          minStopValue={minStopValue}
          clearReferenceTarget={clearReferenceTarget}
          focusReferenceTarget={focusReferenceTarget}
          getReferenceInputClass={getReferenceInputClass}
          handleReferenceInputActivity={handleReferenceInputActivity}
          handleReferenceInputChange={handleReferenceInputChange}
          registerReferenceInput={registerReferenceInput}
          selectColorScaleStopType={selectColorScaleStopType}
          setColorScaleStops={setColorScaleStops}
          setMaxColor={setMaxColor}
          setMaxStopValue={setMaxStopValue}
          setMidColor={setMidColor}
          setMidStopValue={setMidStopValue}
          setMinColor={setMinColor}
          setMinStopValue={setMinStopValue}
        />
      ) : needsDataBar ? (
        <ConditionalFormatDataBarFields
          dataBarAxisColor={dataBarAxisColor}
          dataBarColor={dataBarColor}
          dataBarNegativeColor={dataBarNegativeColor}
          dataBarShowValue={dataBarShowValue}
          maxStopInvalid={maxStopInvalid}
          maxStopType={maxStopType}
          maxStopValue={maxStopValue}
          minStopInvalid={minStopInvalid}
          minStopType={minStopType}
          minStopValue={minStopValue}
          clearReferenceTarget={clearReferenceTarget}
          focusReferenceTarget={focusReferenceTarget}
          getReferenceInputClass={getReferenceInputClass}
          handleReferenceInputActivity={handleReferenceInputActivity}
          handleReferenceInputChange={handleReferenceInputChange}
          registerReferenceInput={registerReferenceInput}
          selectColorScaleStopType={selectColorScaleStopType}
          setDataBarAxisColor={setDataBarAxisColor}
          setDataBarColor={setDataBarColor}
          setDataBarNegativeColor={setDataBarNegativeColor}
          setDataBarShowValue={setDataBarShowValue}
          setMaxStopValue={setMaxStopValue}
          setMinStopValue={setMinStopValue}
        />
      ) : needsIconSet ? (
        <ConditionalFormatIconSetFields
          iconSet={iconSet}
          iconSetReverse={iconSetReverse}
          iconSetShowValue={iconSetShowValue}
          lowInvalid={minStopInvalid}
          lowType={minStopType}
          lowValue={minStopValue}
          highInvalid={maxStopInvalid}
          highType={maxStopType}
          highValue={maxStopValue}
          clearReferenceTarget={clearReferenceTarget}
          focusReferenceTarget={focusReferenceTarget}
          getReferenceInputClass={getReferenceInputClass}
          handleReferenceInputActivity={handleReferenceInputActivity}
          handleReferenceInputChange={handleReferenceInputChange}
          registerReferenceInput={registerReferenceInput}
          selectColorScaleStopType={selectColorScaleStopType}
          setIconSet={setIconSet}
          setIconSetReverse={setIconSetReverse}
          setIconSetShowValue={setIconSetShowValue}
          setLowValue={setMinStopValue}
          setHighValue={setMaxStopValue}
          pickingReferenceTarget={pickingReferenceTarget}
          toggleReferencePicking={toggleReferencePicking}
        />
      ) : (
        <ConditionalFormatRegularStyleFields
          currencySymbol={currencySymbol}
          customColors={customColors}
          dateOrderPreference={dateOrderPreference}
          decimalSeparator={decimalSeparator}
          displayFormat={displayFormat}
          fillColor={fillColor}
          fontFamily={fontFamily}
          fontSize={fontSize}
          functionLanguage={functionLanguage}
          horizontalAlign={horizontalAlign}
          locale={locale}
          regularStyleOutputInvalid={regularStyleOutputInvalid}
          styleBold={styleBold}
          styleItalic={styleItalic}
          styleStrikethrough={styleStrikethrough}
          styleUnderline={styleUnderline}
          textColor={textColor}
          thousandsSeparator={thousandsSeparator}
          verticalAlign={verticalAlign}
          wrapStyle={wrapStyle}
          clearReferenceTarget={clearReferenceTarget}
          onRememberCustomColor={onRememberCustomColor}
          setDisplayFormat={setDisplayFormat}
          setFillColor={setFillColor}
          setFontFamily={setFontFamily}
          setFontSize={setFontSize}
          setStyleBold={setStyleBold}
          setStyleItalic={setStyleItalic}
          setStyleStrikethrough={setStyleStrikethrough}
          setStyleUnderline={setStyleUnderline}
          setTextColor={setTextColor}
          setWrapStyle={setWrapStyle}
          toggleHorizontalAlign={toggleHorizontalAlign}
          toggleVerticalAlign={toggleVerticalAlign}
        />
      )}
    </div>
  );
}
