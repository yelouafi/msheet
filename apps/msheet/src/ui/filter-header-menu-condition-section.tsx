import { useId } from "react";
import type {
  FilterColumnValueType,
  FilterMenuConditionDraft,
  FilterMenuConditionOperator,
  FilterMenuConditionOperatorKey,
  FilterMenuConditionRelation,
} from "./spreadsheet-ui-session";
import {
  MenuSelect,
  MenuTextInput,
} from "./filter-header-menu-controls";
import { getConditionOperatorLabel } from "./filter-header-menu-utils";
import { useUiStrings } from "./ui-i18n";

interface FilterHeaderMenuConditionSectionProps {
  columnLabel: string;
  columnValueType: FilterColumnValueType;
  conditionOperators: FilterMenuConditionOperator[];
  firstCondition: FilterMenuConditionDraft;
  secondCondition: FilterMenuConditionDraft;
  firstConditionReady: boolean;
  relation: FilterMenuConditionRelation;
  suggestionLabels: string[];
  conditionOperatorNeedsValue: (operator: FilterMenuConditionOperatorKey) => boolean;
  getDefaultConditionValueOperator: () => FilterMenuConditionOperator;
  onUpdateCondition: (index: 0 | 1, nextDraft: FilterMenuConditionDraft) => void;
  onRelationChange: (relation: FilterMenuConditionRelation) => void;
}

export function FilterHeaderMenuConditionSection({
  columnLabel,
  columnValueType,
  conditionOperators,
  firstCondition,
  secondCondition,
  firstConditionReady,
  relation,
  suggestionLabels,
  conditionOperatorNeedsValue,
  getDefaultConditionValueOperator,
  onUpdateCondition,
  onRelationChange,
}: FilterHeaderMenuConditionSectionProps) {
  const { t } = useUiStrings();
  const valueListId = useId();
  const firstConditionNeedsValue = conditionOperatorNeedsValue(firstCondition.operator);
  const secondConditionNeedsValue = conditionOperatorNeedsValue(secondCondition.operator);

  return (
    <>
      <ConditionDraftRow
        index={0}
        columnLabel={columnLabel}
        columnValueType={columnValueType}
        valueListId={valueListId}
        condition={firstCondition}
        conditionOperators={conditionOperators}
        conditionNeedsValue={firstConditionNeedsValue}
        conditionOperatorNeedsValue={conditionOperatorNeedsValue}
        getDefaultConditionValueOperator={getDefaultConditionValueOperator}
        onUpdateCondition={onUpdateCondition}
      />

      {firstConditionReady ? (
        <>
          <div className="flex items-center justify-center gap-4">
            <ConditionRelationOption
              value="and"
              checked={relation === "and"}
              label={t("filterMenu.and")}
              onChange={onRelationChange}
            />
            <ConditionRelationOption
              value="or"
              checked={relation === "or"}
              label={t("filterMenu.or")}
              onChange={onRelationChange}
            />
          </div>

          <ConditionDraftRow
            index={1}
            columnLabel={columnLabel}
            columnValueType={columnValueType}
            valueListId={valueListId}
            condition={secondCondition}
            conditionOperators={conditionOperators}
            conditionNeedsValue={secondConditionNeedsValue}
            conditionOperatorNeedsValue={conditionOperatorNeedsValue}
            getDefaultConditionValueOperator={getDefaultConditionValueOperator}
            onUpdateCondition={onUpdateCondition}
          />
        </>
      ) : null}

      <datalist id={valueListId}>
        {suggestionLabels.map((label) => (
          <option key={label} value={label} />
        ))}
      </datalist>
    </>
  );
}

function ConditionDraftRow({
  index,
  columnLabel,
  columnValueType,
  valueListId,
  condition,
  conditionOperators,
  conditionNeedsValue,
  conditionOperatorNeedsValue,
  getDefaultConditionValueOperator,
  onUpdateCondition,
}: {
  index: 0 | 1;
  columnLabel: string;
  columnValueType: FilterColumnValueType;
  valueListId: string;
  condition: FilterMenuConditionDraft;
  conditionOperators: FilterMenuConditionOperator[];
  conditionNeedsValue: boolean;
  conditionOperatorNeedsValue: (operator: FilterMenuConditionOperatorKey) => boolean;
  getDefaultConditionValueOperator: () => FilterMenuConditionOperator;
  onUpdateCondition: (index: 0 | 1, nextDraft: FilterMenuConditionDraft) => void;
}) {
  const { t } = useUiStrings();

  return (
    <div className="grid grid-cols-[minmax(0,1fr)_minmax(0,1fr)] gap-2">
      <MenuSelect
        data-testid={`filter-header-menu-condition-${index}-operator`}
        aria-label={t("filterMenu.operatorLabel", { label: columnLabel })}
        value={condition.operator}
        onChange={(event) => {
          const nextOperator = event.target.value as FilterMenuConditionOperatorKey;
          onUpdateCondition(index, {
            operator: nextOperator,
            value: conditionOperatorNeedsValue(nextOperator)
              ? condition.value
              : "",
          });
        }}
      >
        <option value="chooseOne">{t("filterMenu.chooseOne")}</option>
        {conditionOperators.map((operator) => (
          <option key={operator} value={operator}>
            {getConditionOperatorLabel(t, operator)}
          </option>
        ))}
      </MenuSelect>
      <MenuTextInput
        data-testid={`filter-header-menu-condition-${index}-value`}
        aria-label={t("filterMenu.valueLabel", { label: columnLabel })}
        list={valueListId}
        placeholder={conditionNeedsValue
          ? columnValueType === "date"
            ? t("filterMenu.datePlaceholder")
            : t("filterMenu.valuePlaceholder")
          : ""}
        disabled={!conditionNeedsValue}
        value={condition.value}
        onChange={(event) => {
          onUpdateCondition(index, {
            operator: condition.operator === "chooseOne"
              ? getDefaultConditionValueOperator()
              : condition.operator,
            value: event.target.value,
          });
        }}
      />
    </div>
  );
}

function ConditionRelationOption({
  value,
  checked,
  label,
  onChange,
}: {
  value: FilterMenuConditionRelation;
  checked: boolean;
  label: string;
  onChange: (relation: FilterMenuConditionRelation) => void;
}) {
  return (
    <label className="inline-flex cursor-pointer items-center gap-1.5 text-[12px] font-medium text-gray-700">
      <input
        type="radio"
        name="filter-header-condition-relation"
        data-testid={`filter-header-menu-condition-relation-${value}`}
        checked={checked}
        onChange={() => onChange(value)}
        className="h-3.5 w-3.5 accent-blue-600"
      />
      <span>{label}</span>
    </label>
  );
}
