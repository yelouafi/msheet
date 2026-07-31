import {
  isSingleCellBounds,
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import {
  colToLetter,
  coordToLabel,
  labelToCoord,
} from "@msheet/core/cell-address";
import {
  isNumericValue,
  type NumericBackend,
  type NumericValue,
} from "@msheet/core/numeric";
import {
  getSelectionBounds,
  isCellInRange,
} from "@msheet/core/selection";
import type {
  CellCoord,
  CellSource,
  CellValue,
  SelectionState,
} from "@msheet/core/types";
import {
  arePivotCellValuesEqual,
  clonePivotCellValue,
  createPivotCellValueKey,
  getPivotDateGroupingFieldId,
  getPivotManualGroupingFieldId,
  getPivotNumericGroupingFieldId,
  createPivotRangeSource,
  createPivotTableSource,
  DEFAULT_NEW_PIVOT_STYLE_OPTIONS,
  DEFAULT_PIVOT_GRAND_TOTAL_MODE,
  DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
  DEFAULT_PIVOT_REPORT_LAYOUT,
  DEFAULT_PIVOT_REPEAT_ITEM_LABELS,
  DEFAULT_PIVOT_VALUE_CALCULATION,
  isPivotBaseFieldValueCalculation,
  isPivotBaseItemValueCalculation,
  isPivotGrandTotalMode,
  isPivotPercentageValueCalculation,
  isPivotReportLayout,
  isPivotValueCalculation,
  isPivotStyleId,
  isPivotSubtotalMode,
  isSupportedPivotDateGroupingLevels,
  normalizePivotStyleOptions,
  PivotSourceResolutionError,
  type PivotAggregation,
  type PivotAxisItemFilter,
  type PivotDateGroupingLevel,
  type PivotDateGroupingRule,
  type PivotDefinition,
  type PivotDrillThroughField,
  type PivotFilter,
  type PivotGrandTotalMode,
  type PivotGeneratedCellMatch,
  type PivotItemFilter,
  type PivotLabelFilter,
  type PivotLabelFilterOperator,
  type PivotMeasure,
  type PivotMemberNode,
  type PivotManualGroupingRule,
  type PivotNumericGroupingRule,
  type PivotRankFilter,
  type PivotRankFilterDirection,
  type PivotRefreshError,
  type PivotRefreshPolicy,
  type PivotReportLayout,
  type PivotValueCalculation,
  type PivotTableRefreshResult,
  type PivotTableResultState,
  type PivotSortBy,
  type PivotSortDirection,
  type PivotSortRule,
  type PivotSource,
  type PivotSourceMember,
  type ResolvedPivotSourceField,
  type PivotSourceFieldKind,
  type PivotSubtotalMode,
  type PivotSubtotalRule,
  type PivotStyleId,
  type PivotStyleOptions,
  type PivotValueFilter,
  type PivotValueFilterOperator,
  type ResolvedPivotSource,
  type SpreadsheetSettings,
  type SpreadsheetPivotTable,
  type CellWrite,
} from "@msheet/workbook";
import { cellValueToClipboardText } from "./clipboard";
import type { SessionKernel } from "./session-kernel";
import {
  clonePivotManualGroupingRule,
  createPivotTableManualGroupingReadModel,
  createPivotTableManualGroupingSettingsReadModel,
  preparePivotTableManualGroupingCommand,
} from "./pivot-table-manual-grouping";
import {
  createPivotTableAxisFieldReadModel,
} from "./pivot-table-axis-field-read-model";
import {
  formatCellRange,
  parseCellRangeText,
} from "./conditional-format-ranges";
import { getResolvedCurrencySymbol } from "./display-format-menu";
import {
  createPivotFilterMembers,
  createPivotFilterMembersFromMembers,
  createPivotTableAxisItemFilterReadModel,
  createPivotTableAxisItemFilterReadModelFromMembers,
  createPivotTableFilterReadModel,
  getSelectedPivotFilterMemberKeys,
  type SpreadsheetPivotTableAxisItemFilterReadModel,
  type SpreadsheetPivotTableFilterReadModel,
} from "./pivot-table-filter-read-model";
import {
  createPivotTableGridFilterMenuReadModel,
  createPivotTableGridOverlayReadModel,
  type SpreadsheetPivotTableGridFilterMenuReadModel,
  type SpreadsheetPivotTableGridFilterMenuTarget,
  type SpreadsheetPivotTableGridOverlayQuery,
  type SpreadsheetPivotTableGridOverlayReadModel,
} from "./pivot-table-grid-read-model";
import { findCurrentStructuredReferenceTable } from "./table-session";
import {
  PivotTableComputationController,
} from "./pivot-table-computation-controller";
import {
  getPivotTableSelectionRanges,
  type SpreadsheetPivotTableSelectionTarget,
} from "./pivot-table-selection";

export type { SpreadsheetPivotTableSelectionTarget } from "./pivot-table-selection";

export type SpreadsheetPivotTableInsertErrorCode =
  | "editing"
  | "invalidSelection"
  | "emptySource"
  | "invalidSource"
  | "invalidDestination"
  | "creationFailed";

export type SpreadsheetPivotTableFieldArea =
  | "filters"
  | "columns"
  | "rows"
  | "values";

export interface SpreadsheetPivotTableInsertFieldReadModel {
  id: string;
  kind: PivotSourceFieldKind;
  name: string;
  isNumeric: boolean;
  defaultAreas: readonly SpreadsheetPivotTableFieldArea[];
}

export interface SpreadsheetPivotTableInsertReadModel {
  canCreate: boolean;
  destination: SpreadsheetPivotTableDestinationInput;
  destinationSheets: readonly SpreadsheetPivotTableDestinationSheetReadModel[];
  source: {
    kind: "range" | "table";
    label: string;
  } | null;
  fields: readonly SpreadsheetPivotTableInsertFieldReadModel[];
  errorCode?: SpreadsheetPivotTableInsertErrorCode;
}

export interface SpreadsheetCreatePivotTableCommand {
  kind: "createPivotTableFromSelection";
  destination: SpreadsheetPivotTableDestinationInput;
}

export interface SpreadsheetPivotTableDestinationSheetReadModel {
  id: string;
  name: string;
}

export type SpreadsheetPivotTableDestinationInput =
  | {
      kind: "newSheet";
    }
  | SpreadsheetPivotTableExistingDestinationInput;

export interface SpreadsheetPivotTableExistingDestinationInput {
  kind: "existingSheet";
  sheetId: string;
  anchor: string;
}

export interface SpreadsheetPivotTableRangeSourceInput {
  kind: "range";
  sheetId: string;
  range: string;
}

export type SpreadsheetCreatePivotTableResult =
  | {
      ok: true;
      pivotTable: SpreadsheetPivotTable;
      source: PivotSource;
    }
  | {
      ok: false;
      code: SpreadsheetPivotTableInsertErrorCode;
      error?: PivotRefreshError;
    };

export interface SpreadsheetPivotTableFieldReadModel {
  id: string;
  kind: PivotSourceFieldKind;
  name: string;
  isNumeric: boolean;
  areas: readonly SpreadsheetPivotTableFieldArea[];
  addCommands: readonly SpreadsheetPivotTableAreaCommandOption[];
}

export interface SpreadsheetPivotTableAreaCommandOption {
  area: SpreadsheetPivotTableFieldArea;
  command: SpreadsheetPivotTableFieldCommand;
}

export interface SpreadsheetPivotTableAggregationCommandOption {
  aggregation: PivotAggregation;
  command: SpreadsheetPivotTableFieldCommand;
}

export interface SpreadsheetPivotTableSortCommandOption {
  id: string;
  kind: "none" | PivotSortBy["kind"];
  direction?: PivotSortDirection;
  measureCaption?: string;
  measureId?: string;
  command: SpreadsheetPivotTableFieldCommand;
}

export interface SpreadsheetPivotTableSubtotalCommandOption {
  mode: PivotSubtotalMode;
  command: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "setPivotTableFieldSubtotal" }
  >;
}

export interface SpreadsheetPivotTableSubtotalReadModel {
  mode: PivotSubtotalMode;
  options: readonly SpreadsheetPivotTableSubtotalCommandOption[];
}

export interface SpreadsheetPivotTableShowItemsWithNoDataReadModel {
  checked: boolean;
  command: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "setPivotTableFieldShowItemsWithNoData" }
  >;
}

export type SpreadsheetPivotTableDateGroupingPresetId =
  | "none"
  | "years"
  | "quarters"
  | "months"
  | "days"
  | "yearsQuarters"
  | "yearsMonths"
  | "quartersMonths"
  | "yearsQuartersMonths"
  | "yearsMonthsDays"
  | "yearsQuartersMonthsDays";

export interface SpreadsheetPivotTableDateGroupingCommandOption {
  id: SpreadsheetPivotTableDateGroupingPresetId;
  levels: readonly PivotDateGroupingLevel[];
  command: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "setPivotTableFieldDateGrouping" }
  >;
}

export interface SpreadsheetPivotTableDateGroupingReadModel {
  presetId: SpreadsheetPivotTableDateGroupingPresetId;
  options: readonly SpreadsheetPivotTableDateGroupingCommandOption[];
}

export interface SpreadsheetPivotTableNumericGroupingReadModel {
  isActive: boolean;
  start: string;
  end: string;
  step: string;
  applyCommand: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "setPivotTableFieldNumericGrouping" }
  >;
  clearCommand: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "clearPivotTableFieldNumericGrouping" }
  >;
}

export interface SpreadsheetPivotTableLabelFilterReadModel {
  isActive: boolean;
  operator: PivotLabelFilterOperator;
  value: string;
  applyCommand: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "setPivotTableFieldLabelFilter" }
  >;
  clearCommand: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "clearPivotTableFieldLabelFilter" }
  >;
}

export interface SpreadsheetPivotTableValueFilterMeasureReadModel {
  id: string;
  label: string;
}

export interface SpreadsheetPivotTableValueFilterReadModel {
  isActive: boolean;
  measureId: string;
  measures: readonly SpreadsheetPivotTableValueFilterMeasureReadModel[];
  operator: PivotValueFilterOperator;
  value: string;
  secondValue: string;
  applyCommand: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "setPivotTableFieldValueFilter" }
  >;
  clearCommand: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "clearPivotTableFieldValueFilter" }
  >;
}

export interface SpreadsheetPivotTableRankFilterReadModel {
  isActive: boolean;
  measureId: string;
  measures: readonly SpreadsheetPivotTableValueFilterMeasureReadModel[];
  direction: PivotRankFilterDirection;
  count: number;
  applyCommand: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "setPivotTableFieldRankFilter" }
  >;
  clearCommand: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "clearPivotTableFieldRankFilter" }
  >;
}

export interface SpreadsheetPivotTableFieldAreaItemReadModel {
  id: string;
  fieldId: string;
  label: string;
  kind: "field" | "measure";
  aggregation?: PivotAggregation;
  valueCalculation?: SpreadsheetPivotTableValueCalculationReadModel;
  clearFiltersCommand?: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "clearPivotTableFieldFilters" }
  >;
  isFiltered?: boolean;
  moveCommands: readonly SpreadsheetPivotTableAreaCommandOption[];
  removeCommand?: SpreadsheetPivotTableFieldCommand;
  moveUpCommand?: SpreadsheetPivotTableFieldCommand;
  moveDownCommand?: SpreadsheetPivotTableFieldCommand;
  aggregationCommands?: readonly SpreadsheetPivotTableAggregationCommandOption[];
  sortOptionId?: string;
  sortOptions?: readonly SpreadsheetPivotTableSortCommandOption[];
  dateGrouping?: SpreadsheetPivotTableDateGroupingReadModel;
  manualGrouping?: SpreadsheetPivotTableManualGroupingSettingsReadModel;
  numericGrouping?: SpreadsheetPivotTableNumericGroupingReadModel;
  showItemsWithNoData?: SpreadsheetPivotTableShowItemsWithNoDataReadModel;
  subtotal?: SpreadsheetPivotTableSubtotalReadModel;
  captionCommand?: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "setPivotTableMeasureCaption" }
  >;
  settingsCommand?: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "setPivotTableMeasureSettings" }
  >;
  filter?: SpreadsheetPivotTableFilterReadModel;
  itemFilter?: SpreadsheetPivotTableAxisItemFilterReadModel;
  labelFilter?: SpreadsheetPivotTableLabelFilterReadModel;
  rankFilter?: SpreadsheetPivotTableRankFilterReadModel;
  valueFilter?: SpreadsheetPivotTableValueFilterReadModel;
}

export interface SpreadsheetPivotTableManualGroupingSettingsReadModel {
  fieldName: string;
  groups: readonly {
    id: string;
    name: string;
    itemLabels: readonly string[];
  }[];
  applyCommand: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "configurePivotTableManualGrouping" }
  >;
}

export interface SpreadsheetPivotTableValueCalculationBaseItemReadModel {
  key: string;
  label: string;
  value: CellValue;
}

export interface SpreadsheetPivotTableValueCalculationBaseFieldReadModel {
  fieldId: string;
  label: string;
  items: readonly SpreadsheetPivotTableValueCalculationBaseItemReadModel[];
}

export interface SpreadsheetPivotTableValueCalculationReadModel {
  value: PivotValueCalculation;
  selectedBaseItemKey: string;
  baseFields: readonly SpreadsheetPivotTableValueCalculationBaseFieldReadModel[];
}

export interface SpreadsheetPivotTableGrandTotalOption {
  mode: PivotGrandTotalMode;
  command: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "setPivotTableGrandTotalMode" }
  >;
}

export interface SpreadsheetPivotTableGrandTotalsReadModel {
  mode: PivotGrandTotalMode;
  options: readonly SpreadsheetPivotTableGrandTotalOption[];
}

export interface SpreadsheetPivotTableReportLayoutOption {
  layout: PivotReportLayout;
  command: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "setPivotTableReportLayout" }
  >;
}

export interface SpreadsheetPivotTableReportLayoutReadModel {
  layout: PivotReportLayout;
  options: readonly SpreadsheetPivotTableReportLayoutOption[];
}

export interface SpreadsheetPivotTableItemLabelOption {
  repeat: boolean;
  command: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "setPivotTableRepeatItemLabels" }
  >;
}

export interface SpreadsheetPivotTableItemLabelsReadModel {
  repeat: boolean;
  isEffective: boolean;
  options: readonly SpreadsheetPivotTableItemLabelOption[];
}

export type SpreadsheetPivotTableStyleOptionId =
  | "showRowHeaders"
  | "showColumnHeaders"
  | "bandedRows"
  | "bandedColumns";

export interface SpreadsheetPivotTableStylePresetReadModel {
  styleId: PivotStyleId;
  command: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "setPivotTableStyle" }
  >;
}

export interface SpreadsheetPivotTableStyleOptionReadModel {
  id: SpreadsheetPivotTableStyleOptionId;
  checked: boolean;
  command: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "setPivotTableStyleOption" }
  >;
}

export interface SpreadsheetPivotTableStyleReadModel {
  styleId: PivotStyleId;
  presets: readonly SpreadsheetPivotTableStylePresetReadModel[];
  options: readonly SpreadsheetPivotTableStyleOptionReadModel[];
}

export interface SpreadsheetPivotTableFieldListReadModel {
  isComputing: boolean;
  lastRefreshError?: PivotRefreshError;
  pivotTableId: string;
  name: string;
  sourceLabel: string;
  refreshCommand: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "refreshPivotTable" }
  >;
  refreshAllCommand: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "refreshAllPivotTables" }
  >;
  refreshPolicy: SpreadsheetPivotTableRefreshPolicyReadModel;
  moveCommand: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "movePivotTable" }
  >;
  duplicateCommand: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "duplicatePivotTable" }
  >;
  changeSourceCommand: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "changePivotTableSource" }
  >;
  deleteCommand: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "deletePivotTable" }
  >;
  destinationSheets: readonly SpreadsheetPivotTableDestinationSheetReadModel[];
  fields: readonly SpreadsheetPivotTableFieldReadModel[];
  grandTotals: SpreadsheetPivotTableGrandTotalsReadModel;
  itemLabels: SpreadsheetPivotTableItemLabelsReadModel;
  numberFormatSettings: {
    currencySymbol: string;
    locale: string | undefined;
    functionLanguage: SpreadsheetSettings["functionLanguage"];
    dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
    decimalSeparator: string;
    thousandsSeparator: string;
  };
  reportLayout: SpreadsheetPivotTableReportLayoutReadModel;
  style: SpreadsheetPivotTableStyleReadModel;
  areas: {
    filters: readonly SpreadsheetPivotTableFieldAreaItemReadModel[];
    columns: readonly SpreadsheetPivotTableFieldAreaItemReadModel[];
    rows: readonly SpreadsheetPivotTableFieldAreaItemReadModel[];
    values: readonly SpreadsheetPivotTableFieldAreaItemReadModel[];
  };
  selectedCell: {
    role: PivotGeneratedCellMatch["cell"]["role"];
    fieldId?: string;
    measureId?: string;
  };
}

export interface SpreadsheetPivotTableRefreshPolicyReadModel {
  policy: PivotRefreshPolicy;
  setManualCommand: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "setPivotSourceRefreshPolicy" }
  >;
  setOnSourceChangeCommand: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "setPivotSourceRefreshPolicy" }
  >;
}

export interface SpreadsheetPivotTableManualGroupingReadModel {
  groupCommand?: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "groupPivotTableItems" }
  >;
  ungroupCommand?: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "ungroupPivotTableItems" }
  >;
}

export interface SpreadsheetPivotTableShowDetailsReadModel {
  command: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "showPivotTableDetails" }
  >;
}

export interface SpreadsheetPivotTableSelectionReadModel {
  pivotTableId: string;
  selectLabelsCommand: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "selectPivotTableRegion" }
  >;
  selectReportCommand: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "selectPivotTableRegion" }
  >;
  selectValuesCommand: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "selectPivotTableRegion" }
  >;
}

export type SpreadsheetPivotTableCommand =
  | {
      kind: "selectPivotTableRegion";
      pivotTableId: string;
      target: SpreadsheetPivotTableSelectionTarget;
    }
  | {
      kind: "showPivotTableDetails";
      pivotTableId: string;
      sheetId: string;
      row: number;
      col: number;
    }
  | {
      kind: "refreshPivotTable";
      pivotTableId: string;
    }
  | {
      kind: "refreshAllPivotTables";
      pivotTableId: string;
    }
  | {
      kind: "setPivotSourceRefreshPolicy";
      pivotTableId: string;
      policy: PivotRefreshPolicy;
    }
  | {
      kind: "deletePivotTable";
      pivotTableId: string;
    }
  | {
      kind: "movePivotTable";
      pivotTableId: string;
      destination: SpreadsheetPivotTableExistingDestinationInput;
    }
  | {
      kind: "duplicatePivotTable";
      pivotTableId: string;
      destination: SpreadsheetPivotTableExistingDestinationInput;
    }
  | {
      kind: "changePivotTableSource";
      pivotTableId: string;
      source: SpreadsheetPivotTableRangeSourceInput;
    }
  | {
      kind: "setPivotTableGrandTotalMode";
      pivotTableId: string;
      mode: PivotGrandTotalMode;
    }
  | {
      kind: "setPivotTableReportLayout";
      pivotTableId: string;
      layout: PivotReportLayout;
    }
  | {
      kind: "setPivotTableRepeatItemLabels";
      pivotTableId: string;
      repeat: boolean;
    }
  | {
      kind: "setPivotTableStyle";
      pivotTableId: string;
      styleId: PivotStyleId;
    }
  | {
      kind: "setPivotTableStyleOption";
      pivotTableId: string;
      option: SpreadsheetPivotTableStyleOptionId;
      value: boolean;
    }
  | {
      kind: "setPivotTableRowMemberExpanded";
      pivotTableId: string;
      memberId: string;
      expanded: boolean;
    }
  | {
      kind: "setPivotTableColumnMemberExpanded";
      pivotTableId: string;
      memberId: string;
      expanded: boolean;
    }
  | {
      kind: "groupPivotTableItems";
      pivotTableId: string;
      fieldId: string;
      groupId: string;
      name: string;
      items: readonly CellValue[];
    }
  | {
      kind: "ungroupPivotTableItems";
      pivotTableId: string;
      fieldId: string;
      groupIds: readonly string[];
    }
  | {
      kind: "configurePivotTableManualGrouping";
      pivotTableId: string;
      fieldId: string;
      fieldName: string;
      groups: readonly {
        id: string;
        name: string;
      }[];
    };

export type SpreadsheetPivotTableCommandErrorCode =
  | "invalidCommand"
  | "missingPivotTable"
  | "detailsUnavailable"
  | "detailsFailed"
  | "selectionUnavailable"
  | "invalidDestination"
  | "invalidSource"
  | "refreshFailed"
  | "moveFailed"
  | "duplicateFailed"
  | "changeSourceFailed"
  | "missingMember"
  | "invalidGrouping"
  | "updateFailed"
  | "deleteFailed";

export type SpreadsheetPivotTableCommandResult =
  | {
      ok: true;
      changed: boolean;
      pivotTableId: string;
      destinationSheetId?: string;
      recordCount?: number;
    }
  | {
      ok: false;
      code: SpreadsheetPivotTableCommandErrorCode;
      error?: PivotRefreshError;
    };

type PreparedPivotTableDefinitionCommand =
  | {
      status: "complete";
      result: SpreadsheetPivotTableCommandResult;
    }
  | {
      status: "ready";
      definition: PivotDefinition;
    };

export type SpreadsheetPivotTableFieldCommand =
  | {
      kind: "addPivotTableField";
      pivotTableId: string;
      fieldId: string;
      area: SpreadsheetPivotTableFieldArea;
      toIndex?: number;
    }
  | {
      kind: "movePivotTableField";
      pivotTableId: string;
      itemId: string;
      fromArea: SpreadsheetPivotTableFieldArea;
      toArea: SpreadsheetPivotTableFieldArea;
      toIndex?: number;
    }
  | {
      kind: "removePivotTableField";
      pivotTableId: string;
      itemId: string;
      area: SpreadsheetPivotTableFieldArea;
    }
  | {
      kind: "reorderPivotTableField";
      pivotTableId: string;
      itemId: string;
      area: SpreadsheetPivotTableFieldArea;
      toIndex: number;
    }
  | {
      kind: "setPivotTableMeasureAggregation";
      pivotTableId: string;
      measureId: string;
      aggregation: PivotAggregation;
    }
  | {
      kind: "setPivotTableMeasureCaption";
      pivotTableId: string;
      measureId: string;
      caption: string;
    }
  | {
      kind: "setPivotTableMeasureSettings";
      pivotTableId: string;
      measureId: string;
      caption: string;
      displayFormat?: string;
      valueCalculation: PivotValueCalculation;
    }
  | {
      kind: "setPivotTableFilterSelection";
      pivotTableId: string;
      filterId: string;
      selectedMemberKeys: readonly string[];
    }
  | {
      kind: "clearPivotTableFilter";
      pivotTableId: string;
      filterId: string;
    }
  | {
      kind: "setPivotTableFieldItemFilterSelection";
      pivotTableId: string;
      fieldId: string;
      selectedMemberKeys: readonly string[];
    }
  | {
      kind: "clearPivotTableFieldItemFilter";
      pivotTableId: string;
      fieldId: string;
    }
  | {
      kind: "setPivotTableFieldLabelFilter";
      pivotTableId: string;
      fieldId: string;
      operator: PivotLabelFilterOperator;
      value: string;
    }
  | {
      kind: "clearPivotTableFieldLabelFilter";
      pivotTableId: string;
      fieldId: string;
    }
  | {
      kind: "setPivotTableFieldValueFilter";
      pivotTableId: string;
      fieldId: string;
      measureId: string;
      operator: PivotValueFilterOperator;
      value: string;
      secondValue?: string;
    }
  | {
      kind: "clearPivotTableFieldValueFilter";
      pivotTableId: string;
      fieldId: string;
    }
  | {
      kind: "setPivotTableFieldRankFilter";
      pivotTableId: string;
      fieldId: string;
      measureId: string;
      direction: PivotRankFilterDirection;
      count: string;
    }
  | {
      kind: "clearPivotTableFieldRankFilter";
      pivotTableId: string;
      fieldId: string;
    }
  | {
      kind: "clearPivotTableFieldFilters";
      pivotTableId: string;
      fieldId: string;
    }
  | {
      kind: "setPivotTableFieldSubtotal";
      pivotTableId: string;
      fieldId: string;
      mode: PivotSubtotalMode;
    }
  | {
      kind: "setPivotTableFieldShowItemsWithNoData";
      pivotTableId: string;
      fieldId: string;
      value: boolean;
    }
  | {
      kind: "setPivotTableFieldDateGrouping";
      pivotTableId: string;
      fieldId: string;
      levels: readonly PivotDateGroupingLevel[];
    }
  | {
      kind: "setPivotTableFieldNumericGrouping";
      pivotTableId: string;
      fieldId: string;
      start: string;
      end: string;
      step: string;
    }
  | {
      kind: "clearPivotTableFieldNumericGrouping";
      pivotTableId: string;
      fieldId: string;
    }
  | {
      kind: "setPivotTableFieldSort";
      pivotTableId: string;
      fieldId: string;
      direction: PivotSortDirection;
      by: PivotSortBy;
    }
  | {
      kind: "clearPivotTableFieldSort";
      pivotTableId: string;
      fieldId: string;
    };

export type SpreadsheetPivotTableFieldCommandErrorCode =
  | "invalidCommand"
  | "missingPivotTable"
  | "invalidSource"
  | "unknownField"
  | "missingItem"
  | "duplicatePlacement"
  | "minimumMeasure"
  | "invalidCaption"
  | "duplicateCaption"
  | "invalidNumberFormat"
  | "invalidFilterSelection"
  | "invalidLabelFilter"
  | "invalidValueFilter"
  | "invalidRankFilter"
  | "invalidShowItemsWithNoData"
  | "invalidDateGrouping"
  | "invalidNumericGrouping"
  | "invalidSubtotal"
  | "invalidSort"
  | "updateFailed";

export type SpreadsheetPivotTableFieldCommandResult =
  | {
      ok: true;
      changed: boolean;
      pivotTable: SpreadsheetPivotTable;
    }
  | {
      ok: false;
      code: SpreadsheetPivotTableFieldCommandErrorCode;
      error?: PivotRefreshError;
    };

export interface PivotTableSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
}

export interface PivotTableSessionStatePatch {
  activeSheetId?: string;
  editingCell?: CellCoord | null;
  editingSheetId?: string | null;
  editCursorPos?: number;
  editorSelectionEnd?: number;
  editorSelectionStart?: number;
  editValue?: string;
  formulaAutocompleteIndex?: number;
  formulaRefAnchor?: CellCoord | null;
  formulaRefCurrent?: CellCoord | null;
  formulaRefInsertPos?: number;
  formulaRefLength?: number;
  formulaRefSheetId?: string | null;
  formulaSignatureOptionIndex?: number;
  selectedSheetObjectId?: string | null;
  selection?: SelectionState;
}

export interface PivotTableSessionContext
  extends SessionKernel<PivotTableSessionState, PivotTableSessionStatePatch> {
  buildSelectionState(anchor: CellCoord, extent: CellCoord, sheetId: string): SelectionState;
  notify(): void;
  resetEditingState(sheetId: string): PivotTableSessionStatePatch;
  setSelectionFocus(coord: CellCoord, sheetId: string): CellCoord;
  withDocumentHistoryResultAsync<T>(
    action: () => Promise<T>,
    shouldRecord?: (result: T) => boolean,
  ): Promise<T>;
}

export interface SpreadsheetPivotTableSessionApi {
  createFromSelection(
    destination?: SpreadsheetPivotTableDestinationInput,
  ): SpreadsheetCreatePivotTableResult;
  dispatchCommand(command: unknown): SpreadsheetPivotTableCommandResult;
  dispatchCommandAsync(
    command: unknown,
  ): Promise<SpreadsheetPivotTableCommandResult>;
  dispatchCreateCommand(command: unknown): SpreadsheetCreatePivotTableResult;
  dispatchFieldCommand(command: unknown): SpreadsheetPivotTableFieldCommandResult;
  dispatchFieldCommandAsync(
    command: unknown,
  ): Promise<SpreadsheetPivotTableFieldCommandResult>;
  cancelComputation(pivotTableId: string): boolean;
  clearActiveGridFilterMenuTarget(): void;
  getActiveGridFilterMenuReadModel():
    | SpreadsheetPivotTableGridFilterMenuReadModel
    | null;
  getActiveGridFilterMenuTarget():
    | SpreadsheetPivotTableGridFilterMenuTarget
    | null;
  getActivePivotTableId(): string | null;
  getFieldListReadModel(): SpreadsheetPivotTableFieldListReadModel | null;
  getGridOverlayReadModel(
    query?: SpreadsheetPivotTableGridOverlayQuery,
  ): SpreadsheetPivotTableGridOverlayReadModel | null;
  getInsertReadModel(): SpreadsheetPivotTableInsertReadModel;
  getManualGroupingReadModel():
    | SpreadsheetPivotTableManualGroupingReadModel
    | null;
  getShowDetailsReadModel(): SpreadsheetPivotTableShowDetailsReadModel | null;
  getSelectionReadModel(): SpreadsheetPivotTableSelectionReadModel | null;
  setActiveGridFilterMenuTarget(
    target: SpreadsheetPivotTableGridFilterMenuTarget | null,
  ): boolean;
}

interface PreparedPivotSource {
  source: PivotSource;
  resolved: ResolvedPivotSource;
  label: string;
}

type PreparePivotSourceResult =
  | { ok: true; prepared: PreparedPivotSource }
  | {
      ok: false;
      code: SpreadsheetPivotTableInsertErrorCode;
    };

type PreparedPivotTableFieldCommand =
  | {
      status: "complete";
      result: SpreadsheetPivotTableFieldCommandResult;
    }
  | {
      status: "ready";
      definition: PivotDefinition;
      pivotTable: SpreadsheetPivotTable;
    };

type ResolvedPivotTableDestination =
  | {
      kind: "newSheet";
    }
  | {
      kind: "existingSheet";
      sheetId: string;
      anchor: CellCoord;
    };

interface PivotFieldProfile {
  id: string;
  kind: PivotSourceFieldKind;
  name: string;
  isNumeric: boolean;
}

const FIRST_CELL: CellCoord = { row: 0, col: 0 };
const PIVOT_FIELD_AREAS: readonly SpreadsheetPivotTableFieldArea[] = [
  "filters",
  "columns",
  "rows",
  "values",
];
const PIVOT_AGGREGATIONS: readonly PivotAggregation[] = [
  "sum",
  "count",
  "countNumbers",
  "average",
  "min",
  "max",
];
const PIVOT_GRAND_TOTAL_MODES: readonly PivotGrandTotalMode[] = [
  "rowsAndColumns",
  "rowsOnly",
  "columnsOnly",
  "off",
];
const PIVOT_REPORT_LAYOUTS: readonly PivotReportLayout[] = [
  "compact",
  "outline",
  "tabular",
];
const PIVOT_STYLE_IDS: readonly PivotStyleId[] = [
  "none",
  "lightGreen",
  "mediumGreen",
];
const PIVOT_STYLE_OPTION_IDS:
  readonly SpreadsheetPivotTableStyleOptionId[] = [
  "showRowHeaders",
  "showColumnHeaders",
  "bandedRows",
  "bandedColumns",
];
const PIVOT_SUBTOTAL_MODES: readonly PivotSubtotalMode[] = [
  "none",
  "automatic",
];
const PIVOT_DATE_GROUPING_PRESETS: readonly {
  id: SpreadsheetPivotTableDateGroupingPresetId;
  levels: readonly PivotDateGroupingLevel[];
}[] = [
  { id: "none", levels: [] },
  { id: "years", levels: ["year"] },
  { id: "quarters", levels: ["quarter"] },
  { id: "months", levels: ["month"] },
  { id: "days", levels: ["day"] },
  { id: "yearsQuarters", levels: ["year", "quarter"] },
  { id: "yearsMonths", levels: ["year", "month"] },
  { id: "quartersMonths", levels: ["quarter", "month"] },
  {
    id: "yearsQuartersMonths",
    levels: ["year", "quarter", "month"],
  },
  { id: "yearsMonthsDays", levels: ["year", "month", "day"] },
  {
    id: "yearsQuartersMonthsDays",
    levels: ["year", "quarter", "month", "day"],
  },
];
const MAX_PIVOT_MEASURE_CAPTION_LENGTH = 255;
const MAX_PIVOT_MEASURE_DISPLAY_FORMAT_LENGTH = 255;
const MAX_PIVOT_LABEL_FILTER_VALUE_LENGTH = 255;
const MAX_PIVOT_VALUE_FILTER_VALUE_LENGTH = 255;
const MAX_PIVOT_RANK_FILTER_COUNT = 1_000;
const MAX_PIVOT_NUMERIC_GROUPING_VALUE_LENGTH = 64;

export class PivotTableSessionFacet implements SpreadsheetPivotTableSessionApi {
  private activeGridFilterMenuTarget:
    | SpreadsheetPivotTableGridFilterMenuTarget
    | null = null;
  private readonly computations: PivotTableComputationController;

  constructor(private readonly context: PivotTableSessionContext) {
    this.computations = new PivotTableComputationController(
      () => this.context.notify(),
    );
  }

  getInsertReadModel(): SpreadsheetPivotTableInsertReadModel {
    const prepared = this.prepareSource();
    const destinationSheets = createPivotTableDestinationSheetReadModels(
      this.context.engine.getState(),
    );
    const destination: SpreadsheetPivotTableDestinationInput = {
      kind: "newSheet",
    };
    if (!prepared.ok) {
      return {
        canCreate: false,
        destination,
        destinationSheets,
        source: null,
        fields: [],
        errorCode: prepared.code,
      };
    }

    const profiles = createFieldProfiles(prepared.prepared.resolved);
    const hasNumericField = profiles.some((field) => field.isNumeric);
    return {
      canCreate: true,
      destination,
      destinationSheets,
      source: {
        kind: prepared.prepared.source.kind,
        label: prepared.prepared.label,
      },
      fields: profiles.map((field, index) => ({
        ...field,
        defaultAreas: field.isNumeric
          ? ["values"]
          : !hasNumericField && index === 0
            ? ["rows", "values"]
            : ["rows"],
      })),
    };
  }

  createFromSelection(
    destination: SpreadsheetPivotTableDestinationInput = {
      kind: "newSheet",
    },
  ): SpreadsheetCreatePivotTableResult {
    const prepared = this.prepareSource();
    if (!prepared.ok) {
      return { ok: false, code: prepared.code };
    }
    const resolvedDestination = resolvePivotTableDestination(
      destination,
      this.context.engine.getState(),
    );
    if (!resolvedDestination) {
      return { ok: false, code: "invalidDestination" };
    }

    const definition = createInitialDefinition(prepared.prepared.resolved);
    const result = this.context.withDocumentHistoryResult(
      (): SpreadsheetCreatePivotTableResult => {
        const createdDestinationSheet = resolvedDestination.kind === "newSheet";
        const destinationSheetId = createdDestinationSheet
          ? this.context.engine.addSheet()
          : resolvedDestination.sheetId;
        const anchor = resolvedDestination.kind === "newSheet"
          ? FIRST_CELL
          : resolvedDestination.anchor;
        const source = this.context.engine.addPivotSource(prepared.prepared.source);
        if (!source) {
          if (createdDestinationSheet) {
            this.context.engine.removeSheet(destinationSheetId);
          }
          return { ok: false, code: "creationFailed" };
        }

        const created = this.context.engine.createPivotTable({
          sourceId: source.id,
          sheetId: destinationSheetId,
          anchor,
          definition,
        });
        if (!created.ok) {
          this.context.engine.removePivotSource(source.id);
          if (createdDestinationSheet) {
            this.context.engine.removeSheet(destinationSheetId);
          }
          return {
            ok: false,
            code: "creationFailed",
            error: created.error,
          };
        }

        return {
          ok: true,
          pivotTable: created.pivotTable,
          source,
        };
      },
      (created) => created.ok,
    );

    if (!result.ok) return result;

    this.context.setSelectionFocus(
      result.pivotTable.anchor,
      result.pivotTable.sheetId,
    );
    this.context.setState({
      activeSheetId: result.pivotTable.sheetId,
      selection: this.context.buildSelectionState(
        result.pivotTable.anchor,
        result.pivotTable.anchor,
        result.pivotTable.sheetId,
      ),
      selectedSheetObjectId: null,
      ...this.context.resetEditingState(result.pivotTable.sheetId),
    });
    this.context.dismissClipboardOverlay();
    return result;
  }

  dispatchCreateCommand(command: unknown): SpreadsheetCreatePivotTableResult {
    if (!isSpreadsheetCreatePivotTableCommand(command)) {
      return { ok: false, code: "invalidSelection" };
    }
    return this.createFromSelection(command.destination);
  }

  async dispatchCommandAsync(
    command: unknown,
  ): Promise<SpreadsheetPivotTableCommandResult> {
    if (!isSpreadsheetPivotTableCommand(command)) {
      return { ok: false, code: "invalidCommand" };
    }

    if (command.kind === "refreshAllPivotTables") {
      return this.computations.enqueueAll(
        Object.keys(this.context.engine.getPivotTables()),
        () => this.dispatchCommandAsyncNow(command),
      );
    }

    return this.computations.enqueue(
      command.pivotTableId,
      () => this.dispatchCommandAsyncNow(command),
    );
  }

  private async dispatchCommandAsyncNow(
    command: SpreadsheetPivotTableCommand,
  ): Promise<SpreadsheetPivotTableCommandResult> {
    const pivotTable = this.context.engine.getPivotTable(command.pivotTableId);
    if (!pivotTable) return { ok: false, code: "missingPivotTable" };

    if (command.kind === "refreshPivotTable") {
      const refreshed = await this.computations.run(
        pivotTable.id,
        () => this.context.engine.refreshPivotTableAsync(pivotTable.id),
      );
      if (isCanceledPivotComputation(refreshed)) {
        return {
          ok: true,
          changed: false,
          pivotTableId: pivotTable.id,
        };
      }
      return refreshed.ok
        ? {
            ok: true,
            changed: true,
            pivotTableId: pivotTable.id,
          }
        : {
            ok: false,
            code: "refreshFailed",
            error: refreshed.error,
          };
    }

    if (command.kind === "refreshAllPivotTables") {
      const pivotTableIds = Object.keys(this.context.engine.getPivotTables());
      const refreshed = await this.computations.runAll(
        pivotTableIds,
        () => this.context.engine.refreshAllPivotTablesAsync(),
      );
      if (!refreshed.ok && refreshed.error.code === "computationCanceled") {
        return {
          ok: true,
          changed: false,
          pivotTableId: pivotTable.id,
        };
      }
      return refreshed.ok
        ? {
            ok: true,
            changed: refreshed.pivotTables.length > 0,
            pivotTableId: pivotTable.id,
          }
        : {
            ok: false,
            code: "refreshFailed",
            error: refreshed.error,
          };
    }

    const prepared = this.prepareDefinitionCommand(command, pivotTable);
    if (prepared) {
      if (prepared.status === "complete") return prepared.result;
      return this.context.withDocumentHistoryResultAsync(
        async (): Promise<SpreadsheetPivotTableCommandResult> => {
          const updated = await this.computations.run(
            pivotTable.id,
            () => this.context.engine.updatePivotTableDefinitionAsync(
              pivotTable.id,
              prepared.definition,
            ),
          );
          if (isCanceledPivotComputation(updated)) {
            return {
              ok: true,
              changed: false,
              pivotTableId: pivotTable.id,
            };
          }
          return updated.ok
            ? {
                ok: true,
                changed: true,
                pivotTableId: pivotTable.id,
              }
            : {
                ok: false,
                code: "updateFailed",
                error: updated.error,
              };
        },
        (result) => result.ok && result.changed,
      );
    }

    return this.dispatchCommand(command);
  }

  dispatchCommand(command: unknown): SpreadsheetPivotTableCommandResult {
    if (!isSpreadsheetPivotTableCommand(command)) {
      return { ok: false, code: "invalidCommand" };
    }

    const pivotTable = this.context.engine.getPivotTable(command.pivotTableId);
    if (!pivotTable) return { ok: false, code: "missingPivotTable" };

    if (command.kind === "selectPivotTableRegion") {
      const ranges = getPivotTableSelectionRanges(
        this.context.engine.getPivotTableResultState(pivotTable.id),
        command.target,
      );
      if (ranges.length === 0) {
        return { ok: false, code: "selectionUnavailable" };
      }
      const state = this.context.getState();
      const activeCell = ranges.some((range) => isCellInRange(
        range,
        state.selection.activeCell.row,
        state.selection.activeCell.col,
      ))
        ? state.selection.activeCell
        : ranges[0]!.start;
      const selectionFocus = this.context.setSelectionFocus(
        activeCell,
        pivotTable.sheetId,
      );
      this.context.setState({
        activeSheetId: pivotTable.sheetId,
        selection: {
          activeCell: selectionFocus,
          ranges: ranges.map((range) => ({
            start: { ...range.start },
            end: { ...range.end },
          })),
        },
        selectedSheetObjectId: null,
        ...this.context.resetEditingState(pivotTable.sheetId),
      });
      this.context.dismissClipboardOverlay();
      return {
        ok: true,
        changed: true,
        pivotTableId: pivotTable.id,
      };
    }

    if (command.kind === "showPivotTableDetails") {
      const details = this.context.engine.getPivotTableDetailsAtCell(
        command.sheetId,
        command.row,
        command.col,
      );
      if (!details.ok || details.pivotTableId !== pivotTable.id) {
        return { ok: false, code: "detailsUnavailable" };
      }
      const result = this.context.withDocumentHistoryResult(
        (): SpreadsheetPivotTableCommandResult => {
          this.context.engine.ensureGridSize(
            details.records.length + 1,
            details.fields.length,
          );
          const destinationSheetId = this.context.engine.addSheet();
          const writes = createPivotDetailsCellWrites(
            destinationSheetId,
            details.fields,
            details.records.map((record) => record.values),
          );
          this.context.engine.writeCells(writes);
          return {
            ok: true,
            changed: true,
            pivotTableId: pivotTable.id,
            destinationSheetId,
            recordCount: details.records.length,
          };
        },
        (commandResult) => commandResult.ok && commandResult.changed,
      );
      if (!result.ok || !result.destinationSheetId) {
        return result.ok ? { ok: false, code: "detailsFailed" } : result;
      }
      this.context.setSelectionFocus(FIRST_CELL, result.destinationSheetId);
      this.context.setState({
        activeSheetId: result.destinationSheetId,
        selection: this.context.buildSelectionState(
          FIRST_CELL,
          FIRST_CELL,
          result.destinationSheetId,
        ),
        selectedSheetObjectId: null,
        ...this.context.resetEditingState(result.destinationSheetId),
      });
      this.context.dismissClipboardOverlay();
      return result;
    }

    const prepared = this.prepareDefinitionCommand(command, pivotTable);
    if (prepared) {
      if (prepared.status === "complete") return prepared.result;
      return this.context.withDocumentHistoryResult(
        (): SpreadsheetPivotTableCommandResult => {
          const updated = this.context.engine.updatePivotTableDefinition(
            pivotTable.id,
            prepared.definition,
          );
          return updated.ok
            ? {
                ok: true,
                changed: true,
                pivotTableId: pivotTable.id,
              }
            : {
                ok: false,
                code: "updateFailed",
                error: updated.error,
              };
        },
        (commandResult) => commandResult.ok && commandResult.changed,
      );
    }

    if (command.kind === "refreshPivotTable") {
      const refreshed = this.context.engine.refreshPivotTable(pivotTable.id);
      return refreshed.ok
        ? {
            ok: true,
            changed: true,
            pivotTableId: pivotTable.id,
          }
        : {
            ok: false,
            code: "refreshFailed",
            error: refreshed.error,
          };
    }

    if (command.kind === "refreshAllPivotTables") {
      const refreshed = this.context.engine.refreshAllPivotTables();
      return refreshed.ok
        ? {
            ok: true,
            changed: refreshed.pivotTables.length > 0,
            pivotTableId: pivotTable.id,
          }
        : {
            ok: false,
            code: "refreshFailed",
            error: refreshed.error,
          };
    }

    if (command.kind === "setPivotSourceRefreshPolicy") {
      const source = this.context.engine.getPivotSource(pivotTable.sourceId);
      if (!source) return { ok: false, code: "invalidSource" };
      const currentPolicy = source.refreshPolicy ?? "manual";
      if (currentPolicy === command.policy) {
        return {
          ok: true,
          changed: false,
          pivotTableId: pivotTable.id,
        };
      }
      return this.context.withDocumentHistoryResult(
        (): SpreadsheetPivotTableCommandResult => {
          const updated = this.context.engine.setPivotSourceRefreshPolicy(
            source.id,
            command.policy,
          );
          return updated
            ? {
                ok: true,
                changed: true,
                pivotTableId: pivotTable.id,
              }
            : { ok: false, code: "invalidSource" };
        },
        (commandResult) => commandResult.ok && commandResult.changed,
      );
    }

    if (command.kind === "changePivotTableSource") {
      const currentSource = this.context.engine.getPivotSource(
        pivotTable.sourceId,
      );
      if (!currentSource) return { ok: false, code: "invalidSource" };

      const prepared = prepareChangedPivotRangeSource(
        this.context,
        currentSource,
        command.source,
      );
      if (!prepared.ok) return { ok: false, code: "invalidSource" };
      if (!prepared.changed) {
        return {
          ok: true,
          changed: false,
          pivotTableId: pivotTable.id,
        };
      }

      return this.context.withDocumentHistoryResult(
        (): SpreadsheetPivotTableCommandResult => {
          const updated = this.context.engine.updatePivotSource(
            prepared.source,
          );
          return updated.ok
            ? {
                ok: true,
                changed: true,
                pivotTableId: pivotTable.id,
              }
            : {
                ok: false,
                code: "changeSourceFailed",
                error: updated.error,
              };
        },
        (result) => result.ok && result.changed,
      );
    }

    if (command.kind === "duplicatePivotTable") {
      const destination = resolvePivotTableDestination(
        command.destination,
        this.context.engine.getState(),
      );
      if (!destination || destination.kind !== "existingSheet") {
        return { ok: false, code: "invalidDestination" };
      }

      const duplicated = this.context.withDocumentHistoryResult(
        (): SpreadsheetPivotTableCommandResult => {
          const duplicateResult = this.context.engine.duplicatePivotTable(
            pivotTable.id,
            destination,
          );
          return duplicateResult.ok
            ? {
                ok: true,
                changed: true,
                pivotTableId: duplicateResult.pivotTable.id,
              }
            : {
                ok: false,
                code: "duplicateFailed",
                error: duplicateResult.error,
              };
        },
        (duplicateResult) => duplicateResult.ok && duplicateResult.changed,
      );
      if (!duplicated.ok) return duplicated;

      this.context.setSelectionFocus(destination.anchor, destination.sheetId);
      this.context.setState({
        activeSheetId: destination.sheetId,
        selection: this.context.buildSelectionState(
          destination.anchor,
          destination.anchor,
          destination.sheetId,
        ),
        selectedSheetObjectId: null,
        ...this.context.resetEditingState(destination.sheetId),
      });
      this.context.dismissClipboardOverlay();
      return duplicated;
    }

    if (command.kind === "movePivotTable") {
      const destination = resolvePivotTableDestination(
        command.destination,
        this.context.engine.getState(),
      );
      if (!destination || destination.kind !== "existingSheet") {
        return { ok: false, code: "invalidDestination" };
      }
      if (
        pivotTable.sheetId === destination.sheetId
        && pivotTable.anchor.row === destination.anchor.row
        && pivotTable.anchor.col === destination.anchor.col
      ) {
        return {
          ok: true,
          changed: false,
          pivotTableId: pivotTable.id,
        };
      }

      const moved = this.context.withDocumentHistoryResult(
        (): SpreadsheetPivotTableCommandResult => {
          const moveResult = this.context.engine.movePivotTable(
            pivotTable.id,
            destination,
          );
          return moveResult.ok
            ? {
                ok: true,
                changed: true,
                pivotTableId: pivotTable.id,
              }
            : {
                ok: false,
                code: "moveFailed",
                error: moveResult.error,
              };
        },
        (moveResult) => moveResult.ok && moveResult.changed,
      );
      if (!moved.ok) return moved;

      this.context.setSelectionFocus(destination.anchor, destination.sheetId);
      this.context.setState({
        activeSheetId: destination.sheetId,
        selection: this.context.buildSelectionState(
          destination.anchor,
          destination.anchor,
          destination.sheetId,
        ),
        selectedSheetObjectId: null,
        ...this.context.resetEditingState(destination.sheetId),
      });
      this.context.dismissClipboardOverlay();
      return moved;
    }

    return this.context.withDocumentHistoryResult(
      (): SpreadsheetPivotTableCommandResult => {
        if (!this.context.engine.removePivotTable(pivotTable.id)) {
          return { ok: false, code: "deleteFailed" };
        }
        this.context.engine.removePivotSource(pivotTable.sourceId);
        return {
          ok: true,
          changed: true,
          pivotTableId: pivotTable.id,
        };
      },
      (result) => result.ok,
    );
  }

  private prepareDefinitionCommand(
    command: SpreadsheetPivotTableCommand,
    pivotTable: SpreadsheetPivotTable,
  ): PreparedPivotTableDefinitionCommand | null {
    if (command.kind === "setPivotTableGrandTotalMode") {
      const currentMode = pivotTable.definition.grandTotalMode
        ?? DEFAULT_PIVOT_GRAND_TOTAL_MODE;
      return currentMode === command.mode
        ? completePivotTableCommand(pivotTable.id)
        : {
            status: "ready",
            definition: {
              ...pivotTable.definition,
              grandTotalMode: command.mode,
            },
          };
    }

    if (command.kind === "setPivotTableReportLayout") {
      const currentLayout = pivotTable.definition.reportLayout
        ?? DEFAULT_PIVOT_REPORT_LAYOUT;
      return currentLayout === command.layout
        ? completePivotTableCommand(pivotTable.id)
        : {
            status: "ready",
            definition: {
              ...pivotTable.definition,
              reportLayout: command.layout,
            },
          };
    }

    if (command.kind === "setPivotTableRepeatItemLabels") {
      const currentValue = pivotTable.definition.repeatItemLabels
        ?? DEFAULT_PIVOT_REPEAT_ITEM_LABELS;
      return currentValue === command.repeat
        ? completePivotTableCommand(pivotTable.id)
        : {
            status: "ready",
            definition: {
              ...pivotTable.definition,
              repeatItemLabels: command.repeat,
            },
          };
    }

    if (
      command.kind === "setPivotTableStyle"
      || command.kind === "setPivotTableStyleOption"
    ) {
      const currentStyle = normalizePivotStyleOptions(
        pivotTable.definition.style,
      );
      const nextStyle: PivotStyleOptions = command.kind === "setPivotTableStyle"
        ? {
            ...currentStyle,
            styleId: command.styleId,
          }
        : {
            ...currentStyle,
            [command.option]: command.value,
          };
      if (arePivotStylesEqual(currentStyle, nextStyle)) {
        return completePivotTableCommand(pivotTable.id);
      }
      return {
        status: "ready",
        definition: {
          ...pivotTable.definition,
          style: nextStyle,
        },
      };
    }

    if (
      command.kind === "groupPivotTableItems"
      || command.kind === "ungroupPivotTableItems"
      || command.kind === "configurePivotTableManualGrouping"
    ) {
      const prepared = preparePivotTableManualGroupingCommand(
        this.context.engine,
        pivotTable,
        command,
      );
      if (!prepared.ok) {
        return {
          status: "complete",
          result: { ok: false, code: "invalidGrouping" },
        };
      }
      return prepared.changed
        ? { status: "ready", definition: prepared.definition }
        : completePivotTableCommand(pivotTable.id);
    }

    if (
      command.kind === "setPivotTableRowMemberExpanded"
      || command.kind === "setPivotTableColumnMemberExpanded"
    ) {
      const isRowAxis = command.kind === "setPivotTableRowMemberExpanded";
      const result = this.context.engine
        .getPivotTableResultState(pivotTable.id)?.result;
      const member = result
        ? findPivotMemberNode(
            isRowAxis ? result.rowTree : result.columnTree,
            command.memberId,
          )
        : null;
      if (!member || member.children.length === 0) {
        return {
          status: "complete",
          result: { ok: false, code: "missingMember" },
        };
      }
      const collapsedMemberIds = new Set(
        isRowAxis
          ? pivotTable.definition.collapsedRowMemberIds ?? []
          : pivotTable.definition.collapsedColumnMemberIds ?? [],
      );
      const isExpanded = !collapsedMemberIds.has(command.memberId);
      if (isExpanded === command.expanded) {
        return completePivotTableCommand(pivotTable.id);
      }
      if (command.expanded) {
        collapsedMemberIds.delete(command.memberId);
      } else {
        collapsedMemberIds.add(command.memberId);
      }
      return {
        status: "ready",
        definition: isRowAxis
          ? {
              ...pivotTable.definition,
              collapsedRowMemberIds: [...collapsedMemberIds],
            }
          : {
              ...pivotTable.definition,
              collapsedColumnMemberIds: [...collapsedMemberIds],
            },
      };
    }

    return null;
  }

  dispatchFieldCommand(command: unknown): SpreadsheetPivotTableFieldCommandResult {
    if (!isSpreadsheetPivotTableFieldCommand(command)) {
      return { ok: false, code: "invalidCommand" };
    }
    const prepared = this.prepareFieldCommand(command);
    if (prepared.status === "complete") return prepared.result;

    return this.context.withDocumentHistoryResult(
      (): SpreadsheetPivotTableFieldCommandResult => {
        const updated = this.context.engine.updatePivotTableDefinition(
          prepared.pivotTable.id,
          prepared.definition,
        );
        return updated.ok
          ? {
              ok: true,
              changed: true,
              pivotTable: updated.pivotTable,
            }
          : {
              ok: false,
              code: "updateFailed",
              error: updated.error,
            };
      },
      (result) => result.ok && result.changed,
    );
  }

  async dispatchFieldCommandAsync(
    command: unknown,
  ): Promise<SpreadsheetPivotTableFieldCommandResult> {
    if (!isSpreadsheetPivotTableFieldCommand(command)) {
      return { ok: false, code: "invalidCommand" };
    }
    return this.computations.enqueue(
      command.pivotTableId,
      () => this.dispatchFieldCommandAsyncNow(command),
    );
  }

  private async dispatchFieldCommandAsyncNow(
    command: SpreadsheetPivotTableFieldCommand,
  ): Promise<SpreadsheetPivotTableFieldCommandResult> {
    const prepared = this.prepareFieldCommand(command);
    if (prepared.status === "complete") return prepared.result;

    return this.context.withDocumentHistoryResultAsync(
      async (): Promise<SpreadsheetPivotTableFieldCommandResult> => {
        const updated = await this.computations.run(
          prepared.pivotTable.id,
          () => this.context.engine.updatePivotTableDefinitionAsync(
            prepared.pivotTable.id,
            prepared.definition,
          ),
        );
        if (isCanceledPivotComputation(updated)) {
          return {
            ok: true,
            changed: false,
            pivotTable:
              this.context.engine.getPivotTable(prepared.pivotTable.id)
              ?? prepared.pivotTable,
          };
        }
        return updated.ok
          ? {
              ok: true,
              changed: true,
              pivotTable: updated.pivotTable,
            }
          : {
              ok: false,
              code: "updateFailed",
              error: updated.error,
            };
      },
      (result) => result.ok && result.changed,
    );
  }

  cancelComputation(pivotTableId: string): boolean {
    return this.computations.cancel(pivotTableId);
  }

  clearActiveGridFilterMenuTarget(): void {
    this.setActiveGridFilterMenuTarget(null);
  }

  getActiveGridFilterMenuReadModel():
    | SpreadsheetPivotTableGridFilterMenuReadModel
    | null {
    const target = this.activeGridFilterMenuTarget;
    if (!target) return null;
    const match = this.getActiveGeneratedCell();
    return match
      ? createPivotTableGridFilterMenuReadModel(
          this.context.engine,
          match,
          target,
        )
      : null;
  }

  getActiveGridFilterMenuTarget():
    | SpreadsheetPivotTableGridFilterMenuTarget
    | null {
    return this.activeGridFilterMenuTarget
      ? clonePivotTableGridFilterMenuTarget(this.activeGridFilterMenuTarget)
      : null;
  }

  getActivePivotTableId(): string | null {
    return this.getActiveGeneratedCell()?.pivotTableId ?? null;
  }

  getManualGroupingReadModel():
    | SpreadsheetPivotTableManualGroupingReadModel
    | null {
    return createPivotTableManualGroupingReadModel(
      this.context.engine,
      this.context.getState(),
    );
  }

  getShowDetailsReadModel(): SpreadsheetPivotTableShowDetailsReadModel | null {
    const state = this.context.getState();
    if (state.editingCell) return null;
    const match = this.getActiveGeneratedCell();
    if (!match) return null;
    const canShowDetails = this.context.engine.canShowPivotTableDetailsAtCell(
      state.activeSheetId,
      state.selection.activeCell.row,
      state.selection.activeCell.col,
    );
    if (!canShowDetails) return null;
    return {
      command: {
        kind: "showPivotTableDetails",
        pivotTableId: match.pivotTableId,
        sheetId: state.activeSheetId,
        row: state.selection.activeCell.row,
        col: state.selection.activeCell.col,
      },
    };
  }

  getSelectionReadModel(): SpreadsheetPivotTableSelectionReadModel | null {
    const state = this.context.getState();
    if (state.editingCell) return null;
    const match = this.getActiveGeneratedCell();
    if (!match) return null;
    const resultState = this.context.engine.getPivotTableResultState(match.pivotTableId);
    if (
      getPivotTableSelectionRanges(resultState, "report").length === 0
      || getPivotTableSelectionRanges(resultState, "labels").length === 0
      || getPivotTableSelectionRanges(resultState, "values").length === 0
    ) {
      return null;
    }
    return {
      pivotTableId: match.pivotTableId,
      selectLabelsCommand: {
        kind: "selectPivotTableRegion",
        pivotTableId: match.pivotTableId,
        target: "labels",
      },
      selectReportCommand: {
        kind: "selectPivotTableRegion",
        pivotTableId: match.pivotTableId,
        target: "report",
      },
      selectValuesCommand: {
        kind: "selectPivotTableRegion",
        pivotTableId: match.pivotTableId,
        target: "values",
      },
    };
  }

  setActiveGridFilterMenuTarget(
    target: SpreadsheetPivotTableGridFilterMenuTarget | null,
  ): boolean {
    if (!target) {
      if (!this.activeGridFilterMenuTarget) return true;
      this.activeGridFilterMenuTarget = null;
      this.context.notify();
      return true;
    }

    const previous = this.activeGridFilterMenuTarget;
    this.activeGridFilterMenuTarget =
      clonePivotTableGridFilterMenuTarget(target);
    if (!this.getActiveGridFilterMenuReadModel()) {
      this.activeGridFilterMenuTarget = previous;
      return false;
    }
    if (arePivotTableGridFilterMenuTargetsEqual(previous, target)) return true;

    this.context.notify();
    return true;
  }

  getFieldListReadModel(): SpreadsheetPivotTableFieldListReadModel | null {
    const match = this.getActiveGeneratedCell();
    if (!match) return null;

    const pivotTable = this.context.engine.getPivotTable(match.pivotTableId);
    if (!pivotTable) return null;
    const source = this.context.engine.getPivotSource(pivotTable.sourceId);
    if (!source) return null;

    let resolved: ResolvedPivotSource;
    try {
      resolved = this.context.engine.resolvePivotSource(source);
    } catch (error) {
      if (error instanceof PivotSourceResolutionError) return null;
      throw error;
    }
    const changeSourceInput = createPivotTableRangeSourceInput(
      source,
      this.context.engine.getState(),
    );
    if (!changeSourceInput) return null;

    const profiles = createFieldProfiles(resolved);
    const fieldById = new Map(profiles.map((field) => [field.id, field]));
    const definition = pivotTable.definition;
    const pivotStyle = normalizePivotStyleOptions(definition.style);
    const numericBackend = this.context.engine.getNumericBackend();
    const spreadsheetSettings = this.context.engine.getSettings();
    const resultState = this.context.engine.getPivotTableResultState(
      pivotTable.id,
    );
    const effectiveSourceFields = resultState?.sourceFields ?? resolved.fields;
    const effectiveSourceMembers = resultState?.sourceMembers ?? null;
    const memberFormatOptions = {
      dateOrderPreference: spreadsheetSettings.dateOrderPreference,
      locale: this.context.engine.getLocale(),
    };
    const fieldItem = (
      area: Exclude<SpreadsheetPivotTableFieldArea, "values">,
      fieldId: string,
      id: string,
      index: number,
      itemCount: number,
      filter?: PivotItemFilter,
    ): SpreadsheetPivotTableFieldAreaItemReadModel => {
      const effectiveAxisFieldIds = getEffectivePivotAxisFieldIds(
        definition,
        fieldId,
      );
      const axisFieldId = effectiveAxisFieldIds.length === 1
        ? effectiveAxisFieldIds[0]!
        : fieldId;
      const axisItemFilter = area === "rows" || area === "columns"
        ? effectiveSourceMembers
          ? createPivotTableAxisItemFilterReadModelFromMembers(
              pivotTable,
              axisFieldId,
              definition.filters.find(
                (candidate): candidate is PivotAxisItemFilter => (
                  candidate.kind === "axisItems"
                  && candidate.fieldId === axisFieldId
                ),
              ),
              effectiveSourceFields,
              effectiveSourceMembers,
              numericBackend,
              memberFormatOptions,
            )
          : createPivotTableAxisItemFilterReadModel(
              pivotTable,
              fieldId,
              definition.filters.find(
                (candidate): candidate is PivotAxisItemFilter => (
                  candidate.kind === "axisItems"
                  && candidate.fieldId === fieldId
                ),
              ),
              resolved,
              numericBackend,
              memberFormatOptions,
            )
        : undefined;
      return createFieldAreaItemReadModel({
        area,
        ...(axisItemFilter ? { axisFieldId, axisItemFilter } : {}),
        definition,
        resolved,
        fieldKind: fieldById.get(fieldId)?.kind,
        fieldId,
        id,
        index,
        itemCount,
        kind: "field",
        label: fieldById.get(fieldId)?.name ?? fieldId,
        numericBackend,
        pivotTable,
        ...(filter
          ? {
              filter: createPivotTableFilterReadModel(
                pivotTable,
                filter,
                resolved,
                numericBackend,
                memberFormatOptions,
              ),
            }
          : {}),
      });
    };

    return {
      isComputing: this.computations.isComputing(pivotTable.id),
      ...(resultState?.lastRefreshError
        ? { lastRefreshError: resultState.lastRefreshError }
        : {}),
      pivotTableId: pivotTable.id,
      name: pivotTable.name,
      sourceLabel: formatPivotSourceLabel(source, this.context.engine.getState()),
      refreshCommand: {
        kind: "refreshPivotTable",
        pivotTableId: pivotTable.id,
      },
      refreshAllCommand: {
        kind: "refreshAllPivotTables",
        pivotTableId: pivotTable.id,
      },
      refreshPolicy: {
        policy: source.refreshPolicy ?? "manual",
        setManualCommand: {
          kind: "setPivotSourceRefreshPolicy",
          pivotTableId: pivotTable.id,
          policy: "manual",
        },
        setOnSourceChangeCommand: {
          kind: "setPivotSourceRefreshPolicy",
          pivotTableId: pivotTable.id,
          policy: "onSourceChange",
        },
      },
      moveCommand: {
        kind: "movePivotTable",
        pivotTableId: pivotTable.id,
        destination: {
          kind: "existingSheet",
          sheetId: pivotTable.sheetId,
          anchor: coordToLabel(pivotTable.anchor),
        },
      },
      duplicateCommand: {
        kind: "duplicatePivotTable",
        pivotTableId: pivotTable.id,
        destination: createPivotTableDuplicateDestination(
          pivotTable,
          resultState,
          this.context.engine.getState(),
        ),
      },
      changeSourceCommand: {
        kind: "changePivotTableSource",
        pivotTableId: pivotTable.id,
        source: changeSourceInput,
      },
      deleteCommand: {
        kind: "deletePivotTable",
        pivotTableId: pivotTable.id,
      },
      destinationSheets: createPivotTableDestinationSheetReadModels(
        this.context.engine.getState(),
      ),
      fields: profiles.map((field) => ({
        ...field,
        areas: getPivotFieldAreas(definition, field.id),
        addCommands: createAddFieldCommandOptions(
          pivotTable,
          definition,
          field.id,
        ),
      })),
      grandTotals: {
        mode: definition.grandTotalMode ?? DEFAULT_PIVOT_GRAND_TOTAL_MODE,
        options: PIVOT_GRAND_TOTAL_MODES.map((mode) => ({
          mode,
          command: {
            kind: "setPivotTableGrandTotalMode",
            pivotTableId: pivotTable.id,
            mode,
          },
        })),
      },
      reportLayout: {
        layout: definition.reportLayout ?? DEFAULT_PIVOT_REPORT_LAYOUT,
        options: PIVOT_REPORT_LAYOUTS.map((layout) => ({
          layout,
          command: {
            kind: "setPivotTableReportLayout",
            pivotTableId: pivotTable.id,
            layout,
          },
        })),
      },
      itemLabels: {
        repeat: definition.repeatItemLabels
          ?? DEFAULT_PIVOT_REPEAT_ITEM_LABELS,
        isEffective: (
          definition.reportLayout ?? DEFAULT_PIVOT_REPORT_LAYOUT
        ) === "tabular",
        options: [true, false].map((repeat) => ({
          repeat,
          command: {
            kind: "setPivotTableRepeatItemLabels",
            pivotTableId: pivotTable.id,
            repeat,
          },
          })),
      },
      style: {
        styleId: pivotStyle.styleId,
        presets: PIVOT_STYLE_IDS.map((styleId) => ({
          styleId,
          command: {
            kind: "setPivotTableStyle",
            pivotTableId: pivotTable.id,
            styleId,
          },
        })),
        options: PIVOT_STYLE_OPTION_IDS.map((option) => {
          return {
            id: option,
            checked: pivotStyle[option],
            command: {
              kind: "setPivotTableStyleOption",
              pivotTableId: pivotTable.id,
              option,
              value: !pivotStyle[option],
            },
          };
        }),
      },
      numberFormatSettings: {
        currencySymbol: getResolvedCurrencySymbol(
          spreadsheetSettings.locale,
          spreadsheetSettings.currencySymbol,
        ),
        locale: spreadsheetSettings.locale,
        functionLanguage: spreadsheetSettings.functionLanguage,
        dateOrderPreference: spreadsheetSettings.dateOrderPreference,
        decimalSeparator: spreadsheetSettings.decimalSeparator,
        thousandsSeparator: spreadsheetSettings.thousandsSeparator,
      },
      areas: {
        filters: getPivotItemFilters(definition).map((filter, index, filters) =>
          fieldItem(
            "filters",
            filter.fieldId,
            filter.id,
            index,
            filters.length,
            filter,
          )
        ),
        columns: definition.columnFieldIds.map((fieldId, index) =>
          fieldItem(
            "columns",
            fieldId,
            fieldId,
            index,
            definition.columnFieldIds.length,
          )
        ),
        rows: definition.rowFieldIds.map((fieldId, index) =>
          fieldItem(
            "rows",
            fieldId,
            fieldId,
            index,
            definition.rowFieldIds.length,
          )
        ),
        values: definition.measures.map((measure, index) =>
          createFieldAreaItemReadModel({
            aggregation: measure.summarizeBy,
            area: "values",
            definition,
            resolved,
            ...(
              measure.displayFormat
              || isPivotPercentageValueCalculation(measure.valueCalculation)
                ? {
                    displayFormat: measure.displayFormat
                      ?? DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
                  }
                : {}
            ),
            valueCalculation: createPivotTableValueCalculationReadModel(
              measure.valueCalculation ?? DEFAULT_PIVOT_VALUE_CALCULATION,
              definition,
              resolved,
              effectiveSourceFields,
              effectiveSourceMembers,
              numericBackend,
              {
                dateOrderPreference: spreadsheetSettings.dateOrderPreference,
                locale: spreadsheetSettings.locale,
              },
            ),
            fieldId: measure.sourceFieldId,
            id: measure.id,
            index,
            itemCount: definition.measures.length,
            kind: "measure",
            label: measure.caption,
            numericBackend,
            pivotTable,
          })
        ),
      },
      selectedCell: {
        role: match.cell.role,
        ...(match.cell.fieldId ? { fieldId: match.cell.fieldId } : {}),
        ...(match.cell.measureId ? { measureId: match.cell.measureId } : {}),
      },
    };
  }

  getGridOverlayReadModel(
    query?: SpreadsheetPivotTableGridOverlayQuery,
  ): SpreadsheetPivotTableGridOverlayReadModel | null {
    const match = this.getActiveGeneratedCell();
    return match
      ? createPivotTableGridOverlayReadModel(this.context.engine, match, query)
      : null;
  }

  private getActiveGeneratedCell(): PivotGeneratedCellMatch | null {
    const state = this.context.getState();
    if (state.editingCell) return null;
    return this.context.engine.getPivotGeneratedCell(
      state.activeSheetId,
      state.selection.activeCell.row,
      state.selection.activeCell.col,
    );
  }

  private prepareSource(): PreparePivotSourceResult {
    const state = this.context.getState();
    if (state.editingCell) return { ok: false, code: "editing" };
    if (state.selection.ranges.length !== 1) {
      return { ok: false, code: "invalidSelection" };
    }

    const sourceId = nextPivotSourceId(this.context.engine.getPivotSources());
    const document = this.context.engine.getState();
    const table = findCurrentStructuredReferenceTable(
      document.tables,
      state.activeSheetId,
      state.selection.activeCell,
    );

    let source: PivotSource;
    let label: string;
    if (table) {
      source = createPivotTableSource({ id: sourceId, tableId: table.id });
      label = table.name;
    } else {
      const selectionBounds = normalizeBounds(getSelectionBounds(state.selection));
      const bounds = isSingleCellBounds(selectionBounds)
        ? this.context.engine.getCurrentRegion(
            state.activeSheetId,
            state.selection.activeCell,
          )
        : selectionBounds;
      if (!bounds) return { ok: false, code: "emptySource" };
      const hasHeaderValue = Array.from(
        { length: bounds.bottomRight.col - bounds.topLeft.col + 1 },
        (_, index) => bounds.topLeft.col + index,
      ).some((col) => {
        const cell = this.context.engine.getCellData(
          state.activeSheetId,
          bounds.topLeft.row,
          col,
        );
        return !!cell && (cell.input.trim() !== "" || cell.value !== null);
      });
      if (!hasHeaderValue) return { ok: false, code: "emptySource" };

      source = createPivotRangeSource({
        id: sourceId,
        sheetId: state.activeSheetId,
        range: toCellRange(bounds),
      });
      label = formatPivotSourceLabel(source, document);
    }

    try {
      const resolved = this.context.engine.resolvePivotSource(source);
      if (resolved.records.length === 0) {
        return { ok: false, code: "emptySource" };
      }
      return {
        ok: true,
        prepared: {
          source,
          resolved,
          label,
        },
      };
    } catch (error) {
      if (error instanceof PivotSourceResolutionError) {
        return { ok: false, code: "invalidSource" };
      }
      throw error;
    }
  }

  private prepareFieldCommand(
    command: SpreadsheetPivotTableFieldCommand,
  ): PreparedPivotTableFieldCommand {
    const pivotTable = this.context.engine.getPivotTable(command.pivotTableId);
    if (!pivotTable) {
      return {
        status: "complete",
        result: { ok: false, code: "missingPivotTable" },
      };
    }
    const source = this.context.engine.getPivotSource(pivotTable.sourceId);
    if (!source) {
      return {
        status: "complete",
        result: { ok: false, code: "invalidSource" },
      };
    }

    let resolved: ResolvedPivotSource;
    try {
      resolved = this.context.engine.resolvePivotSource(source);
    } catch (error) {
      if (error instanceof PivotSourceResolutionError) {
        return {
          status: "complete",
          result: { ok: false, code: "invalidSource" },
        };
      }
      throw error;
    }

    const transformed = applyPivotTableFieldCommand(
      pivotTable,
      resolved,
      command,
      this.context.engine.getNumericBackend(),
      this.context.engine.getPivotTableResultState(pivotTable.id),
    );
    if (!transformed.ok) {
      return { status: "complete", result: transformed };
    }
    return transformed.changed
      ? {
          status: "ready",
          definition: transformed.definition,
          pivotTable,
        }
      : {
          status: "complete",
          result: {
            ok: true,
            changed: false,
            pivotTable,
          },
        };
  }
}

function isCanceledPivotComputation(
  result: PivotTableRefreshResult,
): boolean {
  return !result.ok && result.error.code === "computationCanceled";
}

function completePivotTableCommand(
  pivotTableId: string,
): PreparedPivotTableDefinitionCommand {
  return {
    status: "complete",
    result: {
      ok: true,
      changed: false,
      pivotTableId,
    },
  };
}

function createPivotDetailsCellWrites(
  sheetId: string,
  fields: readonly PivotDrillThroughField[],
  records: readonly (readonly CellValue[])[],
): CellWrite[] {
  const writes: CellWrite[] = fields.map((field, col): CellWrite => ({
    kind: "literal-value",
    sheetId,
    row: 0,
    col,
    input: field.name,
    value: field.name,
    source: { kind: "text" },
    format: { bold: true },
  }));
  records.forEach((record, rowIndex) => {
    fields.forEach((field, col) => {
      const value = record[col] ?? null;
      const input = cellValueToClipboardText(value);
      const source = createPivotDetailCellSource(field, value, input);
      writes.push({
        kind: "literal-value",
        sheetId,
        row: rowIndex + 1,
        col,
        input,
        value,
        ...(source ? { source } : {}),
      });
    });
  });
  return writes;
}

function createPivotDetailCellSource(
  field: PivotDrillThroughField,
  value: CellValue,
  input: string,
): Exclude<CellSource, { kind: "formula" }> | undefined {
  if (value === null || typeof value === "object" && !isNumericValue(value)) {
    return undefined;
  }
  if (typeof value === "string") return { kind: "text" };
  if (typeof value === "boolean") return { kind: "boolean" };
  if (field.kind === "date" || field.kind === "date-time" || field.kind === "time") {
    return { kind: "temporal", temporalKind: field.kind };
  }
  const fractionDigits = input.match(/\.(\d+)/)?.[1]?.length ?? 0;
  return { kind: "number", fractionDigits, isPercent: false };
}

function arePivotStylesEqual(
  left: PivotStyleOptions,
  right: PivotStyleOptions,
): boolean {
  return left.styleId === right.styleId
    && left.showRowHeaders === right.showRowHeaders
    && left.showColumnHeaders === right.showColumnHeaders
    && left.bandedRows === right.bandedRows
    && left.bandedColumns === right.bandedColumns;
}

export function isSpreadsheetCreatePivotTableCommand(
  command: unknown,
): command is SpreadsheetCreatePivotTableCommand {
  if (!command || typeof command !== "object") return false;
  const candidate = command as Record<string, unknown>;
  return candidate.kind === "createPivotTableFromSelection"
    && isPivotTableDestinationInput(candidate.destination, true);
}

export function isSpreadsheetPivotTableCommand(
  command: unknown,
): command is SpreadsheetPivotTableCommand {
  if (!command || typeof command !== "object") return false;
  const candidate = command as Record<string, unknown>;
  return typeof candidate.pivotTableId === "string"
    && candidate.pivotTableId.length > 0
    && (
      (
        candidate.kind === "selectPivotTableRegion"
        && (
          candidate.target === "report"
          || candidate.target === "labels"
          || candidate.target === "values"
        )
      )
      || (
        candidate.kind === "showPivotTableDetails"
        && typeof candidate.sheetId === "string"
        && candidate.sheetId.length > 0
        && Number.isInteger(candidate.row)
        && (candidate.row as number) >= 0
        && Number.isInteger(candidate.col)
        && (candidate.col as number) >= 0
      )
      || candidate.kind === "refreshPivotTable"
      || candidate.kind === "refreshAllPivotTables"
      || (
        candidate.kind === "setPivotSourceRefreshPolicy"
        && (
          candidate.policy === "manual"
          || candidate.policy === "onSourceChange"
        )
      )
      || candidate.kind === "deletePivotTable"
      || (
        candidate.kind === "movePivotTable"
        && isPivotTableDestinationInput(candidate.destination, false)
      )
      || (
        candidate.kind === "duplicatePivotTable"
        && isPivotTableDestinationInput(candidate.destination, false)
      )
      || (
        candidate.kind === "changePivotTableSource"
        && isPivotTableRangeSourceInput(candidate.source)
      )
      || (
        candidate.kind === "setPivotTableGrandTotalMode"
        && isPivotGrandTotalMode(candidate.mode)
      )
      || (
        candidate.kind === "setPivotTableReportLayout"
        && isPivotReportLayout(candidate.layout)
      )
      || (
        candidate.kind === "setPivotTableRepeatItemLabels"
        && typeof candidate.repeat === "boolean"
      )
      || (
        candidate.kind === "setPivotTableStyle"
        && isPivotStyleId(candidate.styleId)
      )
      || (
        candidate.kind === "setPivotTableStyleOption"
        && isPivotTableStyleOptionId(candidate.option)
        && typeof candidate.value === "boolean"
      )
      || (
        (
          candidate.kind === "setPivotTableRowMemberExpanded"
          || candidate.kind === "setPivotTableColumnMemberExpanded"
        )
        && typeof candidate.memberId === "string"
        && candidate.memberId.length > 0
        && typeof candidate.expanded === "boolean"
      )
      || (
        candidate.kind === "groupPivotTableItems"
        && typeof candidate.fieldId === "string"
        && candidate.fieldId.length > 0
        && typeof candidate.groupId === "string"
        && candidate.groupId.length > 0
        && typeof candidate.name === "string"
        && Array.isArray(candidate.items)
        && candidate.items.every(isPivotCommandCellValue)
      )
      || (
        candidate.kind === "ungroupPivotTableItems"
        && typeof candidate.fieldId === "string"
        && candidate.fieldId.length > 0
        && Array.isArray(candidate.groupIds)
        && candidate.groupIds.length > 0
        && candidate.groupIds.every((groupId) => (
          typeof groupId === "string" && groupId.length > 0
        ))
      )
      || (
        candidate.kind === "configurePivotTableManualGrouping"
        && typeof candidate.fieldId === "string"
        && candidate.fieldId.length > 0
        && typeof candidate.fieldName === "string"
        && Array.isArray(candidate.groups)
        && candidate.groups.length > 0
        && candidate.groups.every((group) => (
          typeof group === "object"
          && group !== null
          && "id" in group
          && typeof group.id === "string"
          && group.id.length > 0
          && "name" in group
          && typeof group.name === "string"
        ))
      )
    );
}

function isPivotCommandCellValue(value: unknown): value is CellValue {
  if (
    value === null
    || typeof value === "string"
    || typeof value === "boolean"
    || isNumericValue(value)
  ) {
    return true;
  }
  return typeof value === "object"
    && value !== null
    && "type" in value
    && typeof value.type === "string";
}

function isPivotTableStyleOptionId(
  value: unknown,
): value is SpreadsheetPivotTableStyleOptionId {
  return value === "showRowHeaders"
    || value === "showColumnHeaders"
    || value === "bandedRows"
    || value === "bandedColumns";
}

export function isSpreadsheetPivotTableFieldCommand(
  command: unknown,
): command is SpreadsheetPivotTableFieldCommand {
  if (!command || typeof command !== "object") return false;
  const candidate = command as Record<string, unknown>;
  if (
    typeof candidate.pivotTableId !== "string"
    || candidate.pivotTableId.length === 0
    || typeof candidate.kind !== "string"
  ) {
    return false;
  }

  switch (candidate.kind) {
    case "addPivotTableField":
      return typeof candidate.fieldId === "string"
        && isPivotTableFieldArea(candidate.area)
        && isOptionalPivotTableTargetIndex(candidate.toIndex);
    case "movePivotTableField":
      return typeof candidate.itemId === "string"
        && isPivotTableFieldArea(candidate.fromArea)
        && isPivotTableFieldArea(candidate.toArea)
        && isOptionalPivotTableTargetIndex(candidate.toIndex);
    case "removePivotTableField":
      return typeof candidate.itemId === "string"
        && isPivotTableFieldArea(candidate.area);
    case "reorderPivotTableField":
      return typeof candidate.itemId === "string"
        && isPivotTableFieldArea(candidate.area)
        && typeof candidate.toIndex === "number"
        && Number.isInteger(candidate.toIndex)
        && candidate.toIndex >= 0;
    case "setPivotTableMeasureAggregation":
      return typeof candidate.measureId === "string"
        && isPivotAggregation(candidate.aggregation);
    case "setPivotTableMeasureCaption":
      return typeof candidate.measureId === "string"
        && typeof candidate.caption === "string";
    case "setPivotTableMeasureSettings":
      return typeof candidate.measureId === "string"
        && typeof candidate.caption === "string"
        && isPivotValueCalculation(candidate.valueCalculation)
        && (
          candidate.displayFormat === undefined
          || typeof candidate.displayFormat === "string"
        );
    case "setPivotTableFilterSelection":
      return typeof candidate.filterId === "string"
        && Array.isArray(candidate.selectedMemberKeys)
        && candidate.selectedMemberKeys.every(
          (key) => typeof key === "string",
        );
    case "clearPivotTableFilter":
      return typeof candidate.filterId === "string";
    case "setPivotTableFieldItemFilterSelection":
      return typeof candidate.fieldId === "string"
        && Array.isArray(candidate.selectedMemberKeys)
        && candidate.selectedMemberKeys.every(
          (key) => typeof key === "string",
        );
    case "clearPivotTableFieldItemFilter":
      return typeof candidate.fieldId === "string";
    case "setPivotTableFieldLabelFilter":
      return typeof candidate.fieldId === "string"
        && isPivotLabelFilterOperator(candidate.operator)
        && typeof candidate.value === "string";
    case "clearPivotTableFieldLabelFilter":
      return typeof candidate.fieldId === "string";
    case "setPivotTableFieldValueFilter":
      return typeof candidate.fieldId === "string"
        && typeof candidate.measureId === "string"
        && isPivotValueFilterOperator(candidate.operator)
        && typeof candidate.value === "string"
        && (
          candidate.secondValue === undefined
          || typeof candidate.secondValue === "string"
        );
    case "clearPivotTableFieldValueFilter":
      return typeof candidate.fieldId === "string";
    case "setPivotTableFieldRankFilter":
      return typeof candidate.fieldId === "string"
        && typeof candidate.measureId === "string"
        && isPivotRankFilterDirection(candidate.direction)
        && typeof candidate.count === "string";
    case "clearPivotTableFieldRankFilter":
    case "clearPivotTableFieldFilters":
      return typeof candidate.fieldId === "string";
    case "setPivotTableFieldSubtotal":
      return typeof candidate.fieldId === "string"
        && isPivotSubtotalMode(candidate.mode);
    case "setPivotTableFieldShowItemsWithNoData":
      return typeof candidate.fieldId === "string"
        && typeof candidate.value === "boolean";
    case "setPivotTableFieldDateGrouping":
      return typeof candidate.fieldId === "string"
        && Array.isArray(candidate.levels)
        && (
          candidate.levels.length === 0
          || isSupportedPivotDateGroupingLevels(candidate.levels)
        );
    case "setPivotTableFieldNumericGrouping":
      return typeof candidate.fieldId === "string"
        && typeof candidate.start === "string"
        && typeof candidate.end === "string"
        && typeof candidate.step === "string";
    case "clearPivotTableFieldNumericGrouping":
      return typeof candidate.fieldId === "string";
    case "setPivotTableFieldSort":
      return typeof candidate.fieldId === "string"
        && isPivotSortDirection(candidate.direction)
        && isPivotSortBy(candidate.by);
    case "clearPivotTableFieldSort":
      return typeof candidate.fieldId === "string";
    default:
      return false;
  }
}

interface MutablePivotDefinition {
  rowFieldIds: string[];
  columnFieldIds: string[];
  collapsedColumnMemberIds?: string[];
  collapsedRowMemberIds?: string[];
  dateGroupings: PivotDateGroupingRule[];
  manualGroupings: PivotManualGroupingRule[];
  numericGroupings: PivotNumericGroupingRule[];
  filters: PivotFilter[];
  grandTotalMode?: PivotGrandTotalMode;
  measures: PivotMeasure[];
  reportLayout?: PivotReportLayout;
  repeatItemLabels?: boolean;
  showItemsWithNoDataFieldIds: string[];
  sort: PivotSortRule[];
  style?: PivotStyleOptions;
  subtotals: PivotSubtotalRule[];
}

type PivotFieldCommandTransformation =
  | {
      ok: true;
      changed: boolean;
      definition: PivotDefinition;
    }
  | {
      ok: false;
      code: SpreadsheetPivotTableFieldCommandErrorCode;
    };

interface PivotFieldAreaItemLocation {
  fieldId: string;
  index: number;
}

interface CreateFieldAreaItemReadModelInput {
  aggregation?: PivotAggregation;
  area: SpreadsheetPivotTableFieldArea;
  axisFieldId?: string;
  axisItemFilter?: SpreadsheetPivotTableAxisItemFilterReadModel;
  definition: PivotDefinition;
  displayFormat?: string;
  valueCalculation?: SpreadsheetPivotTableValueCalculationReadModel;
  fieldKind?: PivotSourceFieldKind;
  fieldId: string;
  id: string;
  index: number;
  itemCount: number;
  kind: "field" | "measure";
  label: string;
  numericBackend: NumericBackend;
  pivotTable: SpreadsheetPivotTable;
  resolved: ResolvedPivotSource;
  filter?: SpreadsheetPivotTableFilterReadModel;
}

function applyPivotTableFieldCommand(
  pivotTable: SpreadsheetPivotTable,
  resolved: ResolvedPivotSource,
  command: SpreadsheetPivotTableFieldCommand,
  numericBackend: NumericBackend,
  resultState?: PivotTableResultState,
): PivotFieldCommandTransformation {
  const profiles = createFieldProfiles(resolved);
  const fieldById = new Map(profiles.map((field) => [field.id, field]));
  const definition = createMutablePivotDefinition(pivotTable.definition);
  const authoredAxisFieldIds = [
    ...definition.rowFieldIds,
    ...definition.columnFieldIds,
  ];
  const effectiveAxisFieldIds = new Set(authoredAxisFieldIds.flatMap((fieldId) => (
    getEffectivePivotAxisFieldIds(
      definition,
      fieldId,
    )
  )));
  const commandAxisFieldIds = new Set([
    ...authoredAxisFieldIds,
    ...effectiveAxisFieldIds,
  ]);
  const createCommandMembers = (fieldId: string) => (
    resultState?.sourceFields && resultState.sourceMembers
      ? createPivotFilterMembersFromMembers(
          fieldId,
          resultState.sourceFields,
          resultState.sourceMembers,
          numericBackend,
        )
      : createPivotFilterMembers(resolved, fieldId, numericBackend)
  );

  switch (command.kind) {
    case "addPivotTableField": {
      const field = fieldById.get(command.fieldId);
      if (!field) return { ok: false, code: "unknownField" };
      if (!canAddFieldToArea(definition, field.id, command.area)) {
        return { ok: false, code: "duplicatePlacement" };
      }
      addFieldToArea(
        definition,
        pivotTable,
        field,
        command.area,
        command.toIndex,
      );
      return { ok: true, changed: true, definition };
    }
    case "movePivotTableField": {
      const location = findPivotFieldAreaItem(
        definition,
        command.fromArea,
        command.itemId,
      );
      if (!location) return { ok: false, code: "missingItem" };
      const field = fieldById.get(location.fieldId);
      if (!field) return { ok: false, code: "unknownField" };
      if (command.fromArea === command.toArea) {
        if (command.toIndex === undefined) {
          return { ok: true, changed: false, definition };
        }
        const itemCount = getPivotFieldAreaItemCount(
          definition,
          command.fromArea,
        );
        const toIndex = Math.min(command.toIndex, itemCount - 1);
        if (location.index === toIndex) {
          return { ok: true, changed: false, definition };
        }
        reorderFieldAreaItem(
          definition,
          command.fromArea,
          location.index,
          toIndex,
        );
        return { ok: true, changed: true, definition };
      }
      if (command.fromArea === "values" && definition.measures.length === 1) {
        return { ok: false, code: "minimumMeasure" };
      }

      removeFieldAreaItem(definition, command.fromArea, location.index);
      if (!canAddFieldToArea(definition, field.id, command.toArea)) {
        return { ok: false, code: "duplicatePlacement" };
      }
      addFieldToArea(
        definition,
        pivotTable,
        field,
        command.toArea,
        command.toIndex,
      );
      prunePivotAxisFeatures(definition);
      return { ok: true, changed: true, definition };
    }
    case "removePivotTableField": {
      const location = findPivotFieldAreaItem(
        definition,
        command.area,
        command.itemId,
      );
      if (!location) return { ok: false, code: "missingItem" };
      if (command.area === "values" && definition.measures.length === 1) {
        return { ok: false, code: "minimumMeasure" };
      }
      removeFieldAreaItem(definition, command.area, location.index);
      prunePivotAxisFeatures(definition);
      return { ok: true, changed: true, definition };
    }
    case "reorderPivotTableField": {
      const location = findPivotFieldAreaItem(
        definition,
        command.area,
        command.itemId,
      );
      if (!location) return { ok: false, code: "missingItem" };
      const itemCount = getPivotFieldAreaItemCount(definition, command.area);
      const toIndex = Math.min(command.toIndex, itemCount - 1);
      if (location.index === toIndex) {
        return { ok: true, changed: false, definition };
      }
      reorderFieldAreaItem(
        definition,
        command.area,
        location.index,
        toIndex,
      );
      return { ok: true, changed: true, definition };
    }
    case "setPivotTableMeasureAggregation": {
      const measureIndex = definition.measures.findIndex(
        (measure) => measure.id === command.measureId,
      );
      if (measureIndex < 0) return { ok: false, code: "missingItem" };
      const measure = definition.measures[measureIndex]!;
      const field = fieldById.get(measure.sourceFieldId);
      if (!field) return { ok: false, code: "unknownField" };
      if (measure.summarizeBy === command.aggregation) {
        return { ok: true, changed: false, definition };
      }
      const hasDefaultCaption = isAutomaticMeasureCaption(
        measure.caption,
        measure.summarizeBy,
        field.name,
      );
      definition.measures[measureIndex] = {
        ...measure,
        caption: hasDefaultCaption
          ? createUniqueMeasureCaption(
              command.aggregation,
              field.name,
              definition.measures,
              measure.id,
            )
          : measure.caption,
        summarizeBy: command.aggregation,
      };
      return { ok: true, changed: true, definition };
    }
    case "setPivotTableMeasureCaption": {
      const measureIndex = definition.measures.findIndex(
        (measure) => measure.id === command.measureId,
      );
      if (measureIndex < 0) return { ok: false, code: "missingItem" };
      const caption = command.caption.trim();
      if (
        caption.length === 0
        || caption.length > MAX_PIVOT_MEASURE_CAPTION_LENGTH
      ) {
        return { ok: false, code: "invalidCaption" };
      }
      const measure = definition.measures[measureIndex]!;
      if (measure.caption === caption) {
        return { ok: true, changed: false, definition };
      }
      if (isPivotMeasureCaptionTaken(definition, caption, measure.id)) {
        return { ok: false, code: "duplicateCaption" };
      }
      definition.measures[measureIndex] = {
        ...measure,
        caption,
      };
      return { ok: true, changed: true, definition };
    }
    case "setPivotTableMeasureSettings": {
      const measureIndex = definition.measures.findIndex(
        (measure) => measure.id === command.measureId,
      );
      if (measureIndex < 0) return { ok: false, code: "missingItem" };
      const caption = command.caption.trim();
      if (
        caption.length === 0
        || caption.length > MAX_PIVOT_MEASURE_CAPTION_LENGTH
      ) {
        return { ok: false, code: "invalidCaption" };
      }
      const measure = definition.measures[measureIndex]!;
      const valueCalculation = command.valueCalculation;
      if (
        isPivotBaseFieldValueCalculation(valueCalculation)
        && !effectiveAxisFieldIds.has(valueCalculation.baseFieldId)
      ) {
        return { ok: false, code: "missingItem" };
      }
      if (
        measure.caption !== caption
        && isPivotMeasureCaptionTaken(definition, caption, measure.id)
      ) {
        return { ok: false, code: "duplicateCaption" };
      }
      const displayFormat = command.displayFormat?.trim() || undefined;
      if (
        displayFormat
        && displayFormat.length > MAX_PIVOT_MEASURE_DISPLAY_FORMAT_LENGTH
      ) {
        return { ok: false, code: "invalidNumberFormat" };
      }
      if (
        measure.caption === caption
        && measure.displayFormat === displayFormat
        && arePivotValueCalculationsEqual(
          measure.valueCalculation ?? DEFAULT_PIVOT_VALUE_CALCULATION,
          valueCalculation,
          numericBackend,
        )
      ) {
        return { ok: true, changed: false, definition };
      }
      const updatedMeasure: PivotMeasure = {
        ...measure,
        caption,
      };
      if (displayFormat) {
        updatedMeasure.displayFormat = displayFormat;
      } else {
        delete updatedMeasure.displayFormat;
      }
      if (valueCalculation.kind === "normal") {
        delete updatedMeasure.valueCalculation;
      } else {
        updatedMeasure.valueCalculation =
          clonePivotValueCalculation(valueCalculation);
      }
      definition.measures[measureIndex] = updatedMeasure;
      return { ok: true, changed: true, definition };
    }
    case "setPivotTableFilterSelection": {
      const filterIndex = definition.filters.findIndex(
        (filter) => filter.id === command.filterId,
      );
      if (filterIndex < 0) return { ok: false, code: "missingItem" };
      const filter = definition.filters[filterIndex]!;
      if (filter.kind !== "items") {
        return { ok: false, code: "missingItem" };
      }
      const members = createPivotFilterMembers(
        resolved,
        filter.fieldId,
        numericBackend,
      );
      const memberByKey = new Map(
        members.map((member) => [member.key, member]),
      );
      const selectedKeys = new Set(command.selectedMemberKeys);
      if (
        selectedKeys.size === 0
        || [...selectedKeys].some((key) => !memberByKey.has(key))
      ) {
        return { ok: false, code: "invalidFilterSelection" };
      }

      const currentSelectedKeys = new Set(
        getSelectedPivotFilterMemberKeys(filter, members, numericBackend),
      );
      if (setsEqual(currentSelectedKeys, selectedKeys)) {
        return { ok: true, changed: false, definition };
      }

      definition.filters[filterIndex] = selectedKeys.size === members.length
        ? {
            ...filter,
            mode: "exclude",
            items: [],
          }
        : {
            ...filter,
            mode: "include",
            items: members
              .filter((member) => selectedKeys.has(member.key))
              .map((member) => member.value),
          };
      return { ok: true, changed: true, definition };
    }
    case "clearPivotTableFilter": {
      const filterIndex = definition.filters.findIndex(
        (filter) => filter.id === command.filterId,
      );
      if (filterIndex < 0) return { ok: false, code: "missingItem" };
      const filter = definition.filters[filterIndex]!;
      if (filter.kind !== "items") {
        return { ok: false, code: "missingItem" };
      }
      if (filter.mode === "exclude" && filter.items.length === 0) {
        return { ok: true, changed: false, definition };
      }
      definition.filters[filterIndex] = {
        ...filter,
        mode: "exclude",
        items: [],
      };
      return { ok: true, changed: true, definition };
    }
    case "setPivotTableFieldItemFilterSelection": {
      if (!commandAxisFieldIds.has(command.fieldId)) {
        return { ok: false, code: "invalidFilterSelection" };
      }
      const members = createCommandMembers(command.fieldId);
      const memberByKey = new Map(
        members.map((member) => [member.key, member]),
      );
      const selectedKeys = new Set(command.selectedMemberKeys);
      if (
        selectedKeys.size === 0
        || [...selectedKeys].some((key) => !memberByKey.has(key))
      ) {
        return { ok: false, code: "invalidFilterSelection" };
      }
      const filterIndex = definition.filters.findIndex((filter) => (
        filter.kind === "axisItems"
        && filter.fieldId === command.fieldId
      ));
      const currentFilter = filterIndex >= 0
        ? definition.filters[filterIndex] as PivotAxisItemFilter
        : undefined;
      const currentSelectedKeys = new Set(
        currentFilter
          ? getSelectedPivotFilterMemberKeys(
              currentFilter,
              members,
              numericBackend,
            )
          : members.map((member) => member.key),
      );
      if (setsEqual(currentSelectedKeys, selectedKeys)) {
        return { ok: true, changed: false, definition };
      }
      if (selectedKeys.size === members.length) {
        if (filterIndex >= 0) definition.filters.splice(filterIndex, 1);
        return {
          ok: true,
          changed: filterIndex >= 0,
          definition,
        };
      }
      const nextFilter: PivotAxisItemFilter = {
        id: currentFilter?.id ?? nextPivotFilterId(pivotTable, definition),
        kind: "axisItems",
        fieldId: command.fieldId,
        mode: "include",
        items: members
          .filter((member) => selectedKeys.has(member.key))
          .map((member) => member.value),
      };
      if (filterIndex >= 0) {
        definition.filters[filterIndex] = nextFilter;
      } else {
        definition.filters.push(nextFilter);
      }
      return { ok: true, changed: true, definition };
    }
    case "clearPivotTableFieldItemFilter": {
      const filterIndex = definition.filters.findIndex((filter) => (
        filter.kind === "axisItems"
        && filter.fieldId === command.fieldId
      ));
      if (filterIndex < 0) {
        return { ok: true, changed: false, definition };
      }
      definition.filters.splice(filterIndex, 1);
      return { ok: true, changed: true, definition };
    }
    case "setPivotTableFieldLabelFilter": {
      if (!commandAxisFieldIds.has(command.fieldId)) {
        return { ok: false, code: "invalidLabelFilter" };
      }
      const value = command.value.trim();
      if (
        !isPivotLabelFilterOperator(command.operator)
        || value.length === 0
        || value.length > MAX_PIVOT_LABEL_FILTER_VALUE_LENGTH
      ) {
        return { ok: false, code: "invalidLabelFilter" };
      }
      const filterIndex = definition.filters.findIndex((filter) => (
        filter.kind === "label" && filter.fieldId === command.fieldId
      ));
      const currentFilter = filterIndex >= 0
        ? definition.filters[filterIndex] as PivotLabelFilter
        : undefined;
      if (
        currentFilter?.operator === command.operator
        && currentFilter.value === value
      ) {
        return { ok: true, changed: false, definition };
      }
      const nextFilter: PivotLabelFilter = {
        id: currentFilter?.id ?? nextPivotFilterId(pivotTable, definition),
        kind: "label",
        fieldId: command.fieldId,
        operator: command.operator,
        value,
      };
      if (filterIndex >= 0) {
        definition.filters[filterIndex] = nextFilter;
      } else {
        definition.filters.push(nextFilter);
      }
      return { ok: true, changed: true, definition };
    }
    case "clearPivotTableFieldLabelFilter": {
      const filterIndex = definition.filters.findIndex((filter) => (
        filter.kind === "label" && filter.fieldId === command.fieldId
      ));
      if (filterIndex < 0) {
        return { ok: true, changed: false, definition };
      }
      definition.filters.splice(filterIndex, 1);
      return { ok: true, changed: true, definition };
    }
    case "setPivotTableFieldValueFilter": {
      if (!commandAxisFieldIds.has(command.fieldId)) {
        return { ok: false, code: "invalidValueFilter" };
      }
      if (
        !definition.measures.some(
          (measure) => measure.id === command.measureId,
        )
        || !isPivotValueFilterOperator(command.operator)
      ) {
        return { ok: false, code: "invalidValueFilter" };
      }
      const valueText = command.value.trim();
      const secondValueText = command.secondValue?.trim() ?? "";
      const value = numericBackend.parseInput(valueText);
      const requiresSecondValue = command.operator === "between"
        || command.operator === "notBetween";
      const secondValue = requiresSecondValue
        ? numericBackend.parseInput(secondValueText)
        : null;
      if (
        valueText.length === 0
        || valueText.length > MAX_PIVOT_VALUE_FILTER_VALUE_LENGTH
        || !value
        || (
          requiresSecondValue
          && (
            secondValueText.length === 0
            || secondValueText.length
              > MAX_PIVOT_VALUE_FILTER_VALUE_LENGTH
            || !secondValue
            || numericBackend.compare(value, secondValue) > 0
          )
        )
      ) {
        return { ok: false, code: "invalidValueFilter" };
      }
      const filterIndex = definition.filters.findIndex((filter) => (
        filter.kind === "value" && filter.fieldId === command.fieldId
      ));
      const currentFilter = filterIndex >= 0
        ? definition.filters[filterIndex] as PivotValueFilter
        : undefined;
      if (
        currentFilter?.measureId === command.measureId
        && currentFilter.operator === command.operator
        && numericBackend.equals(currentFilter.value, value)
        && (
          requiresSecondValue
            ? (
                currentFilter.secondValue !== undefined
                && secondValue !== null
                && numericBackend.equals(
                  currentFilter.secondValue,
                  secondValue,
                )
              )
            : currentFilter.secondValue === undefined
        )
      ) {
        return { ok: true, changed: false, definition };
      }
      const nextFilter: PivotValueFilter = {
        id: currentFilter?.id ?? nextPivotFilterId(pivotTable, definition),
        kind: "value",
        fieldId: command.fieldId,
        measureId: command.measureId,
        operator: command.operator,
        value,
        ...(requiresSecondValue && secondValue
          ? { secondValue }
          : {}),
      };
      if (filterIndex >= 0) {
        definition.filters[filterIndex] = nextFilter;
      } else {
        definition.filters.push(nextFilter);
      }
      return { ok: true, changed: true, definition };
    }
    case "clearPivotTableFieldValueFilter": {
      const filterIndex = definition.filters.findIndex((filter) => (
        filter.kind === "value" && filter.fieldId === command.fieldId
      ));
      if (filterIndex < 0) {
        return { ok: true, changed: false, definition };
      }
      definition.filters.splice(filterIndex, 1);
      return { ok: true, changed: true, definition };
    }
    case "setPivotTableFieldRankFilter": {
      if (!commandAxisFieldIds.has(command.fieldId)) {
        return { ok: false, code: "invalidRankFilter" };
      }
      const countText = command.count.trim();
      const count = Number(countText);
      if (
        !definition.measures.some(
          (measure) => measure.id === command.measureId,
        )
        || !isPivotRankFilterDirection(command.direction)
        || !/^\d+$/.test(countText)
        || !Number.isSafeInteger(count)
        || count < 1
        || count > MAX_PIVOT_RANK_FILTER_COUNT
      ) {
        return { ok: false, code: "invalidRankFilter" };
      }
      const filterIndex = definition.filters.findIndex((filter) => (
        filter.kind === "rank" && filter.fieldId === command.fieldId
      ));
      const currentFilter = filterIndex >= 0
        ? definition.filters[filterIndex] as PivotRankFilter
        : undefined;
      if (
        currentFilter?.measureId === command.measureId
        && currentFilter.direction === command.direction
        && currentFilter.count === count
      ) {
        return { ok: true, changed: false, definition };
      }
      const nextFilter: PivotRankFilter = {
        id: currentFilter?.id ?? nextPivotFilterId(pivotTable, definition),
        kind: "rank",
        fieldId: command.fieldId,
        measureId: command.measureId,
        direction: command.direction,
        count,
      };
      if (filterIndex >= 0) {
        definition.filters[filterIndex] = nextFilter;
      } else {
        definition.filters.push(nextFilter);
      }
      return { ok: true, changed: true, definition };
    }
    case "clearPivotTableFieldRankFilter": {
      const filterIndex = definition.filters.findIndex((filter) => (
        filter.kind === "rank" && filter.fieldId === command.fieldId
      ));
      if (filterIndex < 0) {
        return { ok: true, changed: false, definition };
      }
      definition.filters.splice(filterIndex, 1);
      return { ok: true, changed: true, definition };
    }
    case "clearPivotTableFieldFilters": {
      const nextFilters = definition.filters.filter((filter) => (
        filter.fieldId !== command.fieldId
        || filter.kind === "items"
      ));
      if (nextFilters.length === definition.filters.length) {
        return { ok: true, changed: false, definition };
      }
      definition.filters = nextFilters;
      return { ok: true, changed: true, definition };
    }
    case "setPivotTableFieldSubtotal": {
      if (!commandAxisFieldIds.has(command.fieldId)) {
        return { ok: false, code: "invalidSubtotal" };
      }
      const subtotalIndex = definition.subtotals.findIndex(
        (rule) => rule.fieldId === command.fieldId,
      );
      const currentMode = subtotalIndex >= 0
        ? definition.subtotals[subtotalIndex]!.mode
        : "none";
      if (currentMode === command.mode) {
        return { ok: true, changed: false, definition };
      }
      if (command.mode === "none") {
        definition.subtotals.splice(subtotalIndex, 1);
      } else {
        const nextRule: PivotSubtotalRule = {
          fieldId: command.fieldId,
          mode: command.mode,
        };
        if (subtotalIndex >= 0) {
          definition.subtotals[subtotalIndex] = nextRule;
        } else {
          definition.subtotals.push(nextRule);
        }
      }
      return { ok: true, changed: true, definition };
    }
    case "setPivotTableFieldShowItemsWithNoData": {
      if (!commandAxisFieldIds.has(command.fieldId)) {
        return { ok: false, code: "invalidShowItemsWithNoData" };
      }
      const fieldIndex = definition.showItemsWithNoDataFieldIds.indexOf(
        command.fieldId,
      );
      const currentValue = fieldIndex >= 0;
      if (currentValue === command.value) {
        return { ok: true, changed: false, definition };
      }
      if (command.value) {
        definition.showItemsWithNoDataFieldIds.push(command.fieldId);
      } else {
        definition.showItemsWithNoDataFieldIds.splice(fieldIndex, 1);
      }
      return { ok: true, changed: true, definition };
    }
    case "setPivotTableFieldDateGrouping": {
      const field = fieldById.get(command.fieldId);
      if (
        !field
        || (field.kind !== "date" && field.kind !== "date-time")
        || (
          !definition.rowFieldIds.includes(command.fieldId)
          && !definition.columnFieldIds.includes(command.fieldId)
        )
        || (
          command.levels.length > 0
          && !isSupportedPivotDateGroupingLevels(command.levels)
        )
      ) {
        return { ok: false, code: "invalidDateGrouping" };
      }
      const groupingIndex = definition.dateGroupings.findIndex(
        (rule) => rule.fieldId === command.fieldId,
      );
      const currentLevels = groupingIndex >= 0
        ? definition.dateGroupings[groupingIndex]!.levels
        : [];
      if (
        currentLevels.length === command.levels.length
        && currentLevels.every((level, index) => (
          level === command.levels[index]
        ))
      ) {
        return { ok: true, changed: false, definition };
      }
      clearPivotAxisFieldFeatures(definition, command.fieldId);
      if (command.levels.length === 0) {
        if (groupingIndex >= 0) definition.dateGroupings.splice(groupingIndex, 1);
      } else {
        const nextRule: PivotDateGroupingRule = {
          fieldId: command.fieldId,
          levels: [...command.levels],
        };
        if (groupingIndex >= 0) {
          definition.dateGroupings[groupingIndex] = nextRule;
        } else {
          definition.dateGroupings.push(nextRule);
        }
        definition.manualGroupings = definition.manualGroupings.filter(
          (rule) => rule.fieldId !== command.fieldId,
        );
      }
      if (definition.rowFieldIds.includes(command.fieldId)) {
        definition.collapsedRowMemberIds = [];
      }
      if (definition.columnFieldIds.includes(command.fieldId)) {
        definition.collapsedColumnMemberIds = [];
      }
      return { ok: true, changed: true, definition };
    }
    case "setPivotTableFieldNumericGrouping": {
      const field = fieldById.get(command.fieldId);
      const startText = command.start.trim();
      const endText = command.end.trim();
      const stepText = command.step.trim();
      const start = numericBackend.parseInput(startText);
      const end = numericBackend.parseInput(endText);
      const step = numericBackend.parseInput(stepText);
      if (
        !field
        || field.kind !== "number"
        || (
          !definition.rowFieldIds.includes(command.fieldId)
          && !definition.columnFieldIds.includes(command.fieldId)
        )
        || startText.length === 0
        || startText.length > MAX_PIVOT_NUMERIC_GROUPING_VALUE_LENGTH
        || endText.length === 0
        || endText.length > MAX_PIVOT_NUMERIC_GROUPING_VALUE_LENGTH
        || stepText.length === 0
        || stepText.length > MAX_PIVOT_NUMERIC_GROUPING_VALUE_LENGTH
        || !start
        || !end
        || !step
        || numericBackend.compare(start, end) >= 0
        || numericBackend.compare(
          step,
          numericBackend.fromNumber(0),
        ) <= 0
      ) {
        return { ok: false, code: "invalidNumericGrouping" };
      }
      const groupingIndex = definition.numericGroupings.findIndex(
        (rule) => rule.fieldId === command.fieldId,
      );
      const current = groupingIndex >= 0
        ? definition.numericGroupings[groupingIndex]
        : undefined;
      if (
        current
        && numericBackend.equals(current.start, start)
        && numericBackend.equals(current.end, end)
        && numericBackend.equals(current.step, step)
      ) {
        return { ok: true, changed: false, definition };
      }
      clearPivotAxisFieldFeatures(definition, command.fieldId);
      const nextRule: PivotNumericGroupingRule = {
        fieldId: command.fieldId,
        start: { ...start },
        end: { ...end },
        step: { ...step },
      };
      if (groupingIndex >= 0) {
        definition.numericGroupings[groupingIndex] = nextRule;
      } else {
        definition.numericGroupings.push(nextRule);
      }
      definition.manualGroupings = definition.manualGroupings.filter(
        (rule) => rule.fieldId !== command.fieldId,
      );
      if (definition.rowFieldIds.includes(command.fieldId)) {
        definition.collapsedRowMemberIds = [];
      }
      if (definition.columnFieldIds.includes(command.fieldId)) {
        definition.collapsedColumnMemberIds = [];
      }
      return { ok: true, changed: true, definition };
    }
    case "clearPivotTableFieldNumericGrouping": {
      const groupingIndex = definition.numericGroupings.findIndex(
        (rule) => rule.fieldId === command.fieldId,
      );
      if (groupingIndex < 0) {
        return { ok: true, changed: false, definition };
      }
      clearPivotAxisFieldFeatures(definition, command.fieldId);
      definition.numericGroupings.splice(groupingIndex, 1);
      if (definition.rowFieldIds.includes(command.fieldId)) {
        definition.collapsedRowMemberIds = [];
      }
      if (definition.columnFieldIds.includes(command.fieldId)) {
        definition.collapsedColumnMemberIds = [];
      }
      return { ok: true, changed: true, definition };
    }
    case "setPivotTableFieldSort": {
      if (!commandAxisFieldIds.has(command.fieldId)) {
        return { ok: false, code: "invalidSort" };
      }
      if (command.by.kind === "value") {
        const measureId = command.by.measureId;
        if (!definition.measures.some((measure) => measure.id === measureId)) {
          return { ok: false, code: "invalidSort" };
        }
      }

      const nextRule: PivotSortRule = {
        fieldId: command.fieldId,
        direction: command.direction,
        by: { ...command.by },
      };
      const sortIndex = definition.sort.findIndex(
        (rule) => rule.fieldId === command.fieldId,
      );
      const currentRule = sortIndex >= 0
        ? definition.sort[sortIndex]
        : undefined;
      if (currentRule && arePivotSortRulesEqual(currentRule, nextRule)) {
        return { ok: true, changed: false, definition };
      }
      if (sortIndex >= 0) {
        definition.sort[sortIndex] = nextRule;
      } else {
        definition.sort.push(nextRule);
      }
      return { ok: true, changed: true, definition };
    }
    case "clearPivotTableFieldSort": {
      const sortIndex = definition.sort.findIndex(
        (rule) => rule.fieldId === command.fieldId,
      );
      if (sortIndex < 0) {
        return { ok: true, changed: false, definition };
      }
      definition.sort.splice(sortIndex, 1);
      return { ok: true, changed: true, definition };
    }
  }
}

function createMutablePivotDefinition(
  definition: PivotDefinition,
): MutablePivotDefinition {
  return {
    rowFieldIds: [...definition.rowFieldIds],
    columnFieldIds: [...definition.columnFieldIds],
    dateGroupings: (definition.dateGroupings ?? []).map((rule) => ({
      fieldId: rule.fieldId,
      levels: [...rule.levels],
    })),
    numericGroupings: (definition.numericGroupings ?? []).map((rule) => ({
      fieldId: rule.fieldId,
      start: { ...rule.start },
      end: { ...rule.end },
      step: { ...rule.step },
    })),
    manualGroupings: (definition.manualGroupings ?? []).map(
      clonePivotManualGroupingRule,
    ),
    ...(definition.collapsedRowMemberIds
      ? { collapsedRowMemberIds: [...definition.collapsedRowMemberIds] }
      : {}),
    ...(definition.collapsedColumnMemberIds
      ? { collapsedColumnMemberIds: [...definition.collapsedColumnMemberIds] }
      : {}),
    filters: definition.filters.map((filter) => (
      filter.kind === "items" || filter.kind === "axisItems"
        ? { ...filter, items: [...filter.items] }
        : filter.kind === "value"
          ? {
              ...filter,
              value: { ...filter.value },
              ...(filter.secondValue
                ? { secondValue: { ...filter.secondValue } }
                : {}),
            }
          : { ...filter }
    )),
    ...(definition.grandTotalMode
      ? { grandTotalMode: definition.grandTotalMode }
      : {}),
    ...(definition.reportLayout
      ? { reportLayout: definition.reportLayout }
      : {}),
    ...(definition.repeatItemLabels !== undefined
      ? { repeatItemLabels: definition.repeatItemLabels }
      : {}),
    showItemsWithNoDataFieldIds: [
      ...(definition.showItemsWithNoDataFieldIds ?? []),
    ],
    ...(definition.style
      ? { style: { ...definition.style } }
      : {}),
    measures: definition.measures.map((measure) => ({
      ...measure,
      ...(measure.valueCalculation
        ? {
            valueCalculation: clonePivotValueCalculation(
              measure.valueCalculation,
            ),
          }
        : {}),
    })),
    sort: (definition.sort ?? []).map((rule) => ({
      ...rule,
      by: { ...rule.by },
    })),
    subtotals: (definition.subtotals ?? []).map((rule) => ({ ...rule })),
  };
}

function findPivotFieldAreaItem(
  definition: PivotDefinition,
  area: SpreadsheetPivotTableFieldArea,
  itemId: string,
): PivotFieldAreaItemLocation | null {
  switch (area) {
    case "filters": {
      const itemFilters = getPivotItemFilters(definition);
      const index = itemFilters.findIndex((filter) => filter.id === itemId);
      return index < 0
        ? null
        : { fieldId: itemFilters[index]!.fieldId, index };
    }
    case "columns": {
      const index = definition.columnFieldIds.indexOf(itemId);
      return index < 0 ? null : { fieldId: itemId, index };
    }
    case "rows": {
      const index = definition.rowFieldIds.indexOf(itemId);
      return index < 0 ? null : { fieldId: itemId, index };
    }
    case "values": {
      const index = definition.measures.findIndex(
        (measure) => measure.id === itemId,
      );
      return index < 0
        ? null
        : { fieldId: definition.measures[index]!.sourceFieldId, index };
    }
  }
}

function canAddFieldToArea(
  definition: PivotDefinition,
  fieldId: string,
  area: SpreadsheetPivotTableFieldArea,
): boolean {
  switch (area) {
    case "filters":
      return !getPivotItemFilters(definition)
        .some((filter) => filter.fieldId === fieldId);
    case "columns":
    case "rows":
      return !definition.rowFieldIds.includes(fieldId)
        && !definition.columnFieldIds.includes(fieldId);
    case "values":
      return true;
  }
}

function addFieldToArea(
  definition: MutablePivotDefinition,
  pivotTable: SpreadsheetPivotTable,
  field: PivotFieldProfile,
  area: SpreadsheetPivotTableFieldArea,
  toIndex?: number,
): void {
  switch (area) {
    case "filters": {
      const filter: PivotItemFilter = {
        id: nextPivotFilterId(pivotTable, definition),
        kind: "items",
        fieldId: field.id,
        mode: "exclude",
        items: [],
      };
      const itemFilters = getPivotItemFilters(definition);
      itemFilters.splice(
        normalizePivotFieldInsertionIndex(toIndex, itemFilters.length),
        0,
        filter,
      );
      replacePivotItemFilters(definition, itemFilters);
      return;
    }
    case "columns":
      definition.columnFieldIds.splice(
        normalizePivotFieldInsertionIndex(
          toIndex,
          definition.columnFieldIds.length,
        ),
        0,
        field.id,
      );
      return;
    case "rows":
      definition.rowFieldIds.splice(
        normalizePivotFieldInsertionIndex(
          toIndex,
          definition.rowFieldIds.length,
        ),
        0,
        field.id,
      );
      return;
    case "values": {
      const aggregation: PivotAggregation = field.isNumeric ? "sum" : "count";
      const measure: PivotMeasure = {
        id: nextPivotMeasureId(pivotTable, definition),
        sourceFieldId: field.id,
        caption: createUniqueMeasureCaption(
          aggregation,
          field.name,
          definition.measures,
        ),
        summarizeBy: aggregation,
      };
      definition.measures.splice(
        normalizePivotFieldInsertionIndex(toIndex, definition.measures.length),
        0,
        measure,
      );
    }
  }
}

function normalizePivotFieldInsertionIndex(
  toIndex: number | undefined,
  itemCount: number,
): number {
  return toIndex === undefined ? itemCount : Math.min(toIndex, itemCount);
}

function removeFieldAreaItem(
  definition: MutablePivotDefinition,
  area: SpreadsheetPivotTableFieldArea,
  index: number,
): void {
  switch (area) {
    case "filters":
      {
        const itemFilters = getPivotItemFilters(definition);
        itemFilters.splice(index, 1);
        replacePivotItemFilters(definition, itemFilters);
      }
      return;
    case "columns":
      definition.columnFieldIds.splice(index, 1);
      return;
    case "rows":
      definition.rowFieldIds.splice(index, 1);
      return;
    case "values":
      definition.measures.splice(index, 1);
  }
}

function reorderFieldAreaItem(
  definition: MutablePivotDefinition,
  area: SpreadsheetPivotTableFieldArea,
  fromIndex: number,
  toIndex: number,
): void {
  switch (area) {
    case "filters": {
      const itemFilters = getPivotItemFilters(definition);
      const [item] = itemFilters.splice(fromIndex, 1);
      itemFilters.splice(toIndex, 0, item!);
      replacePivotItemFilters(definition, itemFilters);
      return;
    }
    case "columns": {
      const [item] = definition.columnFieldIds.splice(fromIndex, 1);
      definition.columnFieldIds.splice(toIndex, 0, item!);
      return;
    }
    case "rows": {
      const [item] = definition.rowFieldIds.splice(fromIndex, 1);
      definition.rowFieldIds.splice(toIndex, 0, item!);
      return;
    }
    case "values": {
      const [item] = definition.measures.splice(fromIndex, 1);
      definition.measures.splice(toIndex, 0, item!);
    }
  }
}

function getPivotFieldAreaItemCount(
  definition: PivotDefinition,
  area: SpreadsheetPivotTableFieldArea,
): number {
  switch (area) {
    case "filters":
      return getPivotItemFilters(definition).length;
    case "columns":
      return definition.columnFieldIds.length;
    case "rows":
      return definition.rowFieldIds.length;
    case "values":
      return definition.measures.length;
  }
}

function getPivotFieldAreas(
  definition: PivotDefinition,
  fieldId: string,
): SpreadsheetPivotTableFieldArea[] {
  return PIVOT_FIELD_AREAS.filter((area) => {
    switch (area) {
      case "filters":
        return getPivotItemFilters(definition)
          .some((filter) => filter.fieldId === fieldId);
      case "columns":
        return definition.columnFieldIds.includes(fieldId);
      case "rows":
        return definition.rowFieldIds.includes(fieldId);
      case "values":
        return definition.measures.some(
          (measure) => measure.sourceFieldId === fieldId,
        );
    }
  });
}

function createAddFieldCommandOptions(
  pivotTable: SpreadsheetPivotTable,
  definition: PivotDefinition,
  fieldId: string,
): SpreadsheetPivotTableAreaCommandOption[] {
  return PIVOT_FIELD_AREAS
    .filter((area) => canAddFieldToArea(definition, fieldId, area))
    .map((area) => ({
      area,
      command: {
        kind: "addPivotTableField",
        pivotTableId: pivotTable.id,
        fieldId,
        area,
      },
    }));
}

function createFieldAreaItemReadModel({
  aggregation,
  area,
  axisFieldId,
  axisItemFilter,
  definition,
  displayFormat,
  valueCalculation,
  fieldKind,
  fieldId,
  filter,
  id,
  index,
  itemCount,
  kind,
  label,
  numericBackend,
  pivotTable,
  resolved,
}: CreateFieldAreaItemReadModelInput): SpreadsheetPivotTableFieldAreaItemReadModel {
  const canLeaveArea = area !== "values" || definition.measures.length > 1;
  const dateGroupingRule = definition.dateGroupings?.find(
    (rule) => rule.fieldId === fieldId,
  );
  const numericGroupingRule = definition.numericGroupings?.find(
    (rule) => rule.fieldId === fieldId,
  );
  const manualGroupingRule = definition.manualGroupings?.find(
    (rule) => rule.fieldId === fieldId,
  );
  const definitionWithoutItem = createMutablePivotDefinition(definition);
  removeFieldAreaItem(definitionWithoutItem, area, index);
  const moveCommands = canLeaveArea
    ? PIVOT_FIELD_AREAS
        .filter((targetArea) => (
          targetArea !== area
          && canAddFieldToArea(definitionWithoutItem, fieldId, targetArea)
        ))
        .map((targetArea) => ({
          area: targetArea,
          command: {
            kind: "movePivotTableField" as const,
            pivotTableId: pivotTable.id,
            itemId: id,
            fromArea: area,
            toArea: targetArea,
          },
        }))
    : [];

  return {
    id,
    fieldId,
    label,
    kind,
    ...(aggregation ? { aggregation } : {}),
    ...(valueCalculation ? { valueCalculation } : {}),
    ...(filter ? { filter } : {}),
    ...(manualGroupingRule
      ? {
          manualGrouping: createPivotTableManualGroupingSettingsReadModel(
            pivotTable,
            manualGroupingRule,
            resolved,
            numericBackend,
          ),
        }
      : {}),
    ...((area === "rows" || area === "columns")
      && (!dateGroupingRule || dateGroupingRule.levels.length === 1)
      ? createPivotTableAxisFieldReadModel(
          pivotTable,
          definition,
          axisFieldId ?? fieldId,
          numericBackend,
          axisItemFilter,
        )
      : {}),
    ...(
      (area === "rows" || area === "columns")
      && kind === "field"
      && (fieldKind === "date" || fieldKind === "date-time")
        ? {
            dateGrouping: {
              presetId: getPivotDateGroupingPresetId(
                dateGroupingRule?.levels ?? [],
              ),
              options: PIVOT_DATE_GROUPING_PRESETS.map((preset) => ({
                id: preset.id,
                levels: [...preset.levels],
                command: {
                  kind: "setPivotTableFieldDateGrouping" as const,
                  pivotTableId: pivotTable.id,
                  fieldId,
                  levels: [...preset.levels],
                },
              })),
            },
          }
        : {}
    ),
    ...(
      (area === "rows" || area === "columns")
      && kind === "field"
      && fieldKind === "number"
        ? {
            numericGrouping: createPivotNumericGroupingReadModel(
              pivotTable,
              fieldId,
              numericGroupingRule,
              resolved,
              numericBackend,
            ),
          }
        : {}
    ),
    ...(area === "rows" || area === "columns"
      ? {
          subtotal: {
            mode: definition.subtotals?.find(
              (rule) => rule.fieldId === fieldId,
            )?.mode ?? "none",
            options: PIVOT_SUBTOTAL_MODES.map((mode) => ({
              mode,
              command: {
                kind: "setPivotTableFieldSubtotal" as const,
                pivotTableId: pivotTable.id,
                fieldId,
                mode,
              },
            })),
          },
          showItemsWithNoData: {
            checked: definition.showItemsWithNoDataFieldIds?.includes(fieldId)
              ?? false,
            command: {
              kind: "setPivotTableFieldShowItemsWithNoData" as const,
              pivotTableId: pivotTable.id,
              fieldId,
              value: !definition.showItemsWithNoDataFieldIds?.includes(fieldId),
            },
          },
        }
      : {}),
    moveCommands,
    ...(canLeaveArea
      ? {
          removeCommand: {
            kind: "removePivotTableField",
            pivotTableId: pivotTable.id,
            itemId: id,
            area,
          } as const,
        }
      : {}),
    ...(index > 0
      ? {
          moveUpCommand: {
            kind: "reorderPivotTableField",
            pivotTableId: pivotTable.id,
            itemId: id,
            area,
            toIndex: index - 1,
          } as const,
        }
      : {}),
    ...(index < itemCount - 1
      ? {
          moveDownCommand: {
            kind: "reorderPivotTableField",
            pivotTableId: pivotTable.id,
            itemId: id,
            area,
            toIndex: index + 1,
          } as const,
        }
      : {}),
    ...(kind === "measure"
      ? {
          captionCommand: {
            kind: "setPivotTableMeasureCaption" as const,
            pivotTableId: pivotTable.id,
            measureId: id,
            caption: label,
          },
          settingsCommand: {
            kind: "setPivotTableMeasureSettings" as const,
            pivotTableId: pivotTable.id,
            measureId: id,
            caption: label,
            ...(displayFormat ? { displayFormat } : {}),
            valueCalculation: clonePivotValueCalculation(
              valueCalculation?.value ?? DEFAULT_PIVOT_VALUE_CALCULATION,
            ),
          },
          aggregationCommands: PIVOT_AGGREGATIONS.map((nextAggregation) => ({
            aggregation: nextAggregation,
            command: {
              kind: "setPivotTableMeasureAggregation",
              pivotTableId: pivotTable.id,
              measureId: id,
              aggregation: nextAggregation,
            },
          })),
        }
      : {}),
  };
}

function createPivotTableValueCalculationReadModel(
  value: PivotValueCalculation,
  definition: PivotDefinition,
  resolved: ResolvedPivotSource,
  effectiveSourceFields: readonly ResolvedPivotSourceField[],
  effectiveSourceMembers: readonly PivotSourceMember[] | null,
  numericBackend: NumericBackend,
  formatOptions: {
    dateOrderPreference?: SpreadsheetSettings["dateOrderPreference"];
    locale?: string;
  },
): SpreadsheetPivotTableValueCalculationReadModel {
  const effectiveValue = isPivotBaseFieldValueCalculation(value)
    ? {
        ...clonePivotValueCalculation(value),
        baseFieldId: getEffectivePivotBaseFieldId(
          definition,
          value.baseFieldId,
        ),
      }
    : clonePivotValueCalculation(value);
  const effectiveFieldById = new Map(
    effectiveSourceFields.map((field) => [field.id, field]),
  );
  const baseFields = [
    ...definition.rowFieldIds,
    ...definition.columnFieldIds,
  ].flatMap((fieldId) => getEffectivePivotAxisFieldIds(
    definition,
    fieldId,
  )).map((fieldId) => ({
    fieldId,
    label: effectiveFieldById.get(fieldId)?.name ?? fieldId,
    items: (
      effectiveSourceMembers
        ? createPivotFilterMembersFromMembers(
            fieldId,
            effectiveSourceFields,
            effectiveSourceMembers,
            numericBackend,
            formatOptions,
          )
        : createPivotFilterMembers(
            resolved,
            fieldId,
            numericBackend,
            formatOptions,
          )
    ).map((member) => ({
      key: `item:${member.key}`,
      label: member.label,
      value: clonePivotCellValue(member.value),
    })),
  }));
  const selectedBaseItemKey = !isPivotBaseItemValueCalculation(effectiveValue)
    ? "previous"
    : effectiveValue.baseItem.kind === "item"
      ? `item:${createPivotCellValueKey(
          effectiveValue.baseItem.value,
          numericBackend,
        )}`
      : effectiveValue.baseItem.kind;
  return {
    value: effectiveValue,
    selectedBaseItemKey,
    baseFields,
  };
}

function clonePivotValueCalculation(
  value: PivotValueCalculation,
): PivotValueCalculation {
  if (!isPivotBaseItemValueCalculation(value)) return { ...value };
  return {
    ...value,
    baseItem: value.baseItem.kind === "item"
      ? {
          kind: "item",
          value: clonePivotCellValue(value.baseItem.value),
        }
      : { ...value.baseItem },
  };
}

function arePivotValueCalculationsEqual(
  left: PivotValueCalculation,
  right: PivotValueCalculation,
  numericBackend: NumericBackend,
): boolean {
  if (left.kind !== right.kind) return false;
  if (
    !isPivotBaseFieldValueCalculation(left)
    || !isPivotBaseFieldValueCalculation(right)
  ) {
    return true;
  }
  if (left.baseFieldId !== right.baseFieldId) return false;
  if (
    !isPivotBaseItemValueCalculation(left)
    || !isPivotBaseItemValueCalculation(right)
  ) return true;
  if (left.baseItem.kind !== right.baseItem.kind) return false;
  return left.baseItem.kind !== "item" || right.baseItem.kind !== "item"
    ? true
    : arePivotCellValuesEqual(
        left.baseItem.value,
        right.baseItem.value,
        numericBackend,
      );
}

function arePivotSortRulesEqual(
  left: PivotSortRule,
  right: PivotSortRule,
): boolean {
  return left.fieldId === right.fieldId
    && left.direction === right.direction
    && left.by.kind === right.by.kind
    && (
      left.by.kind === "label"
      || (
        right.by.kind === "value"
        && left.by.measureId === right.by.measureId
      )
    );
}

function prunePivotAxisFeatures(definition: MutablePivotDefinition): void {
  const authoredAxisFieldIds = new Set([
    ...definition.rowFieldIds,
    ...definition.columnFieldIds,
  ]);
  const effectiveAxisFieldIds = new Set(
    [...authoredAxisFieldIds].flatMap((fieldId) => (
      getEffectivePivotAxisFieldIds(definition, fieldId)
    )),
  );
  const validAxisFieldIds = new Set([
    ...authoredAxisFieldIds,
    ...effectiveAxisFieldIds,
  ]);
  const measureIds = new Set(
    definition.measures.map((measure) => measure.id),
  );
  definition.dateGroupings = definition.dateGroupings.filter((rule) => (
    authoredAxisFieldIds.has(rule.fieldId)
  ));
  definition.numericGroupings = definition.numericGroupings.filter((rule) => (
    authoredAxisFieldIds.has(rule.fieldId)
  ));
  definition.manualGroupings = definition.manualGroupings.filter((rule) => (
    authoredAxisFieldIds.has(rule.fieldId)
  ));
  definition.sort = definition.sort.filter((rule) => (
    validAxisFieldIds.has(rule.fieldId)
    && (
      rule.by.kind === "label"
      || measureIds.has(rule.by.measureId)
    )
  ));
  definition.subtotals = definition.subtotals.filter((rule) => (
    validAxisFieldIds.has(rule.fieldId)
  ));
  definition.showItemsWithNoDataFieldIds =
    definition.showItemsWithNoDataFieldIds.filter((fieldId) => (
      validAxisFieldIds.has(fieldId)
    ));
  definition.measures = definition.measures.map((measure) => {
    if (
      !isPivotBaseFieldValueCalculation(measure.valueCalculation)
      || validAxisFieldIds.has(measure.valueCalculation.baseFieldId)
    ) {
      return measure;
    }
    const { valueCalculation: _valueCalculation, ...baseMeasure } = measure;
    return baseMeasure;
  });
  definition.filters = definition.filters.filter((filter) => (
    filter.kind === "items"
    || (
      validAxisFieldIds.has(filter.fieldId)
      && (
        filter.kind === "axisItems"
        ||
        filter.kind === "label"
        || (
          (filter.kind === "value" || filter.kind === "rank")
          && measureIds.has(filter.measureId)
        )
      )
    )
  ));
}

function getEffectivePivotAxisFieldIds(
  definition: PivotDefinition,
  fieldId: string,
): readonly string[] {
  const dateGrouping = definition.dateGroupings?.find(
    (rule) => rule.fieldId === fieldId,
  );
  if (dateGrouping) {
    return dateGrouping.levels.map((level) => (
      getPivotDateGroupingFieldId(fieldId, level)
    ));
  }
  if (definition.numericGroupings?.some((rule) => rule.fieldId === fieldId)) {
    return [getPivotNumericGroupingFieldId(fieldId)];
  }
  if (definition.manualGroupings?.some((rule) => rule.fieldId === fieldId)) {
    return [getPivotManualGroupingFieldId(fieldId)];
  }
  return [fieldId];
}

function getEffectivePivotBaseFieldId(
  definition: PivotDefinition,
  baseFieldId: string,
): string {
  const effectiveAxisFieldIds = [
    ...definition.rowFieldIds,
    ...definition.columnFieldIds,
  ].flatMap((fieldId) => getEffectivePivotAxisFieldIds(definition, fieldId));
  if (effectiveAxisFieldIds.includes(baseFieldId)) return baseFieldId;
  const replacements = getEffectivePivotAxisFieldIds(
    definition,
    baseFieldId,
  );
  return replacements[replacements.length - 1] ?? baseFieldId;
}

function clearPivotAxisFieldFeatures(
  definition: MutablePivotDefinition,
  fieldId: string,
): void {
  const relatedFieldIds = new Set([
    fieldId,
    ...getEffectivePivotAxisFieldIds(definition, fieldId),
  ]);
  definition.filters = definition.filters.filter((filter) => (
    filter.kind === "items" || !relatedFieldIds.has(filter.fieldId)
  ));
  definition.sort = definition.sort.filter(
    (rule) => !relatedFieldIds.has(rule.fieldId),
  );
  definition.subtotals = definition.subtotals.filter(
    (rule) => !relatedFieldIds.has(rule.fieldId),
  );
  definition.showItemsWithNoDataFieldIds =
    definition.showItemsWithNoDataFieldIds.filter(
      (candidate) => !relatedFieldIds.has(candidate),
    );
  definition.measures = definition.measures.map((measure) => (
    isPivotBaseFieldValueCalculation(measure.valueCalculation)
    && relatedFieldIds.has(measure.valueCalculation.baseFieldId)
      ? isPivotBaseItemValueCalculation(measure.valueCalculation)
        && measure.valueCalculation.baseItem.kind === "item"
        && measure.valueCalculation.baseFieldId !== fieldId
        ? removePivotMeasureValueCalculation(measure)
        : {
            ...measure,
            valueCalculation: {
              ...clonePivotValueCalculation(measure.valueCalculation),
              baseFieldId: fieldId,
            },
          }
      : measure
  ));
}

function removePivotMeasureValueCalculation(
  measure: PivotMeasure,
): PivotMeasure {
  const { valueCalculation: _valueCalculation, ...baseMeasure } = measure;
  return baseMeasure;
}

function createPivotNumericGroupingReadModel(
  pivotTable: SpreadsheetPivotTable,
  fieldId: string,
  rule: PivotNumericGroupingRule | undefined,
  resolved: ResolvedPivotSource,
  numericBackend: NumericBackend,
): SpreadsheetPivotTableNumericGroupingReadModel {
  const defaults = rule ?? getPivotNumericGroupingDefaults(
    fieldId,
    resolved,
    numericBackend,
  );
  const start = numericBackend.toCanonicalString(defaults.start);
  const end = numericBackend.toCanonicalString(defaults.end);
  const step = numericBackend.toCanonicalString(defaults.step);
  return {
    isActive: rule !== undefined,
    start,
    end,
    step,
    applyCommand: {
      kind: "setPivotTableFieldNumericGrouping",
      pivotTableId: pivotTable.id,
      fieldId,
      start,
      end,
      step,
    },
    clearCommand: {
      kind: "clearPivotTableFieldNumericGrouping",
      pivotTableId: pivotTable.id,
      fieldId,
    },
  };
}

function getPivotNumericGroupingDefaults(
  fieldId: string,
  resolved: ResolvedPivotSource,
  numericBackend: NumericBackend,
): Omit<PivotNumericGroupingRule, "fieldId"> {
  let minimum: NumericValue | null = null;
  let maximum: NumericValue | null = null;
  for (const record of resolved.records) {
    const value = record[fieldId];
    if (!isNumericValue(value)) continue;
    if (!minimum || numericBackend.compare(value, minimum) < 0) {
      minimum = value;
    }
    if (!maximum || numericBackend.compare(value, maximum) > 0) {
      maximum = value;
    }
  }
  const start = minimum
    ? { ...minimum }
    : numericBackend.fromNumber(0);
  const end = maximum && numericBackend.compare(start, maximum) < 0
    ? { ...maximum }
    : numericBackend.add(start, numericBackend.fromNumber(1));
  const range = numericBackend.toApproxNumber(
    numericBackend.sub(end, start),
  );
  const rawStep = range / 10;
  const magnitude = 10 ** Math.floor(Math.log10(rawStep));
  const normalized = rawStep / magnitude;
  const niceFactor = normalized <= 1
    ? 1
    : normalized <= 2
      ? 2
      : normalized <= 5
        ? 5
        : 10;
  const step = numericBackend.fromNumber(niceFactor * magnitude);
  return { start, end, step };
}

function getPivotDateGroupingPresetId(
  levels: readonly PivotDateGroupingLevel[],
): SpreadsheetPivotTableDateGroupingPresetId {
  return PIVOT_DATE_GROUPING_PRESETS.find((preset) => (
    preset.levels.length === levels.length
    && preset.levels.every((level, index) => level === levels[index])
  ))?.id ?? "none";
}

function getPivotItemFilters(
  definition: PivotDefinition,
): PivotItemFilter[] {
  return definition.filters.filter(
    (filter): filter is PivotItemFilter => filter.kind === "items",
  ).map((filter) => ({
    ...filter,
    items: [...filter.items],
  }));
}

function replacePivotItemFilters(
  definition: MutablePivotDefinition,
  itemFilters: readonly PivotItemFilter[],
): void {
  const axisFilters = definition.filters.filter(
    (filter) => filter.kind !== "items",
  );
  definition.filters = [
    ...itemFilters.map((filter) => ({
      ...filter,
      items: [...filter.items],
    })),
    ...axisFilters,
  ];
}

function setsEqual(
  left: ReadonlySet<string>,
  right: ReadonlySet<string>,
): boolean {
  return left.size === right.size
    && [...left].every((value) => right.has(value));
}

function clonePivotTableGridFilterMenuTarget(
  target: SpreadsheetPivotTableGridFilterMenuTarget,
): SpreadsheetPivotTableGridFilterMenuTarget {
  return { ...target };
}

function arePivotTableGridFilterMenuTargetsEqual(
  left: SpreadsheetPivotTableGridFilterMenuTarget | null,
  right: SpreadsheetPivotTableGridFilterMenuTarget | null,
): boolean {
  return left?.pivotTableId === right?.pivotTableId
    && left?.filterId === right?.filterId
    && left?.fieldId === right?.fieldId;
}

function nextPivotFilterId(
  pivotTable: SpreadsheetPivotTable,
  definition: PivotDefinition,
): string {
  let index = 1;
  while (
    definition.filters.some(
      (filter) => filter.id === `${pivotTable.id}:filter:${index}`,
    )
  ) {
    index += 1;
  }
  return `${pivotTable.id}:filter:${index}`;
}

function nextPivotMeasureId(
  pivotTable: SpreadsheetPivotTable,
  definition: PivotDefinition,
): string {
  let index = 1;
  while (
    definition.measures.some(
      (measure) => measure.id === `${pivotTable.sourceId}:measure:${index}`,
    )
  ) {
    index += 1;
  }
  return `${pivotTable.sourceId}:measure:${index}`;
}

function createMeasureCaption(
  aggregation: PivotAggregation,
  fieldName: string,
): string {
  const prefix: Record<PivotAggregation, string> = {
    sum: "Sum",
    count: "Count",
    countNumbers: "Count Numbers",
    average: "Average",
    min: "Min",
    max: "Max",
  };
  return `${prefix[aggregation]} of ${fieldName}`;
}

function createUniqueMeasureCaption(
  aggregation: PivotAggregation,
  fieldName: string,
  measures: readonly PivotMeasure[],
  excludedMeasureId?: string,
): string {
  const baseCaption = createMeasureCaption(aggregation, fieldName);
  const captions = new Set(
    measures
      .filter((measure) => measure.id !== excludedMeasureId)
      .map((measure) => normalizePivotMeasureCaptionKey(measure.caption)),
  );
  if (!captions.has(normalizePivotMeasureCaptionKey(baseCaption))) {
    return baseCaption;
  }

  let suffix = 2;
  while (
    captions.has(normalizePivotMeasureCaptionKey(`${baseCaption}${suffix}`))
  ) {
    suffix += 1;
  }
  return `${baseCaption}${suffix}`;
}

function isAutomaticMeasureCaption(
  caption: string,
  aggregation: PivotAggregation,
  fieldName: string,
): boolean {
  const baseCaption = createMeasureCaption(aggregation, fieldName);
  if (caption === baseCaption) return true;
  if (!caption.startsWith(baseCaption)) return false;
  const suffix = caption.slice(baseCaption.length);
  if (!/^\d+$/.test(suffix)) return false;
  const suffixNumber = Number(suffix);
  return Number.isSafeInteger(suffixNumber)
    && suffixNumber >= 2
    && String(suffixNumber) === suffix;
}

function isPivotMeasureCaptionTaken(
  definition: PivotDefinition,
  caption: string,
  excludedMeasureId: string,
): boolean {
  const captionKey = normalizePivotMeasureCaptionKey(caption);
  return definition.measures.some((measure) => (
    measure.id !== excludedMeasureId
    && normalizePivotMeasureCaptionKey(measure.caption) === captionKey
  ));
}

function normalizePivotMeasureCaptionKey(caption: string): string {
  return caption.trim().toLowerCase();
}

function isPivotTableFieldArea(
  value: unknown,
): value is SpreadsheetPivotTableFieldArea {
  return typeof value === "string"
    && PIVOT_FIELD_AREAS.includes(value as SpreadsheetPivotTableFieldArea);
}

function isPivotAggregation(value: unknown): value is PivotAggregation {
  return typeof value === "string"
    && PIVOT_AGGREGATIONS.includes(value as PivotAggregation);
}

function isPivotSortDirection(value: unknown): value is PivotSortDirection {
  return value === "ascending" || value === "descending";
}

function isPivotSortBy(value: unknown): value is PivotSortBy {
  if (!value || typeof value !== "object") return false;
  const candidate = value as Record<string, unknown>;
  return candidate.kind === "label"
    || (
      candidate.kind === "value"
      && typeof candidate.measureId === "string"
      && candidate.measureId.length > 0
    );
}

function isPivotLabelFilterOperator(
  value: unknown,
): value is PivotLabelFilterOperator {
  return value === "equals"
    || value === "notEquals"
    || value === "beginsWith"
    || value === "endsWith"
    || value === "contains"
    || value === "doesNotContain";
}

function isPivotValueFilterOperator(
  value: unknown,
): value is PivotValueFilterOperator {
  return value === "equals"
    || value === "notEquals"
    || value === "greaterThan"
    || value === "greaterThanOrEqual"
    || value === "lessThan"
    || value === "lessThanOrEqual"
    || value === "between"
    || value === "notBetween";
}

function isPivotRankFilterDirection(
  value: unknown,
): value is PivotRankFilterDirection {
  return value === "top" || value === "bottom";
}

function isOptionalPivotTableTargetIndex(value: unknown): boolean {
  return value === undefined
    || (
      typeof value === "number"
      && Number.isInteger(value)
      && value >= 0
    );
}

function createFieldProfiles(
  resolved: ResolvedPivotSource,
): PivotFieldProfile[] {
  return resolved.fields.map((field) => ({
    id: field.id,
    kind: field.kind,
    name: field.name,
    isNumeric: field.kind === "number",
  }));
}

function createInitialDefinition(
  resolved: ResolvedPivotSource,
): PivotDefinition {
  const fields = createFieldProfiles(resolved);
  const numericFields = fields.filter((field) => field.isNumeric);
  const valueFields = numericFields.length > 0 ? numericFields : fields.slice(0, 1);

  return {
    rowFieldIds: fields
      .filter((field) => !field.isNumeric)
      .map((field) => field.id),
    columnFieldIds: [],
    collapsedColumnMemberIds: [],
    collapsedRowMemberIds: [],
    dateGroupings: [],
    manualGroupings: [],
    numericGroupings: [],
    filters: [],
    grandTotalMode: DEFAULT_PIVOT_GRAND_TOTAL_MODE,
    reportLayout: DEFAULT_PIVOT_REPORT_LAYOUT,
    repeatItemLabels: DEFAULT_PIVOT_REPEAT_ITEM_LABELS,
    showItemsWithNoDataFieldIds: [],
    sort: [],
    style: { ...DEFAULT_NEW_PIVOT_STYLE_OPTIONS },
    subtotals: [],
    measures: valueFields.map((field, index) => {
      const summarizeBy: PivotAggregation = field.isNumeric ? "sum" : "count";
      const prefix = field.isNumeric ? "Sum" : "Count";
      return {
        id: `${resolved.source.id}:measure:${index + 1}`,
        sourceFieldId: field.id,
        caption: `${prefix} of ${field.name}`,
        summarizeBy,
      };
    }),
  };
}

function findPivotMemberNode(
  nodes: readonly PivotMemberNode[],
  memberId: string,
): PivotMemberNode | null {
  for (const node of nodes) {
    if (node.id === memberId) return node;
    const child = findPivotMemberNode(node.children, memberId);
    if (child) return child;
  }
  return null;
}

function createPivotTableDuplicateDestination(
  pivotTable: SpreadsheetPivotTable,
  resultState: PivotTableResultState | undefined,
  document: ReturnType<PivotTableSessionContext["engine"]["getState"]>,
): SpreadsheetPivotTableExistingDestinationInput {
  const range = resultState?.region?.range;
  if (!range) {
    return {
      kind: "existingSheet",
      sheetId: pivotTable.sheetId,
      anchor: coordToLabel(pivotTable.anchor),
    };
  }

  const height = range.end.row - range.start.row + 1;
  const width = range.end.col - range.start.col + 1;
  const candidates: CellCoord[] = [
    { row: range.end.row + 2, col: range.start.col },
    { row: range.start.row, col: range.end.col + 2 },
  ];
  const anchor = candidates.find((candidate) => (
    candidate.row >= 0
    && candidate.col >= 0
    && candidate.row + height <= document.config.rows
    && candidate.col + width <= document.config.cols
  )) ?? pivotTable.anchor;
  return {
    kind: "existingSheet",
    sheetId: pivotTable.sheetId,
    anchor: coordToLabel(anchor),
  };
}

function createPivotTableDestinationSheetReadModels(
  document: ReturnType<PivotTableSessionContext["engine"]["getState"]>,
): SpreadsheetPivotTableDestinationSheetReadModel[] {
  return document.sheetOrder.flatMap((sheetId) => {
    const sheet = document.sheets[sheetId];
    return sheet ? [{ id: sheet.id, name: sheet.name }] : [];
  });
}

function isPivotTableDestinationInput(
  value: unknown,
  allowNewSheet: boolean,
): value is SpreadsheetPivotTableDestinationInput {
  if (!value || typeof value !== "object") return false;
  const candidate = value as Record<string, unknown>;
  if (candidate.kind === "newSheet") return allowNewSheet;
  return candidate.kind === "existingSheet"
    && typeof candidate.sheetId === "string"
    && typeof candidate.anchor === "string";
}

function isPivotTableRangeSourceInput(
  value: unknown,
): value is SpreadsheetPivotTableRangeSourceInput {
  if (!value || typeof value !== "object") return false;
  const candidate = value as Record<string, unknown>;
  return candidate.kind === "range"
    && typeof candidate.sheetId === "string"
    && typeof candidate.range === "string";
}

function resolvePivotTableDestination(
  destination: SpreadsheetPivotTableDestinationInput,
  document: ReturnType<PivotTableSessionContext["engine"]["getState"]>,
): ResolvedPivotTableDestination | null {
  if (destination.kind === "newSheet") return destination;
  if (!document.sheets[destination.sheetId]) return null;

  const anchor = labelToCoord(destination.anchor.trim().replace(/\$/g, ""));
  if (
    !anchor
    || anchor.row < 0
    || anchor.col < 0
    || anchor.row >= document.config.rows
    || anchor.col >= document.config.cols
  ) {
    return null;
  }
  return {
    kind: "existingSheet",
    sheetId: destination.sheetId,
    anchor,
  };
}

type PrepareChangedPivotRangeSourceResult =
  | {
      ok: true;
      changed: false;
    }
  | {
      ok: true;
      changed: true;
      source: PivotSource;
    }
  | {
      ok: false;
    };

function prepareChangedPivotRangeSource(
  context: PivotTableSessionContext,
  currentSource: PivotSource,
  input: SpreadsheetPivotTableRangeSourceInput,
): PrepareChangedPivotRangeSourceResult {
  const document = context.engine.getState();
  if (!document.sheets[input.sheetId]) return { ok: false };
  const parsedRange = parseCellRangeText(input.range, document.config);
  if (!parsedRange) return { ok: false };

  const currentRangeInput = createPivotTableRangeSourceInput(
    currentSource,
    document,
  );
  if (!currentRangeInput) return { ok: false };
  if (
    currentRangeInput.sheetId === input.sheetId
    && areCellRangesEqual(
      parsedRange,
      parseCellRangeText(currentRangeInput.range, document.config)!,
    )
  ) {
    return { ok: true, changed: false };
  }

  try {
    const currentResolved = context.engine.resolvePivotSource(currentSource);
    const width = Math.abs(parsedRange.end.col - parsedRange.start.col) + 1;
    const candidateSource = createPivotRangeSource({
      id: currentSource.id,
      sheetId: input.sheetId,
      range: parsedRange,
      refreshPolicy: currentSource.refreshPolicy,
      fieldIds: Array.from(
        { length: width },
        (_, index) => `${currentSource.id}:candidate:${index + 1}`,
      ),
    });
    const candidateResolved = context.engine.resolvePivotSource(candidateSource);
    if (candidateResolved.records.length === 0) return { ok: false };

    const currentFieldIdByName = new Map(
      currentResolved.fields.map((field) => [field.name, field.id]),
    );
    const reservedFieldIds = new Set(
      currentResolved.fields.map((field) => field.id),
    );
    const assignedFieldIds = new Set<string>();
    let nextFieldIndex = 1;
    const nextFieldId = (): string => {
      while (
        reservedFieldIds.has(`${currentSource.id}:field:${nextFieldIndex}`)
        || assignedFieldIds.has(`${currentSource.id}:field:${nextFieldIndex}`)
      ) {
        nextFieldIndex += 1;
      }
      const fieldId = `${currentSource.id}:field:${nextFieldIndex}`;
      nextFieldIndex += 1;
      return fieldId;
    };
    const fieldIds = candidateResolved.fields.map((field) => {
      const retainedFieldId = currentFieldIdByName.get(field.name);
      const fieldId = retainedFieldId && !assignedFieldIds.has(retainedFieldId)
        ? retainedFieldId
        : nextFieldId();
      assignedFieldIds.add(fieldId);
      return fieldId;
    });

    return {
      ok: true,
      changed: true,
      source: createPivotRangeSource({
        id: currentSource.id,
        sheetId: input.sheetId,
        range: parsedRange,
        refreshPolicy: currentSource.refreshPolicy,
        fieldIds,
      }),
    };
  } catch (error) {
    if (error instanceof PivotSourceResolutionError) return { ok: false };
    throw error;
  }
}

function createPivotTableRangeSourceInput(
  source: PivotSource,
  document: ReturnType<PivotTableSessionContext["engine"]["getState"]>,
): SpreadsheetPivotTableRangeSourceInput | null {
  if (source.kind === "range") {
    return {
      kind: "range",
      sheetId: source.sheetId,
      range: formatCellRange(source.range),
    };
  }

  const table = document.tables[source.tableId];
  if (!table) return null;
  return {
    kind: "range",
    sheetId: table.sheetId,
    range: formatCellRange(table.range),
  };
}

function areCellRangesEqual(
  left: { start: CellCoord; end: CellCoord },
  right: { start: CellCoord; end: CellCoord },
): boolean {
  const leftBounds = normalizeBounds(left);
  const rightBounds = normalizeBounds(right);
  return leftBounds.topLeft.row === rightBounds.topLeft.row
    && leftBounds.topLeft.col === rightBounds.topLeft.col
    && leftBounds.bottomRight.row === rightBounds.bottomRight.row
    && leftBounds.bottomRight.col === rightBounds.bottomRight.col;
}

function nextPivotSourceId(
  sources: Record<string, PivotSource>,
): string {
  let index = 1;
  while (sources[`pivot-source-${index}`]) index += 1;
  return `pivot-source-${index}`;
}

function toCellRange(bounds: RectBounds) {
  return {
    start: { ...bounds.topLeft },
    end: { ...bounds.bottomRight },
  };
}

function formatAbsoluteRangeLabel(bounds: RectBounds): string {
  const normalized = normalizeBounds(bounds);
  const start = formatAbsoluteCoordLabel(normalized.topLeft);
  const end = formatAbsoluteCoordLabel(normalized.bottomRight);
  return start === end ? `=${start}` : `=${start}:${end}`;
}

function formatAbsoluteCoordLabel(coord: CellCoord): string {
  return `$${colToLetter(coord.col)}$${coord.row + 1}`;
}

function formatPivotSourceLabel(
  source: PivotSource,
  document: ReturnType<PivotTableSessionContext["engine"]["getState"]>,
): string {
  if (source.kind === "table") {
    return document.tables[source.tableId]?.name ?? source.tableId;
  }
  const sheetName = document.sheets[source.sheetId]?.name ?? source.sheetId;
  const serializedSheetName = /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(sheetName)
    ? sheetName
    : `'${sheetName.split("'").join("''")}'`;
  return `=${serializedSheetName}!${
    formatAbsoluteRangeLabel(normalizeBounds(source.range)).slice(1)
  }`;
}
