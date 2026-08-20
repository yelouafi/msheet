import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  resolveDisplayLanguage,
  type DisplayLanguageSetting,
  type SupportedDisplayLanguage,
} from "./display-language";

export type UiMessageKey =
  | "language.auto"
  | "language.english"
  | "language.french"
  | "language.englishUnitedStates"
  | "language.frenchFrance"
  | "settings.title"
  | "settings.dialogLabel"
  | "settings.close"
  | "settings.locale"
  | "settings.displayLanguage"
  | "settings.functionLanguage"
  | "settings.defaultCurrency"
  | "settings.dateOrder"
  | "settings.decimalSeparator"
  | "settings.thousandsSeparator"
  | "settings.separatorDefaultsHint"
  | "settings.cancel"
  | "settings.apply"
  | "goTo.dialogLabel"
  | "goTo.title"
  | "goTo.close"
  | "goTo.referenceLabel"
  | "goTo.placeholder"
  | "goTo.recent"
  | "goTo.namedRanges"
  | "goTo.special"
  | "goTo.specialButton"
  | "goTo.specialDialogLabel"
  | "goTo.specialTitle"
  | "goTo.specialSelect"
  | "goTo.specialOptions"
  | "goTo.noSpecialOptions"
  | "goTo.currentRegion"
  | "goTo.lastCell"
  | "goTo.blanks"
  | "goTo.constants"
  | "goTo.formulas"
  | "goTo.errors"
  | "goTo.comments"
  | "goTo.precedents"
  | "goTo.dependents"
  | "goTo.visibleCellsOnly"
  | "goTo.objects"
  | "goTo.currentArray"
  | "goTo.conditionalFormats"
  | "goTo.rowDifferences"
  | "goTo.dataValidation"
  | "goTo.columnDifferences"
  | "goTo.valueType.numbers"
  | "goTo.valueType.text"
  | "goTo.valueType.logicals"
  | "goTo.valueType.errors"
  | "goTo.ok"
  | "goTo.cancel"
  | "goTo.submit"
  | "goTo.empty"
  | "goTo.invalidReference"
  | "goTo.unknownName"
  | "goTo.unknownSheet"
  | "goTo.noCurrentRegion"
  | "goTo.noUsedCell"
  | "goTo.noMatchingCells"
  | "namedRanges.dialogLabel"
  | "namedRanges.title"
  | "namedRanges.description"
  | "namedRanges.close"
  | "namedRanges.definedNames"
  | "namedRanges.select"
  | "namedRanges.filter"
  | "namedRanges.filter.all"
  | "namedRanges.filter.errors"
  | "namedRanges.filter.noErrors"
  | "namedRanges.filter.worksheet"
  | "namedRanges.filter.workbook"
  | "namedRanges.filter.defined"
  | "namedRanges.filter.tables"
  | "namedRanges.new"
  | "namedRanges.empty"
  | "namedRanges.createTitle"
  | "namedRanges.editTitle"
  | "namedRanges.name"
  | "namedRanges.scope"
  | "namedRanges.scope.workbook"
  | "namedRanges.scope.worksheet"
  | "namedRanges.reference"
  | "namedRanges.value"
  | "namedRanges.comment"
  | "namedRanges.pickReference"
  | "namedRanges.donePicking"
  | "namedRanges.pickingHint"
  | "namedRanges.cancelPicking"
  | "namedRanges.generatedHint"
  | "namedRanges.tableHint"
  | "namedRanges.delete"
  | "namedRanges.goTo"
  | "namedRanges.cancel"
  | "namedRanges.save"
  | "namedRanges.error.duplicateName"
  | "namedRanges.error.commentTooLong"
  | "namedRanges.error.emptyName"
  | "namedRanges.error.emptyReference"
  | "namedRanges.error.generatedRange"
  | "namedRanges.error.invalidName"
  | "namedRanges.error.invalidReference"
  | "namedRanges.error.notFound"
  | "namedRanges.error.scopeChangeNotAllowed"
  | "namedRanges.error.tableNameConflict"
  | "namedRanges.error.unknownSheet"
  | "hyperlink.insert"
  | "hyperlink.createTitle"
  | "hyperlink.editTitle"
  | "hyperlink.open"
  | "hyperlink.remove"
  | "hyperlink.targetType"
  | "hyperlink.target.url"
  | "hyperlink.target.email"
  | "hyperlink.target.sheet"
  | "hyperlink.target.range"
  | "hyperlink.target.namedRange"
  | "hyperlink.displayText"
  | "hyperlink.url"
  | "hyperlink.address"
  | "hyperlink.sheet"
  | "hyperlink.reference"
  | "hyperlink.namedRange"
  | "hyperlink.tooltip"
  | "hyperlink.save"
  | "hyperlink.cancel"
  | "hyperlink.error.editing"
  | "hyperlink.error.invalidEmail"
  | "hyperlink.error.invalidReference"
  | "hyperlink.error.invalidUrl"
  | "hyperlink.error.missingTarget"
  | "hyperlink.error.noHyperlink"
  | "hyperlink.error.unknownName"
  | "hyperlink.error.unknownSheet"
  | "hyperlink.error.unsafeProtocol"
  | "hyperlink.error.writeRejected"
  | "find.dialogLabel"
  | "find.replaceDialogLabel"
  | "find.title"
  | "find.replaceTitle"
  | "find.close"
  | "find.tabFind"
  | "find.tabReplace"
  | "find.findWhat"
  | "find.replaceWith"
  | "find.placeholder"
  | "find.replacePlaceholder"
  | "find.options"
  | "find.showOptions"
  | "find.hideOptions"
  | "find.within"
  | "find.sheet"
  | "find.workbook"
  | "find.search"
  | "find.byRows"
  | "find.byColumns"
  | "find.lookIn"
  | "find.formulas"
  | "find.values"
  | "find.matchCase"
  | "find.matchEntireCell"
  | "find.findNext"
  | "find.findAll"
  | "find.replace"
  | "find.replaceAll"
  | "find.empty"
  | "find.noMatch"
  | "find.dataValidation"
  | "find.writeRejected"
  | "find.replacedCount"
  | "find.resultCount"
  | "find.results"
  | "commandFinder.title"
  | "commandFinder.open"
  | "commandFinder.placeholder"
  | "commandFinder.noResults"
  | "commandFinder.hintNavigate"
  | "commandFinder.hintOpen"
  | "commandFinder.closeConditionalFormatting"
  | "commandFinder.category.edit"
  | "commandFinder.category.format"
  | "commandFinder.category.data"
  | "commandFinder.category.insert"
  | "commandFinder.category.view"
  | "commandFinder.category.tools"
  | "menu.menubar"
  | "menu.file"
  | "menu.edit"
  | "menu.view"
  | "menu.insert"
  | "menu.format"
  | "menu.data"
  | "menu.download"
  | "menu.pageSetup"
  | "menu.findAndSelect"
  | "menu.fill"
  | "menu.delete"
  | "menu.pasteSpecial"
  | "menu.morePasteOptions"
  | "menu.viewMode"
  | "menu.show"
  | "menu.freeze"
  | "menu.split"
  | "menu.zoom"
  | "menu.cells"
  | "menu.rows"
  | "menu.columns"
  | "menu.functions"
  | "menu.number"
  | "menu.text"
  | "menu.fontSize"
  | "menu.mergeCells"
  | "menu.dataCleanup"
  | "view.formulaBar"
  | "view.formulas"
  | "view.headings"
  | "view.normal"
  | "view.pageLayout"
  | "view.pageBreakPreview"
  | "view.splitHorizontally"
  | "view.splitVertically"
  | "view.removeSplit"
  | "file.newWorkbook"
  | "file.openWorkbook"
  | "file.saveCopy"
  | "file.downloadXlsx"
  | "file.openError.invalidJson"
  | "file.openError.invalidEnvelope"
  | "file.openError.invalidDocument"
  | "file.openError.unsupportedVersion"
  | "file.openError.generic"
  | "file.xlsx.compatibilityWarningDetail"
  | "file.xlsx.openError.emptyWorkbook"
  | "file.xlsx.openError.fileTooLarge"
  | "file.xlsx.openError.invalidFile"
  | "file.xlsx.openError.generic"
  | "print.command"
  | "print.title"
  | "print.dialogLabel"
  | "print.close"
  | "print.print"
  | "print.pages"
  | "print.pageOf"
  | "print.scope"
  | "print.scope.selection"
  | "print.scope.activeSheet"
  | "print.scope.workbook"
  | "print.orientation"
  | "print.orientation.portrait"
  | "print.orientation.landscape"
  | "print.paperSize"
  | "print.paper.letter"
  | "print.paper.legal"
  | "print.paper.tabloid"
  | "print.paper.a3"
  | "print.paper.a4"
  | "print.paper.a5"
  | "print.paper.custom"
  | "print.widthMm"
  | "print.heightMm"
  | "print.margins"
  | "print.margins.normal"
  | "print.margins.narrow"
  | "print.margins.wide"
  | "print.margins.custom"
  | "print.margin.top"
  | "print.margin.right"
  | "print.margin.bottom"
  | "print.margin.left"
  | "print.scaling"
  | "print.scaling.actual"
  | "print.scaling.percentage"
  | "print.scaling.fitWidth"
  | "print.scaling.fitHeight"
  | "print.scaling.fitPage"
  | "print.gridlines"
  | "print.headings"
  | "print.activeSheetSettings"
  | "print.area"
  | "print.area.automatic"
  | "print.area.set"
  | "print.area.clear"
  | "print.breaks"
  | "print.breaks.automatic"
  | "print.breaks.insertRow"
  | "print.breaks.insertColumn"
  | "print.breaks.clear"
  | "print.breaks.beforeRow"
  | "print.breaks.beforeColumn"
  | "print.breaks.moveRowPosition"
  | "print.breaks.moveColumnPosition"
  | "print.breaks.move"
  | "print.breaks.remove"
  | "print.breaks.rowIndicator"
  | "print.breaks.columnIndicator"
  | "print.titles"
  | "print.titles.none"
  | "print.titles.rows"
  | "print.titles.columns"
  | "print.titles.setRows"
  | "print.titles.setColumns"
  | "print.titles.clearRows"
  | "print.titles.clearColumns"
  | "print.titles.clear"
  | "print.headerFooter"
  | "print.headerFooter.header"
  | "print.headerFooter.footer"
  | "print.headerFooter.left"
  | "print.headerFooter.center"
  | "print.headerFooter.right"
  | "print.headerFooter.none"
  | "print.headerFooter.customText"
  | "print.headerFooter.customTextLabel"
  | "print.headerFooter.pageNumber"
  | "print.headerFooter.pageCount"
  | "print.headerFooter.workbookName"
  | "print.headerFooter.sheetName"
  | "print.headerFooter.date"
  | "print.headerFooter.time"
  | "print.headerFooter.clear"
  | "print.headerFooter.clearAll"
  | "print.warnings"
  | "print.warning.unsupportedObject"
  | "print.warning.clippedObject"
  | "print.object.slicer"
  | "print.object.timeline"
  | "formulaBar.expand"
  | "formulaBar.collapse"
  | "formulaBar.accept"
  | "formulaBar.cancel"
  | "inspector.collapse"
  | "inspector.expand"
  | "inspector.close"
  | "workbook.name"
  | "workbook.untitled"
  | "workbook.rename"
  | "workbook.saving"
  | "workbook.savedLocally"
  | "workbook.saveError"
  | "feedback.calculationFailed"
  | "feedback.copied"
  | "feedback.cut"
  | "feedback.exported"
  | "feedback.imported"
  | "feedback.importFailed"
  | "feedback.hyperlinkBlocked"
  | "feedback.nativeOpened"
  | "feedback.nativeOpenFailed"
  | "feedback.nativeSaved"
  | "feedback.pasted"
  | "feedback.pasteFailed"
  | "feedback.saveFailed"
  | "feedback.sheetAdded"
  | "feedback.sheetCopied"
  | "feedback.sheetDeleted"
  | "feedback.sheetHidden"
  | "feedback.sheetMoved"
  | "feedback.sheetRenamed"
  | "feedback.sheetTabColorCleared"
  | "feedback.sheetTabColorSet"
  | "feedback.sheetUnhidden"
  | "feedback.workbookCreated"
  | "feedback.xlsxExportFailed"
  | "feedback.xlsxOpened"
  | "feedback.xlsxOpenedWithWarnings"
  | "feedback.xlsxOpenFailed"
  | "feedback.xlsxSaved"
  | "feedback.xlsxSavedWithWarnings"
  | "feedback.compatibilityDetails"
  | "feedback.dismiss"
  | "createTable.dialogLabel"
  | "createTable.title"
  | "createTable.rangeQuestion"
  | "createTable.useCurrentSelection"
  | "createTable.hasHeaders"
  | "createTable.ok"
  | "createTable.cancel"
  | "createTable.empty"
  | "createTable.invalidReference"
  | "createTable.invalidTableRange"
  | "dataValidation.dialogLabel"
  | "dataValidation.title"
  | "dataValidation.appliesTo"
  | "dataValidation.source"
  | "dataValidation.source.values"
  | "dataValidation.source.range"
  | "dataValidation.source.namedRange"
  | "dataValidation.source.checkbox"
  | "dataValidation.source.wholeNumber"
  | "dataValidation.source.decimal"
  | "dataValidation.source.date"
  | "dataValidation.source.time"
  | "dataValidation.source.textLength"
  | "dataValidation.source.customFormula"
  | "dataValidation.checkboxLabel"
  | "dataValidation.checkboxChecked"
  | "dataValidation.checkboxUnchecked"
  | "dataValidation.checkboxBlank"
  | "dataValidation.checkboxInvalid"
  | "dataValidation.booleanError"
  | "dataValidation.booleanWarning"
  | "dataValidation.wholeNumberError"
  | "dataValidation.wholeNumberWarning"
  | "dataValidation.decimalError"
  | "dataValidation.decimalWarning"
  | "dataValidation.dateError"
  | "dataValidation.dateWarning"
  | "dataValidation.timeError"
  | "dataValidation.timeWarning"
  | "dataValidation.textLengthError"
  | "dataValidation.textLengthWarning"
  | "dataValidation.customFormulaError"
  | "dataValidation.customFormulaWarning"
  | "dataValidation.comparison"
  | "dataValidation.operator.equal"
  | "dataValidation.operator.notEqual"
  | "dataValidation.operator.greaterThan"
  | "dataValidation.operator.lessThan"
  | "dataValidation.operator.greaterThanOrEqual"
  | "dataValidation.operator.lessThanOrEqual"
  | "dataValidation.operator.between"
  | "dataValidation.operator.notBetween"
  | "dataValidation.numberValue"
  | "dataValidation.numberMinimum"
  | "dataValidation.numberMaximum"
  | "dataValidation.invalidNumber"
  | "dataValidation.dateValue"
  | "dataValidation.dateMinimum"
  | "dataValidation.dateMaximum"
  | "dataValidation.invalidDate"
  | "dataValidation.timeValue"
  | "dataValidation.timeMinimum"
  | "dataValidation.timeMaximum"
  | "dataValidation.invalidTime"
  | "dataValidation.textLengthValue"
  | "dataValidation.textLengthMinimum"
  | "dataValidation.textLengthMaximum"
  | "dataValidation.invalidTextLength"
  | "dataValidation.customFormula"
  | "dataValidation.customFormulaPlaceholder"
  | "dataValidation.invalidCustomFormula"
  | "dataValidation.sourceSheet"
  | "dataValidation.sourceRange"
  | "dataValidation.pickSourceRange"
  | "dataValidation.pickFormulaReference"
  | "dataValidation.donePicking"
  | "dataValidation.pickingHint"
  | "dataValidation.formulaPickingHint"
  | "dataValidation.cancelPicking"
  | "dataValidation.sourceNamedRange"
  | "dataValidation.sourceChooseNamedRange"
  | "dataValidation.listValues"
  | "dataValidation.listPlaceholder"
  | "dataValidation.invalidBehavior"
  | "dataValidation.behavior.reject"
  | "dataValidation.behavior.warn"
  | "dataValidation.behavior.allow"
  | "dataValidation.allowBlank"
  | "dataValidation.inputMessage"
  | "dataValidation.errorMessage"
  | "dataValidation.invalidList"
  | "dataValidation.invalidRange"
  | "dataValidation.invalidNamedRange"
  | "dataValidation.sourceError.missingSheet"
  | "dataValidation.sourceError.missingNamedRange"
  | "dataValidation.sourceError.invalidRange"
  | "dataValidation.sourceError.deletedRange"
  | "dataValidation.sourceError.empty"
  | "dataValidation.sourceError.unresolved"
  | "dataValidation.applyFailed"
  | "dataValidation.clear"
  | "dataValidation.cancel"
  | "dataValidation.apply"
  | "dataValidation.openDropdown"
  | "dataValidation.dropdownLabel"
  | "pivotTable.dialogLabel"
  | "pivotTable.title"
  | "pivotTable.description"
  | "pivotTable.source"
  | "pivotTable.sourceUnavailable"
  | "pivotTable.destination"
  | "pivotTable.newWorksheet"
  | "pivotTable.existingWorksheet"
  | "pivotTable.worksheet"
  | "pivotTable.location"
  | "pivotTable.create"
  | "pivotTable.cancel"
  | "pivotTable.moveDialogLabel"
  | "pivotTable.moveTitle"
  | "pivotTable.moveDescription"
  | "pivotTable.movePivotTable"
  | "pivotTable.move"
  | "pivotTable.duplicateDialogLabel"
  | "pivotTable.duplicateTitle"
  | "pivotTable.duplicateDescription"
  | "pivotTable.duplicatePivotTable"
  | "pivotTable.duplicate"
  | "pivotTable.changeSourceDialogLabel"
  | "pivotTable.changeSourceTitle"
  | "pivotTable.changeSourceDescription"
  | "pivotTable.changeSource"
  | "pivotTable.sourceWorksheet"
  | "pivotTable.sourceRange"
  | "pivotTable.apply"
  | "pivotTable.noFields"
  | "pivotTable.fieldListTitle"
  | "pivotTable.gridSelectField"
  | "pivotTable.gridFieldMenuButton"
  | "pivotTable.gridFieldMenuTitle"
  | "pivotTable.availableFields"
  | "pivotTable.searchFields"
  | "pivotTable.toggleField"
  | "pivotTable.noMatchingFields"
  | "pivotTable.advancedOptions"
  | "pivotTable.refreshing"
  | "slicer.insert"
  | "slicer.insertFor"
  | "slicer.chooseField"
  | "slicer.items"
  | "slicer.memberLabelOne"
  | "slicer.memberLabelMany"
  | "slicer.allItems"
  | "slicer.filteredSummary"
  | "slicer.clearFilter"
  | "slicer.reportConnections"
  | "slicer.incompatible"
  | "slicer.unavailable"
  | "slicer.updating"
  | "slicer.updateFailed"
  | "timeline.insert"
  | "timeline.insertFor"
  | "timeline.chooseField"
  | "timeline.level"
  | "timeline.level.year"
  | "timeline.level.quarter"
  | "timeline.level.month"
  | "timeline.level.day"
  | "timeline.buckets"
  | "timeline.bucketLabelOne"
  | "timeline.bucketLabelMany"
  | "timeline.rangeHint"
  | "pivotChart.insert"
  | "pivotChart.editorTitle"
  | "pivotChart.field.filters"
  | "pivotChart.field.axis"
  | "pivotChart.field.legend"
  | "pivotChart.field.values"
  | "pivotChart.openField"
  | "pivotTable.grandTotals"
  | "pivotTable.grandTotals.rowsAndColumns"
  | "pivotTable.grandTotals.rowsOnly"
  | "pivotTable.grandTotals.columnsOnly"
  | "pivotTable.grandTotals.off"
  | "pivotTable.reportLayout"
  | "pivotTable.reportLayout.compact"
  | "pivotTable.reportLayout.outline"
  | "pivotTable.reportLayout.tabular"
  | "pivotTable.style"
  | "pivotTable.style.none"
  | "pivotTable.style.lightGreen"
  | "pivotTable.style.mediumGreen"
  | "pivotTable.style.showRowHeaders"
  | "pivotTable.style.showColumnHeaders"
  | "pivotTable.style.bandedRows"
  | "pivotTable.style.bandedColumns"
  | "pivotTable.itemLabels"
  | "pivotTable.itemLabels.repeat"
  | "pivotTable.itemLabels.doNotRepeat"
  | "pivotTable.expandMember"
  | "pivotTable.collapseMember"
  | "pivotTable.subtotalsFor"
  | "pivotTable.subtotal.none"
  | "pivotTable.subtotal.automatic"
  | "pivotTable.showItemsWithNoData"
  | "pivotTable.showItemsWithNoDataFor"
  | "pivotTable.dateGroupingFor"
  | "pivotTable.dateGrouping.none"
  | "pivotTable.dateGrouping.years"
  | "pivotTable.dateGrouping.quarters"
  | "pivotTable.dateGrouping.months"
  | "pivotTable.dateGrouping.days"
  | "pivotTable.dateGrouping.yearsQuarters"
  | "pivotTable.dateGrouping.yearsMonths"
  | "pivotTable.dateGrouping.quartersMonths"
  | "pivotTable.dateGrouping.yearsQuartersMonths"
  | "pivotTable.dateGrouping.yearsMonthsDays"
  | "pivotTable.dateGrouping.yearsQuartersMonthsDays"
  | "pivotTable.numericGroupingFor"
  | "pivotTable.numericGrouping.open"
  | "pivotTable.numericGrouping.active"
  | "pivotTable.numericGroupingTitle"
  | "pivotTable.numericGroupingDescription"
  | "pivotTable.numericGrouping.start"
  | "pivotTable.numericGrouping.end"
  | "pivotTable.numericGrouping.step"
  | "pivotTable.numericGrouping.clear"
  | "pivotTable.manualGroupingFor"
  | "pivotTable.manualGrouping.summary.one"
  | "pivotTable.manualGrouping.summary.many"
  | "pivotTable.manualGroupingTitle"
  | "pivotTable.manualGroupingDescription"
  | "pivotTable.manualGrouping.fieldName"
  | "pivotTable.manualGrouping.groupName"
  | "pivotTable.manualGrouping.members"
  | "pivotTable.area.filters"
  | "pivotTable.area.columns"
  | "pivotTable.area.rows"
  | "pivotTable.area.values"
  | "pivotTable.addTo"
  | "pivotTable.addAnotherValue"
  | "pivotTable.addField"
  | "pivotTable.dragField"
  | "pivotTable.configureField"
  | "pivotTable.fieldActions"
  | "pivotTable.dropInArea"
  | "pivotTable.dropNotAllowed"
  | "pivotTable.moveTo"
  | "pivotTable.moveField"
  | "pivotTable.remove"
  | "pivotTable.removeField"
  | "pivotTable.moveUp"
  | "pivotTable.moveDown"
  | "pivotTable.moveFieldUp"
  | "pivotTable.moveFieldDown"
  | "pivotTable.summarizeField"
  | "pivotTable.valueFieldSettings"
  | "pivotTable.valueFieldSettingsFor"
  | "pivotTable.valueFieldSettingsDescription"
  | "pivotTable.customName"
  | "pivotTable.showValuesAs"
  | "pivotTable.showValuesAs.normal"
  | "pivotTable.showValuesAs.percentOfGrandTotal"
  | "pivotTable.showValuesAs.percentOfRowTotal"
  | "pivotTable.showValuesAs.percentOfColumnTotal"
  | "pivotTable.showValuesAs.percentOfParentRowTotal"
  | "pivotTable.showValuesAs.percentOfParentColumnTotal"
  | "pivotTable.showValuesAs.differenceFrom"
  | "pivotTable.showValuesAs.percentDifferenceFrom"
  | "pivotTable.showValuesAs.runningTotal"
  | "pivotTable.showValuesAs.percentRunningTotal"
  | "pivotTable.showValuesAs.rankSmallestToLargest"
  | "pivotTable.showValuesAs.rankLargestToSmallest"
  | "pivotTable.baseField"
  | "pivotTable.baseItem"
  | "pivotTable.baseItem.previous"
  | "pivotTable.baseItem.next"
  | "pivotTable.baseItem.blank"
  | "pivotTable.save"
  | "pivotTable.aggregation.sum"
  | "pivotTable.aggregation.count"
  | "pivotTable.aggregation.countNumbers"
  | "pivotTable.aggregation.average"
  | "pivotTable.aggregation.min"
  | "pivotTable.aggregation.max"
  | "pivotTable.sortField"
  | "pivotTable.sort.none"
  | "pivotTable.sort.labelAscending"
  | "pivotTable.sort.labelDescending"
  | "pivotTable.sort.valueAscending"
  | "pivotTable.sort.valueDescending"
  | "pivotTable.sort"
  | "pivotTable.sortBy"
  | "pivotTable.sortAscending"
  | "pivotTable.sortDescending"
  | "pivotTable.filter"
  | "pivotTable.filterByLabel"
  | "pivotTable.filterByValue"
  | "pivotTable.filterChooseOne"
  | "pivotTable.labelFilters"
  | "pivotTable.clearLabelFilter"
  | "pivotTable.valueFilters"
  | "pivotTable.top10Filter"
  | "pivotTable.clearFieldFilter"
  | "pivotTable.filterField"
  | "pivotTable.filterTitle"
  | "pivotTable.filterSearch"
  | "pivotTable.filterSearchPlaceholder"
  | "pivotTable.filterSelectAll"
  | "pivotTable.filterBlank"
  | "pivotTable.filterEmptyString"
  | "pivotTable.filterNoMatches"
  | "pivotTable.filterSelected"
  | "pivotTable.filterClear"
  | "pivotTable.filterCancel"
  | "pivotTable.filterApply"
  | "pivotTable.labelFilterField"
  | "pivotTable.labelFilterTitle"
  | "pivotTable.labelFilterDescription"
  | "pivotTable.labelFilterOperator"
  | "pivotTable.labelFilterValue"
  | "pivotTable.labelFilter.equals"
  | "pivotTable.labelFilter.notEquals"
  | "pivotTable.labelFilter.beginsWith"
  | "pivotTable.labelFilter.endsWith"
  | "pivotTable.labelFilter.contains"
  | "pivotTable.labelFilter.doesNotContain"
  | "pivotTable.activeFilterConditions"
  | "pivotTable.labelFilterActiveSummary"
  | "pivotTable.valueFilterTitle"
  | "pivotTable.valueFilterDescription"
  | "pivotTable.valueFilterMeasure"
  | "pivotTable.valueFilterOperator"
  | "pivotTable.valueFilterValue"
  | "pivotTable.valueFilterMinimum"
  | "pivotTable.valueFilterMaximum"
  | "pivotTable.valueFilter.equals"
  | "pivotTable.valueFilter.notEquals"
  | "pivotTable.valueFilter.greaterThan"
  | "pivotTable.valueFilter.greaterThanOrEqual"
  | "pivotTable.valueFilter.lessThan"
  | "pivotTable.valueFilter.lessThanOrEqual"
  | "pivotTable.valueFilter.between"
  | "pivotTable.valueFilter.notBetween"
  | "pivotTable.valueFilterActiveSummary"
  | "pivotTable.valueFilterRangeActiveSummary"
  | "pivotTable.rankFilterTitle"
  | "pivotTable.rankFilterDescription"
  | "pivotTable.rankFilterShow"
  | "pivotTable.rankFilterDirection"
  | "pivotTable.rankFilterCount"
  | "pivotTable.rankFilterItems"
  | "pivotTable.rankFilterBy"
  | "pivotTable.rankFilterMeasure"
  | "pivotTable.rankFilter.top"
  | "pivotTable.rankFilter.bottom"
  | "pivotTable.rankFilterSummary"
  | "pivotTable.rankFilterActiveSummary"
  | "pivotTable.commands"
  | "pivotTable.refresh"
  | "pivotTable.refreshAll"
  | "pivotTable.refreshAutomatically"
  | "pivotTable.delete"
  | "pivotTable.deleteConfirm"
  | "pivotTable.error.editing"
  | "pivotTable.error.invalidSelection"
  | "pivotTable.error.emptySource"
  | "pivotTable.error.invalidSource"
  | "pivotTable.error.invalidDestination"
  | "pivotTable.error.creationFailed"
  | "pivotTable.error.minimumMeasure"
  | "pivotTable.error.duplicatePlacement"
  | "pivotTable.error.invalidCaption"
  | "pivotTable.error.duplicateCaption"
  | "pivotTable.error.invalidNumberFormat"
  | "pivotTable.error.invalidLabelFilter"
  | "pivotTable.error.invalidValueFilter"
  | "pivotTable.error.invalidRankFilter"
  | "pivotTable.error.invalidSubtotal"
  | "pivotTable.error.invalidDateGrouping"
  | "pivotTable.error.invalidNumericGrouping"
  | "pivotTable.error.invalidManualGrouping"
  | "pivotTable.error.refreshFailed"
  | "pivotTable.error.moveFailed"
  | "pivotTable.error.duplicateFailed"
  | "pivotTable.error.invalidChangeSource"
  | "pivotTable.error.changeSourceFailed"
  | "pivotTable.error.missingPivotTable"
  | "pivotTable.error.deleteFailed"
  | "pivotTable.error.fieldUpdateFailed"
  | "toolbar.undo"
  | "toolbar.redo"
  | "toolbar.copy"
  | "toolbar.cut"
  | "toolbar.formatPainter"
  | "toolbar.paste"
  | "toolbar.pasteUnavailableWhileEditing"
  | "toolbar.pasteSpecial"
  | "toolbar.pasteSpecialUnavailableWhileEditing"
  | "toolbar.pasteSpecialRequiresCopiedSelection"
  | "toolbar.pasteSpecialOptions"
  | "toolbar.pasteSpecial.values"
  | "toolbar.pasteSpecial.formats"
  | "toolbar.pasteSpecial.formulas"
  | "toolbar.pasteSpecial.validation"
  | "toolbar.pasteSpecial.columnWidths"
  | "pasteSpecial.title"
  | "pasteSpecial.rangeSummary"
  | "pasteSpecial.pasteType"
  | "pasteSpecial.operation"
  | "pasteSpecial.operation.none"
  | "pasteSpecial.operation.add"
  | "pasteSpecial.operation.subtract"
  | "pasteSpecial.operation.multiply"
  | "pasteSpecial.operation.divide"
  | "pasteSpecial.skipBlanks"
  | "pasteSpecial.transpose"
  | "pasteSpecial.moreOptions"
  | "pasteSpecial.cancel"
  | "pasteSpecial.apply"
  | "textToColumns.title"
  | "textToColumns.description"
  | "textToColumns.splitOptions"
  | "textToColumns.delimiter"
  | "textToColumns.delimiter.comma"
  | "textToColumns.delimiter.tab"
  | "textToColumns.delimiter.semicolon"
  | "textToColumns.delimiter.space"
  | "textToColumns.delimiter.custom"
  | "textToColumns.customDelimiter"
  | "textToColumns.quote"
  | "textToColumns.quote.double"
  | "textToColumns.quote.single"
  | "textToColumns.quote.none"
  | "textToColumns.destination"
  | "textToColumns.worksheet"
  | "textToColumns.startingCell"
  | "textToColumns.outputRange"
  | "textToColumns.outputUnavailable"
  | "textToColumns.preview"
  | "textToColumns.previewSummary"
  | "textToColumns.previewColumn"
  | "textToColumns.previewUnavailable"
  | "textToColumns.previewTruncated"
  | "textToColumns.overwriteConfirmation"
  | "textToColumns.cancel"
  | "textToColumns.apply"
  | "textToColumns.error.editing"
  | "textToColumns.error.invalidSelection"
  | "textToColumns.error.multipleColumns"
  | "textToColumns.error.sourceTooLarge"
  | "textToColumns.error.emptySource"
  | "textToColumns.error.invalidDelimiter"
  | "textToColumns.error.delimiterMatchesQuote"
  | "textToColumns.error.unterminatedQuote"
  | "textToColumns.error.invalidDestination"
  | "textToColumns.error.destinationTooLarge"
  | "textToColumns.error.mergedCells"
  | "textToColumns.error.spillChildDestination"
  | "textToColumns.error.overwriteRequired"
  | "textToColumns.error.writeRejected"
  | "toolbar.delimitedText"
  | "toolbar.delimitedTextOptions"
  | "toolbar.importDelimitedText"
  | "toolbar.importDelimitedTextError"
  | "toolbar.importDelimitedTextInvalid"
  | "toolbar.exportCsv"
  | "toolbar.exportTsv"
  | "toolbar.find"
  | "toolbar.insertChart"
  | "toolbar.insertPivotTable"
  | "formulaSuggestions.autoSum"
  | "formulaSuggestions.average"
  | "formulaSuggestions.count"
  | "formulaSuggestions.min"
  | "formulaSuggestions.max"
  | "formulaSuggestions.options"
  | "fill.down"
  | "fill.up"
  | "fill.left"
  | "fill.right"
  | "fill.series"
  | "fill.seriesDialogLabel"
  | "fill.seriesDescription"
  | "fill.selection"
  | "fill.direction"
  | "fill.seriesType"
  | "fill.seriesType.number"
  | "fill.seriesType.date"
  | "fill.seriesType.weekday"
  | "fill.seriesType.month"
  | "fill.seriesType.textNumber"
  | "fill.step"
  | "fill.stopValue"
  | "fill.stopValueOptional"
  | "fill.invalidStep"
  | "fill.cancel"
  | "fill.apply"
  | "cellShift.insertCells"
  | "cellShift.deleteCells"
  | "cellShift.insertTitle"
  | "cellShift.deleteTitle"
  | "cellShift.chooseShift"
  | "cellShift.shiftDown"
  | "cellShift.shiftRight"
  | "cellShift.shiftUp"
  | "cellShift.shiftLeft"
  | "cellShift.entireRow"
  | "cellShift.entireColumn"
  | "cellShift.insertDown"
  | "cellShift.insertRight"
  | "cellShift.deleteUp"
  | "cellShift.deleteLeft"
  | "cellShift.cancel"
  | "cellShift.insert"
  | "cellShift.delete"
  | "toolbar.moreTools"
  | "toolbar.main"
  | "toolbar.group.historyClipboard"
  | "toolbar.group.numberFont"
  | "toolbar.group.textStyle"
  | "toolbar.group.alignment"
  | "toolbar.group.dataInsert"
  | "toolbar.currencyFormat"
  | "toolbar.percentFormat"
  | "toolbar.decreaseDecimalPlaces"
  | "toolbar.increaseDecimalPlaces"
  | "toolbar.numberFormat"
  | "toolbar.numberFormatCurrent"
  | "toolbar.numberFormatOptions"
  | "toolbar.displayFormat.automatic"
  | "toolbar.displayFormat.plainText"
  | "toolbar.displayFormat.number"
  | "toolbar.displayFormat.percent"
  | "toolbar.displayFormat.scientific"
  | "toolbar.displayFormat.currency"
  | "toolbar.displayFormat.currencyRounded"
  | "toolbar.displayFormat.date"
  | "toolbar.displayFormat.time"
  | "toolbar.displayFormat.dateTime"
  | "toolbar.displayFormat.duration"
  | "toolbar.displayFormat.custom"
  | "toolbar.displayFormat.customFormat"
  | "toolbar.displayFormat.typePattern"
  | "toolbar.customFormat.dialogLabel"
  | "toolbar.customFormat.title"
  | "toolbar.customFormat.close"
  | "toolbar.customFormat.description"
  | "toolbar.customFormat.formatPattern"
  | "toolbar.customFormat.examples"
  | "toolbar.customFormat.preview"
  | "toolbar.customFormat.usingSample"
  | "toolbar.customFormat.usingCell"
  | "toolbar.customFormat.cancel"
  | "toolbar.customFormat.apply"
  | "toolbar.fontFamily.label"
  | "toolbar.fontFamily.current"
  | "toolbar.fontFamily.options"
  | "toolbar.fontFamily.option"
  | "toolbar.fontFamily.default"
  | "toolbar.fontFamily.custom"
  | "toolbar.fontSize.label"
  | "toolbar.fontSize.decrease"
  | "toolbar.fontSize.increase"
  | "toolbar.bold"
  | "toolbar.italic"
  | "toolbar.underline"
  | "toolbar.strikethrough"
  | "toolbar.alignLeft"
  | "toolbar.alignment"
  | "toolbar.alignCenter"
  | "toolbar.alignRight"
  | "toolbar.alignTop"
  | "toolbar.alignMiddle"
  | "toolbar.alignBottom"
  | "toolbar.textWrapping.label"
  | "toolbar.textWrapping.options"
  | "toolbar.textWrapping.overflow"
  | "toolbar.textWrapping.wrap"
  | "toolbar.textWrapping.clip"
  | "toolbar.borders.label"
  | "toolbar.borders.options"
  | "toolbar.borders.color"
  | "toolbar.borders.thickness"
  | "toolbar.borders.thicknessOptions"
  | "toolbar.border.all"
  | "toolbar.border.inner"
  | "toolbar.border.horizontal"
  | "toolbar.border.vertical"
  | "toolbar.border.outer"
  | "toolbar.border.left"
  | "toolbar.border.top"
  | "toolbar.border.bottom"
  | "toolbar.border.right"
  | "toolbar.border.none"
  | "toolbar.borderStroke.thin"
  | "toolbar.borderStroke.medium"
  | "toolbar.borderStroke.thick"
  | "toolbar.borderStroke.dotted"
  | "toolbar.borderStroke.dashed"
  | "toolbar.borderStroke.double"
  | "toolbar.merge.all"
  | "toolbar.merge.horizontal"
  | "toolbar.merge.vertical"
  | "toolbar.merge.splitSelection"
  | "toolbar.merge.singleRangeUnavailable"
  | "toolbar.merge.selectedCells"
  | "toolbar.merge.allUnavailable"
  | "toolbar.merge.editingUnavailable"
  | "toolbar.merge.optionsSingleRangeUnavailable"
  | "toolbar.merge.options"
  | "toolbar.merge.noOptions"
  | "toolbar.freezePanesOptions"
  | "toolbar.freezePanes"
  | "toolbar.freezeTopRow"
  | "toolbar.freezeFirstColumn"
  | "toolbar.unfreezePanes"
  | "toolbar.gridlines"
  | "toolbar.textColor"
  | "toolbar.textColorOptions"
  | "toolbar.useTextColor"
  | "toolbar.textColorMoreColors"
  | "toolbar.backgroundColor"
  | "toolbar.backgroundColorOptions"
  | "toolbar.useBackgroundColor"
  | "toolbar.backgroundColorMoreColors"
  | "toolbar.conditionalFormatting"
  | "toolbar.customColors"
  | "toolbar.moreColors"
  | "toolbar.reset"
  | "toolbar.clearContent"
  | "toolbar.clearFormatting"
  | "toolbar.clearAll"
  | "toolbar.clearOptions"
  | "toolbar.filterUnavailableWhileEditing"
  | "toolbar.createTable"
  | "toolbar.tableLabel"
  | "toolbar.tableName"
  | "toolbar.renameTable"
  | "toolbar.invalidTableName"
  | "toolbar.convertTableToRange"
  | "toolbar.sortTable"
  | "toolbar.sortTable.dialogLabel"
  | "toolbar.sortTable.title"
  | "toolbar.sortTable.addLevel"
  | "toolbar.sortTable.deleteLevel"
  | "toolbar.sortTable.sortBy"
  | "toolbar.sortTable.thenBy"
  | "toolbar.sortTable.order"
  | "toolbar.sortTable.ascending"
  | "toolbar.sortTable.descending"
  | "toolbar.sortTable.ok"
  | "toolbar.sortTable.cancel"
  | "toolbar.removeDuplicates"
  | "toolbar.removeDuplicates.dialogLabel"
  | "toolbar.removeDuplicates.title"
  | "toolbar.removeDuplicates.columns"
  | "toolbar.removeDuplicates.selectAll"
  | "toolbar.removeDuplicates.unselectAll"
  | "toolbar.removeDuplicates.ok"
  | "toolbar.removeDuplicates.cancel"
  | "removeDuplicates.description"
  | "removeDuplicates.hasHeaders"
  | "removeDuplicates.columnFallback"
  | "removeDuplicates.error.editing"
  | "removeDuplicates.error.invalidSelection"
  | "removeDuplicates.error.sourceTooLarge"
  | "removeDuplicates.error.noDataRows"
  | "removeDuplicates.error.noColumns"
  | "removeDuplicates.error.structuredRange"
  | "trimWhitespace.title"
  | "toolbar.tableStyleOptions"
  | "toolbar.tableHeaderRow"
  | "toolbar.tableTotalRow"
  | "toolbar.tableBandedRows"
  | "toolbar.tableBandedColumns"
  | "toolbar.tableFirstColumn"
  | "toolbar.tableLastColumn"
  | "toolbar.tableFilterButton"
  | "toolbar.tableTotalFunction"
  | "toolbar.tableTotalFunction.none"
  | "toolbar.tableTotalFunction.sum"
  | "toolbar.tableTotalFunction.average"
  | "toolbar.tableTotalFunction.count"
  | "toolbar.tableTotalFunction.countNums"
  | "toolbar.tableTotalFunction.min"
  | "toolbar.tableTotalFunction.max"
  | "toolbar.tableTotalFunction.stdDev"
  | "toolbar.tableTotalFunction.var"
  | "toolbar.settings"
  | "chartEditor.title"
  | "chartEditor.setup"
  | "chartEditor.customize"
  | "chartEditor.close"
  | "chartEditor.chartTitle"
  | "chartEditor.chartType"
  | "chartEditor.chartType.column"
  | "chartEditor.chartType.bar"
  | "chartEditor.chartType.line"
  | "chartEditor.chartType.area"
  | "chartEditor.chartType.pie"
  | "chartEditor.chartType.doughnut"
  | "chartEditor.chartType.scatter"
  | "chartEditor.dataRange"
  | "chartEditor.dataSource"
  | "chartEditor.pivotDataManaged"
  | "chartEditor.convertPivotChart"
  | "chartEditor.source.range"
  | "chartEditor.source.table"
  | "chartEditor.source.namedRange"
  | "chartEditor.source.pivotTable"
  | "chartEditor.table"
  | "chartEditor.tableColumns"
  | "chartEditor.includeTotals"
  | "chartEditor.namedRange"
  | "chartEditor.pivotTable"
  | "chartEditor.invalidDataRange"
  | "chartEditor.sourceOrientation"
  | "chartEditor.orientation.columns"
  | "chartEditor.orientation.rows"
  | "chartEditor.orientation.columnsShort"
  | "chartEditor.orientation.rowsShort"
  | "chartEditor.legend"
  | "chartEditor.series"
  | "chartEditor.addSeries"
  | "chartEditor.newSeriesName"
  | "chartEditor.seriesNameLabel"
  | "chartEditor.seriesValues"
  | "chartEditor.seriesXValues"
  | "chartEditor.bubbleSizes"
  | "chartEditor.seriesType"
  | "chartEditor.inheritChartType"
  | "chartEditor.axisGroup"
  | "chartEditor.primaryAxis"
  | "chartEditor.secondaryAxis"
  | "chartEditor.optionalRange"
  | "chartEditor.invalidSeriesValues"
  | "chartEditor.moveSeriesUp"
  | "chartEditor.moveSeriesDown"
  | "chartEditor.removeSeries"
  | "chartEditor.expandSeries"
  | "chartEditor.collapseSeries"
  | "chartEditor.xAxisLabels"
  | "chartEditor.automaticCategories"
  | "chartEditor.invalidCategoryRange"
  | "chartEditor.useAutomaticCategories"
  | "chartEditor.pickSourceRange"
  | "chartEditor.pickSourceHint"
  | "chartEditor.pickCategoryRange"
  | "chartEditor.pickSeriesValues"
  | "chartEditor.pickSeriesXValues"
  | "chartEditor.pickBubbleSizes"
  | "chartEditor.pickSeriesNameCell"
  | "chartEditor.donePicking"
  | "chartEditor.cancelPicking"
  | "chartEditor.pickingHint"
  | "chartEditor.pendingSeriesHint"
  | "chartEditor.linkedNameCell"
  | "chartEditor.resetSeriesName"
  | "chartEditor.seriesStyle"
  | "chartEditor.resetSeriesStyle"
  | "chartEditor.fillColor"
  | "chartEditor.fillTransparency"
  | "chartEditor.lineColor"
  | "chartEditor.lineWidth"
  | "chartEditor.lineDash"
  | "chartEditor.lineTransparency"
  | "chartEditor.markerShape"
  | "chartEditor.markerSize"
  | "chartEditor.markerFillColor"
  | "chartEditor.markerLineColor"
  | "chartEditor.seriesFillColor"
  | "chartEditor.seriesLineColor"
  | "chartEditor.seriesMarkerFillColor"
  | "chartEditor.seriesMarkerLineColor"
  | "chartEditor.styleColorOptions"
  | "chartEditor.useStyleColor"
  | "chartEditor.styleColorMoreColors"
  | "chartEditor.lineDash.solid"
  | "chartEditor.lineDash.dash"
  | "chartEditor.lineDash.dot"
  | "chartEditor.lineDash.dashDot"
  | "chartEditor.lineDash.longDash"
  | "chartEditor.markerShape.automatic"
  | "chartEditor.markerShape.circle"
  | "chartEditor.markerShape.square"
  | "chartEditor.markerShape.diamond"
  | "chartEditor.markerShape.triangle"
  | "chartEditor.markerShape.dash"
  | "chartEditor.markerShape.dot"
  | "chartEditor.markerShape.plus"
  | "chartEditor.markerShape.x"
  | "chartEditor.markerShape.star"
  | "chartEditor.markerShape.none"
  | "chartEditor.rangeCountMismatch"
  | "chartEditor.options"
  | "chartEditor.showTitle"
  | "chartEditor.dataLabels"
  | "chartEditor.gridlines"
  | "chartEditor.categoryAxis"
  | "chartEditor.valueAxis"
  | "chartEditor.seriesColor"
  | "chartEditor.seriesColorOptions"
  | "chartEditor.useSeriesColor"
  | "chartEditor.seriesColorMoreColors"
  | "chartEditor.sliceColors"
  | "chartEditor.sliceColor"
  | "chartEditor.sliceColorOptions"
  | "chartEditor.useSliceColor"
  | "chartEditor.sliceColorMoreColors"
  | "chartEditor.legendAndLabels"
  | "chartEditor.legendPosition"
  | "chartEditor.position.right"
  | "chartEditor.position.left"
  | "chartEditor.position.top"
  | "chartEditor.position.bottom"
  | "chartEditor.position.topRight"
  | "chartEditor.overlay"
  | "chartEditor.labelContents"
  | "chartEditor.labelValue"
  | "chartEditor.labelCategory"
  | "chartEditor.labelSeries"
  | "chartEditor.labelPercentage"
  | "chartEditor.labelLegendKey"
  | "chartEditor.labelPosition"
  | "chartEditor.labelPosition.auto"
  | "chartEditor.labelPosition.bestFit"
  | "chartEditor.labelPosition.callout"
  | "chartEditor.labelPosition.center"
  | "chartEditor.labelPosition.insideBase"
  | "chartEditor.labelPosition.insideEnd"
  | "chartEditor.labelPosition.outsideEnd"
  | "chartEditor.labelSeparator"
  | "chartEditor.labelNumberFormat"
  | "chartEditor.axisOptions"
  | "chartEditor.axisMinimum"
  | "chartEditor.axisMaximum"
  | "chartEditor.axisMajorUnit"
  | "chartEditor.labelRotation"
  | "chartEditor.numberFormat"
  | "chartEditor.automatic"
  | "chartEditor.logarithmicScale"
  | "chartEditor.logarithmBase"
  | "chartEditor.axisCrossing"
  | "chartEditor.axisCrossing.auto"
  | "chartEditor.axisCrossing.minimum"
  | "chartEditor.axisCrossing.maximum"
  | "chartEditor.axisCrossing.zero"
  | "chartEditor.axisCrossing.custom"
  | "chartEditor.axisCrossingValue"
  | "chartEditor.secondaryCategoryAxis"
  | "chartEditor.categoriesReverseOrder"
  | "chartEditor.dataAndStyle"
  | "chartEditor.blankCells"
  | "chartEditor.blankCells.gap"
  | "chartEditor.blankCells.zero"
  | "chartEditor.blankCells.connect"
  | "chartEditor.includeHiddenRows"
  | "chartEditor.includeHiddenColumns"
  | "chartEditor.includeFilteredRows"
  | "chartEditor.palette"
  | "chartEditor.palette.default"
  | "chartEditor.palette.office"
  | "chartEditor.palette.earth"
  | "chartEditor.palette.spectrum"
  | "chartEditor.palette.custom"
  | "conditionalFormat.dialogLabel"
  | "conditionalFormat.title"
  | "conditionalFormat.close"
  | "conditionalFormat.rule"
  | "conditionalFormat.ruleFamily"
  | "conditionalFormat.applyToRange"
  | "conditionalFormat.applyScope"
  | "conditionalFormat.applyScopeSelection"
  | "conditionalFormat.applyScopePivotValues"
  | "conditionalFormat.invalidRange"
  | "conditionalFormat.invalidNumberOperand"
  | "conditionalFormat.invalidTextOperand"
  | "conditionalFormat.invalidDateOperand"
  | "conditionalFormat.invalidFormula"
  | "conditionalFormat.operator"
  | "conditionalFormat.greaterThan"
  | "conditionalFormat.greaterThanOrEqual"
  | "conditionalFormat.lessThan"
  | "conditionalFormat.lessThanOrEqual"
  | "conditionalFormat.equalTo"
  | "conditionalFormat.notEqualTo"
  | "conditionalFormat.between"
  | "conditionalFormat.notBetween"
  | "conditionalFormat.textContains"
  | "conditionalFormat.textDoesNotContain"
  | "conditionalFormat.textBeginsWith"
  | "conditionalFormat.textEndsWith"
  | "conditionalFormat.textEqualTo"
  | "conditionalFormat.blank"
  | "conditionalFormat.nonBlank"
  | "conditionalFormat.error"
  | "conditionalFormat.nonError"
  | "conditionalFormat.duplicateValues"
  | "conditionalFormat.uniqueValues"
  | "conditionalFormat.colorScale"
  | "conditionalFormat.dataBar"
  | "conditionalFormat.topRankedValues"
  | "conditionalFormat.bottomRankedValues"
  | "conditionalFormat.aboveAverage"
  | "conditionalFormat.belowAverage"
  | "conditionalFormat.atOrAboveAverage"
  | "conditionalFormat.atOrBelowAverage"
  | "conditionalFormat.customFormula"
  | "conditionalFormat.dateIs"
  | "conditionalFormat.dateBefore"
  | "conditionalFormat.dateOnOrBefore"
  | "conditionalFormat.dateAfter"
  | "conditionalFormat.dateOnOrAfter"
  | "conditionalFormat.today"
  | "conditionalFormat.yesterday"
  | "conditionalFormat.tomorrow"
  | "conditionalFormat.last7Days"
  | "conditionalFormat.lastWeek"
  | "conditionalFormat.thisWeek"
  | "conditionalFormat.nextWeek"
  | "conditionalFormat.lastMonth"
  | "conditionalFormat.thisMonth"
  | "conditionalFormat.nextMonth"
  | "conditionalFormat.numberRules"
  | "conditionalFormat.textRules"
  | "conditionalFormat.dateRules"
  | "conditionalFormat.specialRules"
  | "conditionalFormat.visualRules"
  | "conditionalFormat.blankRules"
  | "conditionalFormat.errorRules"
  | "conditionalFormat.duplicateRules"
  | "conditionalFormat.rankedRules"
  | "conditionalFormat.averageRules"
  | "conditionalFormat.rankedAverageRules"
  | "conditionalFormat.colorScaleRules"
  | "conditionalFormat.dataBarRules"
  | "conditionalFormat.formulaRules"
  | "conditionalFormat.threshold"
  | "conditionalFormat.threshold2"
  | "conditionalFormat.textValue"
  | "conditionalFormat.dateValue"
  | "conditionalFormat.formulaValue"
  | "conditionalFormat.rankedValue"
  | "conditionalFormat.rankMode"
  | "conditionalFormat.rankModeItems"
  | "conditionalFormat.rankModePercent"
  | "conditionalFormat.fillColor"
  | "conditionalFormat.textColor"
  | "conditionalFormat.formatToolbar"
  | "conditionalFormat.textStyle"
  | "conditionalFormat.bold"
  | "conditionalFormat.italic"
  | "conditionalFormat.underline"
  | "conditionalFormat.strikethrough"
  | "conditionalFormat.styleRequired"
  | "conditionalFormat.stopIfTrue"
  | "conditionalFormat.minColor"
  | "conditionalFormat.midColor"
  | "conditionalFormat.maxColor"
  | "conditionalFormat.barColor"
  | "conditionalFormat.negativeBarColor"
  | "conditionalFormat.axisColor"
  | "conditionalFormat.showValue"
  | "conditionalFormat.minValue"
  | "conditionalFormat.midValue"
  | "conditionalFormat.maxValue"
  | "conditionalFormat.minValueType"
  | "conditionalFormat.midValueType"
  | "conditionalFormat.maxValueType"
  | "conditionalFormat.stopAutomaticMin"
  | "conditionalFormat.stopAutomaticMid"
  | "conditionalFormat.stopAutomaticMax"
  | "conditionalFormat.stopNumber"
  | "conditionalFormat.stopPercent"
  | "conditionalFormat.stopPercentile"
  | "conditionalFormat.stopFormula"
  | "conditionalFormat.colorScaleStops"
  | "conditionalFormat.twoColorScale"
  | "conditionalFormat.threeColorScale"
  | "conditionalFormat.preview"
  | "conditionalFormat.cancel"
  | "conditionalFormat.apply"
  | "conditionalFormat.rules"
  | "conditionalFormat.ruleScope"
  | "conditionalFormat.ruleScopeSelection"
  | "conditionalFormat.ruleScopeWorksheet"
  | "conditionalFormat.newRule"
  | "conditionalFormat.createFirstRule"
  | "conditionalFormat.editRule"
  | "conditionalFormat.noRules"
  | "conditionalFormat.noRulesForSelection"
  | "conditionalFormat.addRule"
  | "conditionalFormat.saveRule"
  | "conditionalFormat.cancelEdit"
  | "conditionalFormat.ruleSummary"
  | "conditionalFormat.ruleSummary.greaterThan"
  | "conditionalFormat.ruleSummary.greaterThanOrEqual"
  | "conditionalFormat.ruleSummary.lessThan"
  | "conditionalFormat.ruleSummary.lessThanOrEqual"
  | "conditionalFormat.ruleSummary.equalTo"
  | "conditionalFormat.ruleSummary.notEqualTo"
  | "conditionalFormat.ruleSummary.between"
  | "conditionalFormat.ruleSummary.notBetween"
  | "conditionalFormat.ruleSummary.textContains"
  | "conditionalFormat.ruleSummary.textDoesNotContain"
  | "conditionalFormat.ruleSummary.textBeginsWith"
  | "conditionalFormat.ruleSummary.textEndsWith"
  | "conditionalFormat.ruleSummary.textEqualTo"
  | "conditionalFormat.ruleSummary.blank"
  | "conditionalFormat.ruleSummary.nonBlank"
  | "conditionalFormat.ruleSummary.error"
  | "conditionalFormat.ruleSummary.nonError"
  | "conditionalFormat.ruleSummary.duplicateValues"
  | "conditionalFormat.ruleSummary.uniqueValues"
  | "conditionalFormat.ruleSummary.colorScale"
  | "conditionalFormat.ruleSummary.dataBar"
  | "conditionalFormat.ruleSummary.topRankedCount"
  | "conditionalFormat.ruleSummary.bottomRankedCount"
  | "conditionalFormat.ruleSummary.topRankedPercent"
  | "conditionalFormat.ruleSummary.bottomRankedPercent"
  | "conditionalFormat.ruleSummary.aboveAverage"
  | "conditionalFormat.ruleSummary.belowAverage"
  | "conditionalFormat.ruleSummary.atOrAboveAverage"
  | "conditionalFormat.ruleSummary.atOrBelowAverage"
  | "conditionalFormat.ruleSummary.customFormula"
  | "conditionalFormat.ruleSummary.dateIs"
  | "conditionalFormat.ruleSummary.dateBefore"
  | "conditionalFormat.ruleSummary.dateOnOrBefore"
  | "conditionalFormat.ruleSummary.dateAfter"
  | "conditionalFormat.ruleSummary.dateOnOrAfter"
  | "conditionalFormat.ruleSummary.today"
  | "conditionalFormat.ruleSummary.yesterday"
  | "conditionalFormat.ruleSummary.tomorrow"
  | "conditionalFormat.ruleSummary.last7Days"
  | "conditionalFormat.ruleSummary.lastWeek"
  | "conditionalFormat.ruleSummary.thisWeek"
  | "conditionalFormat.ruleSummary.nextWeek"
  | "conditionalFormat.ruleSummary.lastMonth"
  | "conditionalFormat.ruleSummary.thisMonth"
  | "conditionalFormat.ruleSummary.nextMonth"
  | "conditionalFormat.rangeLabel"
  | "conditionalFormat.pivotScopeRuleLabel"
  | "conditionalFormat.editRuleAction"
  | "conditionalFormat.duplicateRuleAction"
  | "conditionalFormat.deleteRuleAction"
  | "conditionalFormat.moveRuleUpAction"
  | "conditionalFormat.moveRuleDownAction"
  | "conditionalFormat.ruleActions"
  | "conditionalFormat.clearSelectedRules"
  | "conditionalFormat.clearAllRules"
  | "conditionalFormat.clearAllRulesConfirm"
  | "sheet.add"
  | "sheet.deleteConfirm"
  | "sheet.allSheets"
  | "sheet.tabs"
  | "sheet.actions"
  | "sheet.rename"
  | "sheet.duplicate"
  | "sheet.tabColor"
  | "sheet.tabColorTitle"
  | "sheet.tabColorDescription"
  | "sheet.tabColorPalette"
  | "sheet.tabColorNone"
  | "sheet.tabColorCustom"
  | "sheet.tabColorSwatch"
  | "sheet.tabColorApply"
  | "sheet.tabColorFailed"
  | "sheet.hide"
  | "sheet.unhide"
  | "sheet.unhideMenu"
  | "sheet.unhideTitle"
  | "sheet.unhideDescription"
  | "sheet.unhideSelection"
  | "sheet.unhideFailed"
  | "sheet.moveOrCopy"
  | "sheet.moveLeft"
  | "sheet.moveRight"
  | "sheet.moveCopyTitle"
  | "sheet.moveCopyDescription"
  | "sheet.moveCopyPosition"
  | "sheet.moveCopyBefore"
  | "sheet.moveCopyEnd"
  | "sheet.createCopy"
  | "sheet.moveCopyFailed"
  | "sheet.move"
  | "sheet.copy"
  | "sheet.delete"
  | "sheet.deleteTitle"
  | "sheet.deleteDescription"
  | "sheet.cancel"
  | "sheet.scrollLeft"
  | "sheet.scrollRight"
  | "sheet.keyboardHint"
  | "status.ready"
  | "status.edit"
  | "status.selectionTooLarge"
  | "status.countNonBlank"
  | "status.countNumbers"
  | "status.average"
  | "status.sum"
  | "status.minimum"
  | "status.maximum"
  | "status.calculationPicker"
  | "status.primaryCalculation"
  | "status.shownSummaries"
  | "status.zoomControls"
  | "status.zoomIn"
  | "status.zoomOut"
  | "status.zoomSlider"
  | "status.resetZoom"
  | "autocomplete.function"
  | "autocomplete.name"
  | "autocomplete.table"
  | "autocomplete.column"
  | "autocomplete.reference"
  | "autocomplete.suggestions"
  | "signature.options"
  | "signature.option.ignoreHiddenRows"
  | "contextMenu.cellActions"
  | "contextMenu.rowActions"
  | "contextMenu.columnActions"
  | "contextMenu.clearContent"
  | "contextMenu.clearFormatting"
  | "contextMenu.clearAll"
  | "contextMenu.insertCopiedCells"
  | "contextMenu.insertCutCells"
  | "contextMenu.createFilter"
  | "contextMenu.groupPivotItems"
  | "contextMenu.showPivotDetails"
  | "contextMenu.selectPivotTable"
  | "contextMenu.selectPivotTableOptions"
  | "contextMenu.selectEntirePivotTable"
  | "contextMenu.selectPivotTableLabels"
  | "contextMenu.selectPivotTableValues"
  | "contextMenu.filterByCellValue"
  | "contextMenu.clearFilter"
  | "contextMenu.ungroupPivotItems"
  | "contextMenu.hideRows"
  | "contextMenu.groupRows"
  | "contextMenu.ungroupRows"
  | "contextMenu.showHiddenRows"
  | "contextMenu.insertRowsAbove"
  | "contextMenu.insertRowsBelow"
  | "contextMenu.deleteRows"
  | "contextMenu.table"
  | "contextMenu.tableOptions"
  | "contextMenu.hideColumns"
  | "contextMenu.groupColumns"
  | "contextMenu.ungroupColumns"
  | "contextMenu.showHiddenColumns"
  | "contextMenu.insertColumnsLeft"
  | "contextMenu.insertColumnsRight"
  | "contextMenu.deleteColumns"
  | "outline.collapseRows"
  | "outline.expandRows"
  | "outline.collapseColumns"
  | "outline.expandColumns"
  | "outline.showRowLevel"
  | "outline.showColumnLevel"
  | "filterMenu.options"
  | "filterMenu.optionsForColumn"
  | "filterMenu.columnButton"
  | "filterMenu.blanks"
  | "filterMenu.noValues"
  | "filterMenu.searchLabel"
  | "filterMenu.searchPlaceholder"
  | "filterMenu.sortAscending"
  | "filterMenu.sortDescending"
  | "filterMenu.sortSection"
  | "filterMenu.filterSection"
  | "filterMenu.byColor"
  | "filterMenu.cellColor"
  | "filterMenu.textColor"
  | "filterMenu.sortColorChoices"
  | "filterMenu.filterColorChoices"
  | "filterMenu.cellColorChoices"
  | "filterMenu.textColorChoices"
  | "filterMenu.sortByColorOption"
  | "filterMenu.filterByColorOption"
  | "filterMenu.chooseOne"
  | "filterMenu.valuePlaceholder"
  | "filterMenu.datePlaceholder"
  | "filterMenu.and"
  | "filterMenu.or"
  | "filterMenu.autoApply"
  | "filterMenu.applyFilter"
  | "filterMenu.clearFilter"
  | "filterMenu.selectAllCheckbox"
  | "filterMenu.equals"
  | "filterMenu.doesNotEqual"
  | "filterMenu.onDate"
  | "filterMenu.notOnDate"
  | "filterMenu.beforeDate"
  | "filterMenu.onOrBeforeDate"
  | "filterMenu.afterDate"
  | "filterMenu.onOrAfterDate"
  | "filterMenu.greaterThan"
  | "filterMenu.greaterThanOrEqual"
  | "filterMenu.lessThan"
  | "filterMenu.lessThanOrEqual"
  | "filterMenu.blank"
  | "filterMenu.nonBlank"
  | "filterMenu.beginsWith"
  | "filterMenu.doesNotBeginWith"
  | "filterMenu.endsWith"
  | "filterMenu.doesNotEndWith"
  | "filterMenu.contains"
  | "filterMenu.doesNotContain"
  | "filterMenu.operatorLabel"
  | "filterMenu.valueLabel"
  | "filterMenu.autoApplyLabel"
  | "filterMenu.selectAll"
  | "filterMenu.clearSelection"
  | "filterMenu.cancel"
  | "filterMenu.apply"
  | "filterMenu.selectionSummary"
  | "filterMenu.allValuesShown"
  | "filterMenu.filteredSelectionReady"
  | "filterMenu.noMatches"
  | "common.autoCurrent"
  | "common.none"
  | "common.space";

type UiMessageValues = Record<string, string | number>;

const UI_MESSAGES: Record<SupportedDisplayLanguage, Record<UiMessageKey, string>> = {
  en: {
    "language.auto": "Auto",
    "language.english": "English",
    "language.french": "French",
    "language.englishUnitedStates": "English (United States)",
    "language.frenchFrance": "French (France)",
    "settings.title": "Settings",
    "settings.dialogLabel": "Global settings",
    "settings.close": "Close",
    "settings.locale": "Locale",
    "settings.displayLanguage": "Display language",
    "settings.functionLanguage": "Function language",
    "settings.defaultCurrency": "Default currency",
    "settings.dateOrder": "Date order",
    "settings.decimalSeparator": "Decimal separator",
    "settings.thousandsSeparator": "Thousands separator",
    "settings.separatorDefaultsHint": "Leave separator fields empty to follow the locale defaults.",
    "settings.cancel": "Cancel",
    "settings.apply": "Apply",
    "goTo.dialogLabel": "Go To",
    "goTo.title": "Go To",
    "goTo.close": "Close",
    "goTo.referenceLabel": "Reference",
    "goTo.placeholder": "A1, Sheet2!B4, or Sales",
    "goTo.recent": "Recent",
    "goTo.namedRanges": "Named ranges",
    "goTo.special": "Special",
    "goTo.specialButton": "Special...",
    "goTo.specialDialogLabel": "Go To Special",
    "goTo.specialTitle": "Go To Special",
    "goTo.specialSelect": "Select",
    "goTo.specialOptions": "Options",
    "goTo.noSpecialOptions": "There are no options for this selection.",
    "goTo.currentRegion": "Current region",
    "goTo.lastCell": "Last cell",
    "goTo.blanks": "Blanks",
    "goTo.constants": "Constants",
    "goTo.formulas": "Formulas",
    "goTo.errors": "Errors",
    "goTo.comments": "Comments",
    "goTo.precedents": "Precedents",
    "goTo.dependents": "Dependents",
    "goTo.visibleCellsOnly": "Visible cells only",
    "goTo.objects": "Objects",
    "goTo.currentArray": "Current array",
    "goTo.conditionalFormats": "Conditional formats",
    "goTo.rowDifferences": "Row differences",
    "goTo.dataValidation": "Data validation",
    "goTo.columnDifferences": "Column differences",
    "goTo.valueType.numbers": "Numbers",
    "goTo.valueType.text": "Text",
    "goTo.valueType.logicals": "Logicals",
    "goTo.valueType.errors": "Errors",
    "goTo.ok": "OK",
    "goTo.cancel": "Cancel",
    "goTo.submit": "Go",
    "goTo.empty": "Enter a cell reference, range, or name.",
    "goTo.invalidReference": "That reference is not valid for this workbook.",
    "goTo.unknownName": "No matching reference or named range.",
    "goTo.unknownSheet": "No matching sheet.",
    "goTo.noCurrentRegion": "No current region around the active cell.",
    "goTo.noUsedCell": "This sheet has no used cells.",
    "goTo.noMatchingCells": "No matching cells found.",
    "namedRanges.dialogLabel": "Named Range Manager",
    "namedRanges.title": "Named Range Manager",
    "namedRanges.description": "Create reusable workbook and worksheet references.",
    "namedRanges.close": "Close named range manager",
    "namedRanges.definedNames": "Defined names",
    "namedRanges.select": "Select",
    "namedRanges.filter": "Filter names",
    "namedRanges.filter.all": "All names",
    "namedRanges.filter.errors": "Names with errors",
    "namedRanges.filter.noErrors": "Names without errors",
    "namedRanges.filter.worksheet": "Worksheet scope",
    "namedRanges.filter.workbook": "Workbook scope",
    "namedRanges.filter.defined": "Defined names",
    "namedRanges.filter.tables": "Table names",
    "namedRanges.new": "New name",
    "namedRanges.empty": "No named ranges yet.",
    "namedRanges.createTitle": "Create named range",
    "namedRanges.editTitle": "Edit named range",
    "namedRanges.name": "Name",
    "namedRanges.scope": "Scope",
    "namedRanges.scope.workbook": "Workbook",
    "namedRanges.scope.worksheet": "Worksheet",
    "namedRanges.reference": "Refers to",
    "namedRanges.value": "Value",
    "namedRanges.comment": "Comment",
    "namedRanges.pickReference": "Select reference from the sheet",
    "namedRanges.donePicking": "OK",
    "namedRanges.pickingHint": "Select a cell or range on any sheet, then choose OK.",
    "namedRanges.cancelPicking": "Cancel",
    "namedRanges.generatedHint": "This name is managed by a generated report and cannot be edited here.",
    "namedRanges.tableHint": "You can rename this table here; its range is managed from the table tools.",
    "namedRanges.delete": "Delete",
    "namedRanges.goTo": "Go to range",
    "namedRanges.cancel": "Close",
    "namedRanges.save": "Save",
    "namedRanges.error.duplicateName": "A name already exists in this scope.",
    "namedRanges.error.commentTooLong": "Comments can contain at most 255 characters.",
    "namedRanges.error.emptyName": "Enter a name.",
    "namedRanges.error.emptyReference": "Enter a cell or range reference.",
    "namedRanges.error.generatedRange": "Generated names cannot be changed here.",
    "namedRanges.error.invalidName": "Use a name that starts with a letter or underscore and is not a cell reference.",
    "namedRanges.error.invalidReference": "Enter a valid cell or range reference.",
    "namedRanges.error.notFound": "That named range no longer exists.",
    "namedRanges.error.scopeChangeNotAllowed": "Scope cannot be changed after a name is created.",
    "namedRanges.error.tableNameConflict": "That name is already used by a table.",
    "namedRanges.error.unknownSheet": "The referenced worksheet does not exist.",
    "hyperlink.insert": "Link",
    "hyperlink.createTitle": "Insert link",
    "hyperlink.editTitle": "Edit link",
    "hyperlink.open": "Open link",
    "hyperlink.remove": "Remove link",
    "hyperlink.targetType": "Link to",
    "hyperlink.target.url": "Web page",
    "hyperlink.target.email": "Email address",
    "hyperlink.target.sheet": "Worksheet",
    "hyperlink.target.range": "Cell range",
    "hyperlink.target.namedRange": "Named range",
    "hyperlink.displayText": "Text to display",
    "hyperlink.url": "URL",
    "hyperlink.address": "Email address",
    "hyperlink.sheet": "Worksheet",
    "hyperlink.reference": "Cell reference",
    "hyperlink.namedRange": "Named range",
    "hyperlink.tooltip": "Screen tip (optional)",
    "hyperlink.save": "Save",
    "hyperlink.cancel": "Cancel",
    "hyperlink.error.editing": "Finish editing the active cell first.",
    "hyperlink.error.invalidEmail": "Enter a valid email address.",
    "hyperlink.error.invalidReference": "Enter a valid cell or range reference.",
    "hyperlink.error.invalidUrl": "Enter a valid web address.",
    "hyperlink.error.missingTarget": "Choose a link target.",
    "hyperlink.error.noHyperlink": "This cell no longer contains a link.",
    "hyperlink.error.unknownName": "The named range does not exist.",
    "hyperlink.error.unknownSheet": "The referenced worksheet does not exist.",
    "hyperlink.error.unsafeProtocol": "Only HTTP, HTTPS, and email links can be opened.",
    "hyperlink.error.writeRejected": "The link could not be saved in this cell.",
    "find.dialogLabel": "Find",
    "find.replaceDialogLabel": "Replace",
    "find.title": "Find",
    "find.replaceTitle": "Replace",
    "find.close": "Close",
    "find.tabFind": "Find",
    "find.tabReplace": "Replace",
    "find.findWhat": "Find what",
    "find.replaceWith": "Replace with",
    "find.placeholder": "Text or number",
    "find.replacePlaceholder": "Replacement",
    "find.options": "Options",
    "find.showOptions": "Options >>",
    "find.hideOptions": "<< Options",
    "find.within": "Within",
    "find.sheet": "Sheet",
    "find.workbook": "Workbook",
    "find.search": "Search",
    "find.byRows": "By Rows",
    "find.byColumns": "By Columns",
    "find.lookIn": "Look in",
    "find.formulas": "Formulas",
    "find.values": "Values",
    "find.matchCase": "Match case",
    "find.matchEntireCell": "Match entire cell contents",
    "find.findNext": "Find Next",
    "find.findAll": "Find All",
    "find.replace": "Replace",
    "find.replaceAll": "Replace All",
    "find.empty": "Enter text to find.",
    "find.noMatch": "No cells found.",
    "find.dataValidation": "Replacement rejected by data validation.",
    "find.writeRejected": "Replacement could not be written.",
    "find.replacedCount": "{{count}} replacement(s) made",
    "find.resultCount": "{{count}} cell(s) found",
    "find.results": "Results",
    "commandFinder.title": "Command finder",
    "commandFinder.open": "Search commands",
    "commandFinder.placeholder": "Search menus and commands",
    "commandFinder.noResults": "No matching commands",
    "commandFinder.hintNavigate": "↑↓ Navigate",
    "commandFinder.hintOpen": "Enter to run",
    "commandFinder.closeConditionalFormatting": "Close conditional formatting",
    "commandFinder.category.edit": "Edit",
    "commandFinder.category.format": "Format",
    "commandFinder.category.data": "Data",
    "commandFinder.category.insert": "Insert",
    "commandFinder.category.view": "View",
    "commandFinder.category.tools": "Tools",
    "menu.menubar": "Application menus",
    "menu.file": "File",
    "menu.edit": "Edit",
    "menu.view": "View",
    "menu.insert": "Insert",
    "menu.format": "Format",
    "menu.data": "Data",
    "menu.download": "Download",
    "menu.pageSetup": "Page setup",
    "menu.findAndSelect": "Find and select",
    "menu.fill": "Fill",
    "menu.delete": "Delete",
    "menu.pasteSpecial": "Paste special",
    "menu.morePasteOptions": "More paste options…",
    "menu.viewMode": "View mode",
    "menu.show": "Show",
    "menu.freeze": "Freeze",
    "menu.split": "Split",
    "menu.zoom": "Zoom",
    "menu.cells": "Cells",
    "menu.rows": "Rows",
    "menu.columns": "Columns",
    "menu.functions": "Function",
    "menu.number": "Number",
    "menu.text": "Text",
    "menu.fontSize": "Font size",
    "menu.mergeCells": "Merge cells",
    "menu.dataCleanup": "Data cleanup",
    "view.formulaBar": "Formula bar",
    "view.formulas": "Show formulas",
    "view.headings": "Headings",
    "view.normal": "Normal",
    "view.pageLayout": "Page Layout",
    "view.pageBreakPreview": "Page Break Preview",
    "view.splitHorizontally": "Split horizontally",
    "view.splitVertically": "Split vertically",
    "view.removeSplit": "Remove split",
    "file.newWorkbook": "New workbook",
    "file.openWorkbook": "Open workbook",
    "file.saveCopy": "Save a Copy",
    "file.downloadXlsx": "Download as XLSX",
    "file.openError.invalidJson": "The file is not valid JSON.",
    "file.openError.invalidEnvelope": "The file is not an msheet workbook.",
    "file.openError.invalidDocument": "The workbook data is incomplete or invalid.",
    "file.openError.unsupportedVersion": "This workbook was created by a newer, unsupported version of msheet.",
    "file.openError.generic": "The file could not be read.",
    "file.xlsx.compatibilityWarningDetail": "{{name}} ({{count}} compatibility warning(s))",
    "file.xlsx.openError.emptyWorkbook": "The XLSX file does not contain a worksheet.",
    "file.xlsx.openError.fileTooLarge": "The XLSX file exceeds the supported safety limits.",
    "file.xlsx.openError.invalidFile": "The file is not a valid XLSX workbook.",
    "file.xlsx.openError.generic": "The XLSX workbook could not be read.",
    "print.command": "Print",
    "print.title": "Print settings",
    "print.dialogLabel": "Print preview",
    "print.close": "Close print preview",
    "print.print": "Print",
    "print.pages": "{{count}} page(s)",
    "print.pageOf": "Page {{page}} of {{count}}",
    "print.scope": "Print",
    "print.scope.selection": "Selected cells",
    "print.scope.activeSheet": "Active sheet",
    "print.scope.workbook": "Entire workbook",
    "print.orientation": "Orientation",
    "print.orientation.portrait": "Portrait",
    "print.orientation.landscape": "Landscape",
    "print.paperSize": "Paper size",
    "print.paper.letter": "Letter",
    "print.paper.legal": "Legal",
    "print.paper.tabloid": "Tabloid",
    "print.paper.a3": "A3",
    "print.paper.a4": "A4",
    "print.paper.a5": "A5",
    "print.paper.custom": "Custom",
    "print.widthMm": "Width (mm)",
    "print.heightMm": "Height (mm)",
    "print.margins": "Margins",
    "print.margins.normal": "Normal",
    "print.margins.narrow": "Narrow",
    "print.margins.wide": "Wide",
    "print.margins.custom": "Custom",
    "print.margin.top": "Top",
    "print.margin.right": "Right",
    "print.margin.bottom": "Bottom",
    "print.margin.left": "Left",
    "print.scaling": "Scale",
    "print.scaling.actual": "Actual size",
    "print.scaling.percentage": "Custom percentage",
    "print.scaling.fitWidth": "Fit to width",
    "print.scaling.fitHeight": "Fit to height",
    "print.scaling.fitPage": "Fit to page",
    "print.gridlines": "Print gridlines",
    "print.headings": "Print row and column headings",
    "print.activeSheetSettings": "Page setup applies to the active sheet.",
    "print.area": "Print area",
    "print.area.automatic": "Automatic (used cells)",
    "print.area.set": "Set print area",
    "print.area.clear": "Clear print area",
    "print.breaks": "Page breaks",
    "print.breaks.automatic": "Automatic breaks only",
    "print.breaks.insertRow": "Insert row break",
    "print.breaks.insertColumn": "Insert column break",
    "print.breaks.clear": "Clear page breaks",
    "print.breaks.beforeRow": "Before row {{value}}",
    "print.breaks.beforeColumn": "Before column {{value}}",
    "print.breaks.moveRowPosition": "Move row break before row",
    "print.breaks.moveColumnPosition": "Move column break before column number",
    "print.breaks.move": "Move",
    "print.breaks.remove": "Remove",
    "print.breaks.rowIndicator": "Manual row break",
    "print.breaks.columnIndicator": "Manual column break",
    "print.titles": "Repeating titles",
    "print.titles.none": "None",
    "print.titles.rows": "Rows",
    "print.titles.columns": "Columns",
    "print.titles.setRows": "Use selected rows",
    "print.titles.setColumns": "Use selected columns",
    "print.titles.clearRows": "Clear rows",
    "print.titles.clearColumns": "Clear columns",
    "print.titles.clear": "Clear repeating titles",
    "print.headerFooter": "Headers and footers",
    "print.headerFooter.header": "Header",
    "print.headerFooter.footer": "Footer",
    "print.headerFooter.left": "Left",
    "print.headerFooter.center": "Center",
    "print.headerFooter.right": "Right",
    "print.headerFooter.none": "None",
    "print.headerFooter.customText": "Custom text",
    "print.headerFooter.customTextLabel": "Custom {{location}} {{alignment}} text",
    "print.headerFooter.pageNumber": "Page number",
    "print.headerFooter.pageCount": "Page count",
    "print.headerFooter.workbookName": "Workbook name",
    "print.headerFooter.sheetName": "Sheet name",
    "print.headerFooter.date": "Date",
    "print.headerFooter.time": "Time",
    "print.headerFooter.clear": "Clear headers and footers",
    "print.headerFooter.clearAll": "Clear all",
    "print.warnings": "Print warnings",
    "print.warning.unsupportedObject": "{{name}} cannot be printed yet ({{kind}}). A warning placeholder appears in the preview.",
    "print.warning.clippedObject": "{{name}} crosses the printable boundary on {{sheet}} and is clipped.",
    "print.object.slicer": "slicer",
    "print.object.timeline": "timeline",
    "formulaBar.expand": "Expand formula bar",
    "formulaBar.collapse": "Collapse formula bar",
    "formulaBar.accept": "Accept edit",
    "formulaBar.cancel": "Cancel edit",
    "inspector.collapse": "Collapse inspector",
    "inspector.expand": "Expand inspector",
    "inspector.close": "Close inspector",
    "workbook.name": "Workbook name",
    "workbook.untitled": "Untitled spreadsheet",
    "workbook.rename": "Rename {{name}}",
    "workbook.saving": "Saving…",
    "workbook.savedLocally": "Saved locally",
    "workbook.saveError": "Save failed",
    "feedback.calculationFailed": "Calculation failed. Review the active panel for details.",
    "feedback.copied": "Selection copied",
    "feedback.cut": "Selection cut",
    "feedback.exported": "Exported {{detail}}",
    "feedback.imported": "Imported {{detail}}",
    "feedback.importFailed": "Import failed",
    "feedback.hyperlinkBlocked": "This link was blocked because its destination is unsafe.",
    "feedback.nativeOpened": "Opened {{detail}}",
    "feedback.nativeOpenFailed": "Could not open workbook: {{detail}}",
    "feedback.nativeSaved": "Saved a copy as {{detail}}",
    "feedback.pasted": "Selection pasted",
    "feedback.pasteFailed": "Paste rejected: {{detail}}",
    "feedback.saveFailed": "Changes could not be saved locally",
    "feedback.sheetAdded": "Worksheet added",
    "feedback.sheetCopied": "Copied {{detail}}",
    "feedback.sheetDeleted": "Deleted {{detail}}",
    "feedback.sheetHidden": "Hidden {{detail}}",
    "feedback.sheetMoved": "Moved {{detail}}",
    "feedback.sheetRenamed": "Renamed worksheet to {{detail}}",
    "feedback.sheetTabColorCleared": "Cleared the tab color for {{detail}}",
    "feedback.sheetTabColorSet": "Changed the tab color for {{detail}}",
    "feedback.sheetUnhidden": "Unhidden {{detail}}",
    "feedback.workbookCreated": "New workbook created",
    "feedback.xlsxExportFailed": "The XLSX copy could not be created",
    "feedback.xlsxOpened": "Opened {{detail}}",
    "feedback.xlsxOpenedWithWarnings": "Opened {{detail}}",
    "feedback.xlsxOpenFailed": "Could not open XLSX workbook: {{detail}}",
    "feedback.xlsxSaved": "Downloaded {{detail}}",
    "feedback.xlsxSavedWithWarnings": "Downloaded {{detail}}",
    "feedback.compatibilityDetails": "Compatibility details ({{count}})",
    "feedback.dismiss": "Dismiss notification",
    "createTable.dialogLabel": "Create Table",
    "createTable.title": "Create Table",
    "createTable.rangeQuestion": "Where is the data for your table?",
    "createTable.useCurrentSelection": "Use current selection",
    "createTable.hasHeaders": "My table has headers",
    "createTable.ok": "OK",
    "createTable.cancel": "Cancel",
    "createTable.empty": "Enter a table range.",
    "createTable.invalidReference": "Enter a valid range for this workbook.",
    "createTable.invalidTableRange": "That range cannot be used for a table.",
    "dataValidation.dialogLabel": "Data validation",
    "dataValidation.title": "Data validation",
    "dataValidation.appliesTo": "Applies to {{range}}",
    "dataValidation.source": "Source",
    "dataValidation.source.values": "Values",
    "dataValidation.source.range": "Range",
    "dataValidation.source.namedRange": "Named range",
    "dataValidation.source.checkbox": "Checkbox",
    "dataValidation.source.wholeNumber": "Whole number",
    "dataValidation.source.decimal": "Decimal",
    "dataValidation.source.date": "Date",
    "dataValidation.source.time": "Time",
    "dataValidation.source.textLength": "Text length",
    "dataValidation.source.customFormula": "Custom formula",
    "dataValidation.checkboxLabel": "Checkbox",
    "dataValidation.checkboxChecked": "Checked",
    "dataValidation.checkboxUnchecked": "Unchecked",
    "dataValidation.checkboxBlank": "Unchecked (blank value)",
    "dataValidation.checkboxInvalid": "Invalid checkbox value",
    "dataValidation.booleanError": "Enter TRUE or FALSE.",
    "dataValidation.booleanWarning": "This value is not TRUE or FALSE.",
    "dataValidation.wholeNumberError": "Enter a whole number that meets the validation rule.",
    "dataValidation.wholeNumberWarning": "This value is not a whole number allowed by the validation rule.",
    "dataValidation.decimalError": "Enter a number that meets the validation rule.",
    "dataValidation.decimalWarning": "This value is not allowed by the numeric validation rule.",
    "dataValidation.dateError": "Enter a date that meets the validation rule.",
    "dataValidation.dateWarning": "This value is not a date allowed by the validation rule.",
    "dataValidation.timeError": "Enter a time that meets the validation rule.",
    "dataValidation.timeWarning": "This value is not a time allowed by the validation rule.",
    "dataValidation.textLengthError": "Enter text with a valid length.",
    "dataValidation.textLengthWarning": "This text does not meet the length validation rule.",
    "dataValidation.customFormulaError": "Enter a value that satisfies the custom formula.",
    "dataValidation.customFormulaWarning": "This value does not satisfy the custom formula.",
    "dataValidation.comparison": "Comparison",
    "dataValidation.operator.equal": "Equal to",
    "dataValidation.operator.notEqual": "Not equal to",
    "dataValidation.operator.greaterThan": "Greater than",
    "dataValidation.operator.lessThan": "Less than",
    "dataValidation.operator.greaterThanOrEqual": "Greater than or equal to",
    "dataValidation.operator.lessThanOrEqual": "Less than or equal to",
    "dataValidation.operator.between": "Between",
    "dataValidation.operator.notBetween": "Not between",
    "dataValidation.numberValue": "Value",
    "dataValidation.numberMinimum": "Minimum",
    "dataValidation.numberMaximum": "Maximum",
    "dataValidation.invalidNumber": "Enter a valid number using the workbook's number format.",
    "dataValidation.dateValue": "Date",
    "dataValidation.dateMinimum": "Start date",
    "dataValidation.dateMaximum": "End date",
    "dataValidation.invalidDate": "Enter a valid date using the workbook's date format, or a formula.",
    "dataValidation.timeValue": "Time",
    "dataValidation.timeMinimum": "Start time",
    "dataValidation.timeMaximum": "End time",
    "dataValidation.invalidTime": "Enter a valid time, or a formula.",
    "dataValidation.textLengthValue": "Length",
    "dataValidation.textLengthMinimum": "Minimum length",
    "dataValidation.textLengthMaximum": "Maximum length",
    "dataValidation.invalidTextLength": "Enter a non-negative integer length, or a formula.",
    "dataValidation.customFormula": "Formula",
    "dataValidation.customFormulaPlaceholder": "=A1>0",
    "dataValidation.invalidCustomFormula": "Enter a valid formula that starts with =.",
    "dataValidation.sourceSheet": "Source sheet",
    "dataValidation.sourceRange": "Source range",
    "dataValidation.pickSourceRange": "Select source range from the sheet",
    "dataValidation.pickFormulaReference": "Insert a formula reference from the sheet",
    "dataValidation.donePicking": "Done",
    "dataValidation.pickingHint": "Select cells on any sheet, then choose Done. Press Esc to cancel.",
    "dataValidation.formulaPickingHint": "Select a cell or range on any sheet, then choose Done. Press Esc to cancel.",
    "dataValidation.cancelPicking": "Cancel",
    "dataValidation.sourceNamedRange": "Named range",
    "dataValidation.sourceChooseNamedRange": "Choose a named range",
    "dataValidation.listValues": "Allowed values (one per line)",
    "dataValidation.listPlaceholder": "North\nSouth\nWest",
    "dataValidation.invalidBehavior": "When the value is invalid",
    "dataValidation.behavior.reject": "Reject input",
    "dataValidation.behavior.warn": "Warn but allow",
    "dataValidation.behavior.allow": "Allow input",
    "dataValidation.allowBlank": "Allow blank values",
    "dataValidation.inputMessage": "Input help (optional)",
    "dataValidation.errorMessage": "Invalid-entry message (optional)",
    "dataValidation.invalidList": "Add at least one allowed value.",
    "dataValidation.invalidRange": "Enter a valid range for this workbook.",
    "dataValidation.invalidNamedRange": "Choose an existing named range.",
    "dataValidation.sourceError.missingSheet": "The validation source sheet no longer exists. Choose another range.",
    "dataValidation.sourceError.missingNamedRange": "The named range no longer exists. Choose another named range.",
    "dataValidation.sourceError.invalidRange": "The validation source range is invalid. Choose a valid range.",
    "dataValidation.sourceError.deletedRange": "The validation source range was deleted. Choose another range.",
    "dataValidation.sourceError.empty": "The validation source is empty. Add a nonblank source cell.",
    "dataValidation.sourceError.unresolved": "The validation source could not be resolved. Choose another source.",
    "dataValidation.applyFailed": "The validation rule could not be applied.",
    "dataValidation.clear": "Clear validation",
    "dataValidation.cancel": "Cancel",
    "dataValidation.apply": "Apply",
    "dataValidation.openDropdown": "Open validation dropdown",
    "dataValidation.dropdownLabel": "Allowed values",
    "pivotTable.dialogLabel": "Create PivotTable",
    "pivotTable.title": "Create PivotTable",
    "pivotTable.description": "Summarize the selected table or range at a workbook destination.",
    "pivotTable.source": "Source",
    "pivotTable.sourceUnavailable": "No valid source selected",
    "pivotTable.destination": "Destination",
    "pivotTable.newWorksheet": "New worksheet",
    "pivotTable.existingWorksheet": "Existing worksheet",
    "pivotTable.worksheet": "Worksheet",
    "pivotTable.location": "Location",
    "pivotTable.create": "Create",
    "pivotTable.cancel": "Cancel",
    "pivotTable.moveDialogLabel": "Move PivotTable",
    "pivotTable.moveTitle": "Move PivotTable",
    "pivotTable.moveDescription": "Choose a new top-left location for \"{{name}}\".",
    "pivotTable.movePivotTable": "Move PivotTable…",
    "pivotTable.move": "Move",
    "pivotTable.duplicateDialogLabel": "Duplicate PivotTable",
    "pivotTable.duplicateTitle": "Duplicate PivotTable",
    "pivotTable.duplicateDescription": "Choose a top-left location for a copy of \"{{name}}\".",
    "pivotTable.duplicatePivotTable": "Duplicate PivotTable…",
    "pivotTable.duplicate": "Duplicate",
    "pivotTable.changeSourceDialogLabel": "Change PivotTable Data Source",
    "pivotTable.changeSourceTitle": "Change PivotTable Data Source",
    "pivotTable.changeSourceDescription": "Choose the worksheet range used by \"{{name}}\".",
    "pivotTable.changeSource": "Change Data Source…",
    "pivotTable.sourceWorksheet": "Source worksheet",
    "pivotTable.sourceRange": "Source range",
    "pivotTable.apply": "Apply",
    "pivotTable.noFields": "No fields",
    "pivotTable.fieldListTitle": "PivotTable fields",
    "pivotTable.gridSelectField": "Select {{label}} in PivotTable fields",
    "pivotTable.gridFieldMenuButton": "Open PivotTable menu for {{label}}",
    "pivotTable.gridFieldMenuTitle": "Pivot field menu for {{label}}",
    "pivotTable.availableFields": "Available fields",
    "pivotTable.searchFields": "Search fields",
    "pivotTable.toggleField": "Show or hide {{label}}",
    "pivotTable.noMatchingFields": "No matching fields",
    "pivotTable.advancedOptions": "Layout and style",
    "pivotTable.refreshing": "Refreshing PivotTable…",
    "slicer.insert": "Insert slicer",
    "slicer.insertFor": "Insert slicer for {{name}}",
    "slicer.chooseField": "Choose a field",
    "slicer.items": "{{label}} slicer items",
    "slicer.memberLabelOne": "{{label}}, 1 item",
    "slicer.memberLabelMany": "{{label}}, {{count}} items",
    "slicer.allItems": "All items",
    "slicer.filteredSummary": "{{selected}} of {{total}} selected",
    "slicer.clearFilter": "Clear slicer filter",
    "slicer.reportConnections": "Report connections",
    "slicer.incompatible": "Unavailable",
    "slicer.unavailable": "Slicer data is unavailable.",
    "slicer.updating": "Updating…",
    "slicer.updateFailed": "Could not update the slicer: {{message}}",
    "timeline.insert": "Insert timeline",
    "timeline.insertFor": "Insert timeline for {{name}}",
    "timeline.chooseField": "Choose a date field",
    "timeline.level": "Timeline interval",
    "timeline.level.year": "Years",
    "timeline.level.quarter": "Quarters",
    "timeline.level.month": "Months",
    "timeline.level.day": "Days",
    "timeline.buckets": "{{label}} timeline periods",
    "timeline.bucketLabelOne": "{{label}}, 1 item",
    "timeline.bucketLabelMany": "{{label}}, {{count}} items",
    "timeline.rangeHint": "Shift-click to select a range",
    "pivotChart.insert": "Insert PivotChart",
    "pivotChart.editorTitle": "PivotChart",
    "pivotChart.field.filters": "Filters",
    "pivotChart.field.axis": "Axis",
    "pivotChart.field.legend": "Legend",
    "pivotChart.field.values": "Values",
    "pivotChart.openField": "Open {{label}} in {{name}}",
    "pivotTable.grandTotals": "Grand totals",
    "pivotTable.grandTotals.rowsAndColumns": "On for Rows and Columns",
    "pivotTable.grandTotals.rowsOnly": "On for Rows Only",
    "pivotTable.grandTotals.columnsOnly": "On for Columns Only",
    "pivotTable.grandTotals.off": "Off for Rows and Columns",
    "pivotTable.reportLayout": "Report layout",
    "pivotTable.reportLayout.compact": "Show in Compact Form",
    "pivotTable.reportLayout.outline": "Show in Outline Form",
    "pivotTable.reportLayout.tabular": "Show in Tabular Form",
    "pivotTable.style": "PivotTable style",
    "pivotTable.style.none": "None",
    "pivotTable.style.lightGreen": "Light green",
    "pivotTable.style.mediumGreen": "Medium green",
    "pivotTable.style.showRowHeaders": "Row headers",
    "pivotTable.style.showColumnHeaders": "Column headers",
    "pivotTable.style.bandedRows": "Banded rows",
    "pivotTable.style.bandedColumns": "Banded columns",
    "pivotTable.itemLabels": "Item labels",
    "pivotTable.itemLabels.repeat": "Repeat All Item Labels",
    "pivotTable.itemLabels.doNotRepeat": "Do Not Repeat Item Labels",
    "pivotTable.expandMember": "Expand {{label}}",
    "pivotTable.collapseMember": "Collapse {{label}}",
    "pivotTable.subtotalsFor": "Subtotals for {{label}}",
    "pivotTable.subtotal.none": "No subtotals",
    "pivotTable.subtotal.automatic": "Automatic subtotals",
    "pivotTable.showItemsWithNoData": "Show items with no data",
    "pivotTable.showItemsWithNoDataFor": "Show items with no data for {{label}}",
    "pivotTable.dateGroupingFor": "Group dates for {{label}}",
    "pivotTable.dateGrouping.none": "Do not group",
    "pivotTable.dateGrouping.years": "Years",
    "pivotTable.dateGrouping.quarters": "Quarters",
    "pivotTable.dateGrouping.months": "Months",
    "pivotTable.dateGrouping.days": "Days",
    "pivotTable.dateGrouping.yearsQuarters": "Years, Quarters",
    "pivotTable.dateGrouping.yearsMonths": "Years, Months",
    "pivotTable.dateGrouping.quartersMonths": "Quarters, Months",
    "pivotTable.dateGrouping.yearsQuartersMonths": "Years, Quarters, Months",
    "pivotTable.dateGrouping.yearsMonthsDays": "Years, Months, Days",
    "pivotTable.dateGrouping.yearsQuartersMonthsDays": "Years, Quarters, Months, Days",
    "pivotTable.numericGroupingFor": "Group numbers for {{label}}",
    "pivotTable.numericGrouping.open": "Group numbers…",
    "pivotTable.numericGrouping.active": "{{start}} to {{end}} by {{step}}",
    "pivotTable.numericGroupingTitle": "Group numbers for {{label}}",
    "pivotTable.numericGroupingDescription": "Choose the first value, last value, and interval size for the groups.",
    "pivotTable.numericGrouping.start": "Starting at",
    "pivotTable.numericGrouping.end": "Ending at",
    "pivotTable.numericGrouping.step": "By",
    "pivotTable.numericGrouping.clear": "Clear grouping",
    "pivotTable.manualGroupingFor": "Manual group settings for {{label}}",
    "pivotTable.manualGrouping.summary.one": "1 group · {{name}}",
    "pivotTable.manualGrouping.summary.many": "{{count}} groups · {{name}}",
    "pivotTable.manualGroupingTitle": "Manual group settings for {{label}}",
    "pivotTable.manualGroupingDescription": "Rename the grouped field and its groups without changing which source items belong to them.",
    "pivotTable.manualGrouping.fieldName": "Grouped field name",
    "pivotTable.manualGrouping.groupName": "Group {{index}} name",
    "pivotTable.manualGrouping.members": "Members",
    "pivotTable.area.filters": "Filters",
    "pivotTable.area.columns": "Columns",
    "pivotTable.area.rows": "Rows",
    "pivotTable.area.values": "Values",
    "pivotTable.addTo": "Add to…",
    "pivotTable.addAnotherValue": "Values (add another)",
    "pivotTable.addField": "Add {{label}} to the PivotTable",
    "pivotTable.dragField": "Drag {{label}}",
    "pivotTable.configureField": "Configure {{label}}",
    "pivotTable.fieldActions": "Actions for {{label}}",
    "pivotTable.dropInArea": "Drop in {{area}}",
    "pivotTable.dropNotAllowed": "Cannot place here",
    "pivotTable.moveTo": "Move to…",
    "pivotTable.moveField": "Move {{label}} to another area",
    "pivotTable.remove": "Remove",
    "pivotTable.removeField": "Remove {{label}}",
    "pivotTable.moveUp": "Move up",
    "pivotTable.moveDown": "Move down",
    "pivotTable.moveFieldUp": "Move {{label}} up",
    "pivotTable.moveFieldDown": "Move {{label}} down",
    "pivotTable.summarizeField": "Summarize {{label}} by",
    "pivotTable.valueFieldSettings": "Value Field Settings",
    "pivotTable.valueFieldSettingsFor": "Value Field Settings for {{label}}",
    "pivotTable.valueFieldSettingsDescription": "Set the calculation, name, and number format shown for this value field in the report.",
    "pivotTable.customName": "Custom name",
    "pivotTable.showValuesAs": "Show values as",
    "pivotTable.showValuesAs.normal": "No calculation",
    "pivotTable.showValuesAs.percentOfGrandTotal": "% of Grand Total",
    "pivotTable.showValuesAs.percentOfRowTotal": "% of Row Total",
    "pivotTable.showValuesAs.percentOfColumnTotal": "% of Column Total",
    "pivotTable.showValuesAs.percentOfParentRowTotal": "% of Parent Row Total",
    "pivotTable.showValuesAs.percentOfParentColumnTotal": "% of Parent Column Total",
    "pivotTable.showValuesAs.differenceFrom": "Difference From",
    "pivotTable.showValuesAs.percentDifferenceFrom": "% Difference From",
    "pivotTable.showValuesAs.runningTotal": "Running Total",
    "pivotTable.showValuesAs.percentRunningTotal": "% Running Total",
    "pivotTable.showValuesAs.rankSmallestToLargest": "Rank Smallest to Largest",
    "pivotTable.showValuesAs.rankLargestToSmallest": "Rank Largest to Smallest",
    "pivotTable.baseField": "Base field",
    "pivotTable.baseItem": "Base item",
    "pivotTable.baseItem.previous": "(previous)",
    "pivotTable.baseItem.next": "(next)",
    "pivotTable.baseItem.blank": "(blank)",
    "pivotTable.save": "Save",
    "pivotTable.aggregation.sum": "Sum",
    "pivotTable.aggregation.count": "Count",
    "pivotTable.aggregation.countNumbers": "Count Numbers",
    "pivotTable.aggregation.average": "Average",
    "pivotTable.aggregation.min": "Minimum",
    "pivotTable.aggregation.max": "Maximum",
    "pivotTable.sortField": "Sort {{label}}",
    "pivotTable.sort.none": "Source order",
    "pivotTable.sort.labelAscending": "Label — ascending",
    "pivotTable.sort.labelDescending": "Label — descending",
    "pivotTable.sort.valueAscending": "{{measure}} — smallest to largest",
    "pivotTable.sort.valueDescending": "{{measure}} — largest to smallest",
    "pivotTable.sort": "Sort",
    "pivotTable.sortBy": "Sort by",
    "pivotTable.sortAscending": "Ascending",
    "pivotTable.sortDescending": "Descending",
    "pivotTable.filter": "Filter",
    "pivotTable.filterByLabel": "By label",
    "pivotTable.filterByValue": "By value",
    "pivotTable.filterChooseOne": "Choose one",
    "pivotTable.labelFilters": "Label Filters…",
    "pivotTable.clearLabelFilter": "Clear label filter",
    "pivotTable.valueFilters": "Value Filters…",
    "pivotTable.top10Filter": "Top 10…",
    "pivotTable.clearFieldFilter": "Clear Filter From “{{label}}”",
    "pivotTable.filterField": "Filter {{label}}",
    "pivotTable.filterTitle": "Filter {{label}}",
    "pivotTable.filterSearch": "Search {{label}} values",
    "pivotTable.filterSearchPlaceholder": "Search values",
    "pivotTable.filterSelectAll": "Select all",
    "pivotTable.filterBlank": "(Blank)",
    "pivotTable.filterEmptyString": "(Empty string)",
    "pivotTable.filterNoMatches": "No matching values",
    "pivotTable.filterSelected": "{{selected}} of {{total}} selected",
    "pivotTable.filterClear": "Clear filter",
    "pivotTable.filterCancel": "Cancel",
    "pivotTable.filterApply": "Apply",
    "pivotTable.labelFilterField": "Label filter {{label}}",
    "pivotTable.labelFilterTitle": "Label filter for {{label}}",
    "pivotTable.labelFilterDescription": "Show axis items whose labels match this condition.",
    "pivotTable.labelFilterOperator": "Condition",
    "pivotTable.labelFilterValue": "Value",
    "pivotTable.labelFilter.equals": "Equals",
    "pivotTable.labelFilter.notEquals": "Does not equal",
    "pivotTable.labelFilter.beginsWith": "Begins with",
    "pivotTable.labelFilter.endsWith": "Ends with",
    "pivotTable.labelFilter.contains": "Contains",
    "pivotTable.labelFilter.doesNotContain": "Does not contain",
    "pivotTable.activeFilterConditions": "Active filter conditions",
    "pivotTable.labelFilterActiveSummary": "Label: {{operator}} “{{value}}”",
    "pivotTable.valueFilterTitle": "Value filter for {{label}}",
    "pivotTable.valueFilterDescription": "Show axis items whose aggregated value matches this condition.",
    "pivotTable.valueFilterMeasure": "Value field",
    "pivotTable.valueFilterOperator": "Condition",
    "pivotTable.valueFilterValue": "Value",
    "pivotTable.valueFilterMinimum": "Minimum",
    "pivotTable.valueFilterMaximum": "Maximum",
    "pivotTable.valueFilter.equals": "Equals",
    "pivotTable.valueFilter.notEquals": "Does not equal",
    "pivotTable.valueFilter.greaterThan": "Greater than",
    "pivotTable.valueFilter.greaterThanOrEqual": "Greater than or equal to",
    "pivotTable.valueFilter.lessThan": "Less than",
    "pivotTable.valueFilter.lessThanOrEqual": "Less than or equal to",
    "pivotTable.valueFilter.between": "Between",
    "pivotTable.valueFilter.notBetween": "Not between",
    "pivotTable.valueFilterActiveSummary": "Value: {{measure}} · {{operator}} {{value}}",
    "pivotTable.valueFilterRangeActiveSummary": "Value: {{measure}} · {{operator}} {{value}} and {{secondValue}}",
    "pivotTable.rankFilterTitle": "Top 10 filter for {{label}}",
    "pivotTable.rankFilterDescription": "Keep the highest or lowest items by an aggregated value.",
    "pivotTable.rankFilterShow": "Show",
    "pivotTable.rankFilterDirection": "Top or bottom",
    "pivotTable.rankFilterCount": "Number of items",
    "pivotTable.rankFilterItems": "Items",
    "pivotTable.rankFilterBy": "By value field",
    "pivotTable.rankFilterMeasure": "Value field",
    "pivotTable.rankFilter.top": "Top",
    "pivotTable.rankFilter.bottom": "Bottom",
    "pivotTable.rankFilterSummary": "{{direction}} {{count}} items · {{measure}}",
    "pivotTable.rankFilterActiveSummary": "Rank: {{direction}} {{count}} items · {{measure}}",
    "pivotTable.commands": "PivotTable actions",
    "pivotTable.refresh": "Refresh",
    "pivotTable.refreshAll": "Refresh All",
    "pivotTable.refreshAutomatically": "Refresh automatically when source changes",
    "pivotTable.delete": "Delete PivotTable",
    "pivotTable.deleteConfirm": "Delete \"{{name}}\"? You can undo this action.",
    "pivotTable.error.editing": "Finish editing the current cell before creating a PivotTable.",
    "pivotTable.error.invalidSelection": "Select one continuous table or range.",
    "pivotTable.error.emptySource": "The selected source has no data rows.",
    "pivotTable.error.invalidSource": "The selected source needs valid, unique column headers.",
    "pivotTable.error.invalidDestination": "Choose a worksheet and enter a valid cell, like E1.",
    "pivotTable.error.creationFailed": "The PivotTable could not be created at its destination.",
    "pivotTable.error.minimumMeasure": "A PivotTable must keep at least one value.",
    "pivotTable.error.duplicatePlacement": "That field is already in the selected area.",
    "pivotTable.error.invalidCaption": "Enter a value-field name between 1 and 255 characters.",
    "pivotTable.error.duplicateCaption": "Use a unique value-field name.",
    "pivotTable.error.invalidNumberFormat": "Enter a number-format pattern no longer than 255 characters.",
    "pivotTable.error.invalidLabelFilter": "Enter label-filter text between 1 and 255 characters.",
    "pivotTable.error.invalidValueFilter": "Enter valid numeric filter values. For ranges, the minimum cannot exceed the maximum.",
    "pivotTable.error.invalidRankFilter": "Enter a whole number of items from 1 to 1000 and choose a value field.",
    "pivotTable.error.invalidSubtotal": "Choose a valid subtotal option for a row or column field.",
    "pivotTable.error.invalidDateGrouping": "Choose a valid calendar grouping for a date field in Rows or Columns.",
    "pivotTable.error.invalidNumericGrouping": "Enter valid numbers with Starting at less than Ending at and By greater than zero.",
    "pivotTable.error.invalidManualGrouping": "Enter a unique, non-empty name for the grouped field and every group.",
    "pivotTable.error.refreshFailed": "The PivotTable could not be refreshed. The previous report was kept.",
    "pivotTable.error.moveFailed": "The PivotTable cannot fit at that location. The previous report was kept.",
    "pivotTable.error.duplicateFailed": "The PivotTable copy cannot fit at that location. No copy was created.",
    "pivotTable.error.invalidChangeSource": "Choose a worksheet range with valid, unique headers and at least one data row.",
    "pivotTable.error.changeSourceFailed": "The new source is not compatible with this PivotTable. The previous source and report were kept.",
    "pivotTable.error.missingPivotTable": "This PivotTable no longer exists.",
    "pivotTable.error.deleteFailed": "The PivotTable could not be deleted.",
    "pivotTable.error.fieldUpdateFailed": "The PivotTable field layout could not be updated.",
    "toolbar.undo": "Undo",
    "toolbar.redo": "Redo",
    "toolbar.copy": "Copy",
    "toolbar.cut": "Cut",
    "toolbar.formatPainter": "Format Painter",
    "toolbar.paste": "Paste",
    "toolbar.pasteUnavailableWhileEditing": "Paste is unavailable while editing",
    "toolbar.pasteSpecial": "Paste special",
    "toolbar.pasteSpecialUnavailableWhileEditing": "Paste special is unavailable while editing",
    "toolbar.pasteSpecialRequiresCopiedSelection": "Paste special requires a copied selection",
    "toolbar.pasteSpecialOptions": "Paste special options",
    "toolbar.pasteSpecial.values": "Values",
    "toolbar.pasteSpecial.formats": "Formats",
    "toolbar.pasteSpecial.formulas": "Formulas",
    "toolbar.pasteSpecial.validation": "Validation",
    "toolbar.pasteSpecial.columnWidths": "Column widths",
    "pasteSpecial.title": "Paste special",
    "pasteSpecial.rangeSummary": "Copy {{source}} to {{target}}",
    "pasteSpecial.pasteType": "Paste",
    "pasteSpecial.operation": "Operation",
    "pasteSpecial.operation.none": "None",
    "pasteSpecial.operation.add": "Add",
    "pasteSpecial.operation.subtract": "Subtract",
    "pasteSpecial.operation.multiply": "Multiply",
    "pasteSpecial.operation.divide": "Divide",
    "pasteSpecial.skipBlanks": "Skip blanks",
    "pasteSpecial.transpose": "Transpose",
    "pasteSpecial.moreOptions": "More paste options…",
    "pasteSpecial.cancel": "Cancel",
    "pasteSpecial.apply": "Paste",
    "textToColumns.title": "Text to Columns",
    "textToColumns.description": "Split the text in {{range}} into separate columns.",
    "textToColumns.splitOptions": "Split options",
    "textToColumns.delimiter": "Delimiter",
    "textToColumns.delimiter.comma": "Comma",
    "textToColumns.delimiter.tab": "Tab",
    "textToColumns.delimiter.semicolon": "Semicolon",
    "textToColumns.delimiter.space": "Space",
    "textToColumns.delimiter.custom": "Custom",
    "textToColumns.customDelimiter": "Custom delimiter",
    "textToColumns.quote": "Text qualifier",
    "textToColumns.quote.double": "Double quote (\")",
    "textToColumns.quote.single": "Single quote (')",
    "textToColumns.quote.none": "None",
    "textToColumns.destination": "Destination",
    "textToColumns.worksheet": "Worksheet",
    "textToColumns.startingCell": "Starting cell",
    "textToColumns.outputRange": "Output range",
    "textToColumns.outputUnavailable": "Unavailable",
    "textToColumns.preview": "Data preview",
    "textToColumns.previewSummary": "{{rows}} rows · {{columns}} columns",
    "textToColumns.previewColumn": "Column {{column}}",
    "textToColumns.previewUnavailable": "Choose valid split options to preview the result.",
    "textToColumns.previewTruncated": "Showing the first {{rows}} rows and {{columns}} columns.",
    "textToColumns.overwriteConfirmation": "Occupied destination cells: {{count}} (starting at {{cell}}). Replace their contents.",
    "textToColumns.cancel": "Cancel",
    "textToColumns.apply": "Split",
    "textToColumns.error.editing": "Finish editing the current cell first.",
    "textToColumns.error.invalidSelection": "Select one continuous column of source cells.",
    "textToColumns.error.multipleColumns": "Text to Columns requires a selection in one column.",
    "textToColumns.error.sourceTooLarge": "Select no more than 10,000 source rows.",
    "textToColumns.error.emptySource": "The selected source cells are empty.",
    "textToColumns.error.invalidDelimiter": "Enter exactly one delimiter character.",
    "textToColumns.error.delimiterMatchesQuote": "The delimiter and text qualifier must be different.",
    "textToColumns.error.unterminatedQuote": "The quoted field in {{cell}} is not closed.",
    "textToColumns.error.invalidDestination": "Choose a worksheet and enter a valid starting cell, like A1.",
    "textToColumns.error.destinationTooLarge": "The split result is too large for the worksheet.",
    "textToColumns.error.mergedCells": "Text to Columns cannot use source or destination cells that are merged.",
    "textToColumns.error.spillChildDestination": "Blank split fields cannot replace part of a spilled formula. Choose a destination outside the spill range or clear the formula first.",
    "textToColumns.error.overwriteRequired": "Confirm that existing destination data can be replaced.",
    "textToColumns.error.writeRejected": "The destination rejected the split values.",
    "toolbar.delimitedText": "CSV/TSV import/export",
    "toolbar.delimitedTextOptions": "CSV/TSV options",
    "toolbar.importDelimitedText": "Import CSV/TSV",
    "toolbar.importDelimitedTextError": "Could not import file.",
    "toolbar.importDelimitedTextInvalid": "Invalid delimited text.",
    "toolbar.exportCsv": "Export CSV",
    "toolbar.exportTsv": "Export TSV",
    "toolbar.find": "Find",
    "toolbar.insertChart": "Insert chart",
    "toolbar.insertPivotTable": "Insert PivotTable",
    "formulaSuggestions.autoSum": "AutoSum",
    "formulaSuggestions.average": "Average",
    "formulaSuggestions.count": "Count",
    "formulaSuggestions.min": "Min",
    "formulaSuggestions.max": "Max",
    "formulaSuggestions.options": "AutoSum options",
    "fill.down": "Fill down",
    "fill.up": "Fill up",
    "fill.left": "Fill left",
    "fill.right": "Fill right",
    "fill.series": "Fill series…",
    "fill.seriesDialogLabel": "Fill series",
    "fill.seriesDescription": "Create a sequence across the selected cells.",
    "fill.selection": "Selection",
    "fill.direction": "Direction",
    "fill.seriesType": "Series type",
    "fill.seriesType.number": "Number",
    "fill.seriesType.date": "Date",
    "fill.seriesType.weekday": "Weekday",
    "fill.seriesType.month": "Month",
    "fill.seriesType.textNumber": "Text and number",
    "fill.step": "Step value",
    "fill.stopValue": "Stop value",
    "fill.stopValueOptional": "Optional",
    "fill.invalidStep": "Enter a non-zero step value. Date steps must be supported whole numbers.",
    "fill.cancel": "Cancel",
    "fill.apply": "Fill",
    "cellShift.insertCells": "Insert cells…",
    "cellShift.deleteCells": "Delete cells…",
    "cellShift.insertTitle": "Insert cells",
    "cellShift.deleteTitle": "Delete cells",
    "cellShift.chooseShift": "Move existing cells",
    "cellShift.shiftDown": "Shift cells down",
    "cellShift.shiftRight": "Shift cells right",
    "cellShift.shiftUp": "Shift cells up",
    "cellShift.shiftLeft": "Shift cells left",
    "cellShift.entireRow": "Entire row",
    "cellShift.entireColumn": "Entire column",
    "cellShift.insertDown": "Insert cells, shift down",
    "cellShift.insertRight": "Insert cells, shift right",
    "cellShift.deleteUp": "Delete cells, shift up",
    "cellShift.deleteLeft": "Delete cells, shift left",
    "cellShift.cancel": "Cancel",
    "cellShift.insert": "Insert",
    "cellShift.delete": "Delete",
    "toolbar.moreTools": "More tools",
    "toolbar.main": "Spreadsheet toolbar",
    "toolbar.group.historyClipboard": "History and clipboard",
    "toolbar.group.numberFont": "Number and font",
    "toolbar.group.textStyle": "Text and cell style",
    "toolbar.group.alignment": "Alignment",
    "toolbar.group.dataInsert": "Data and insert",
    "toolbar.currencyFormat": "Currency format",
    "toolbar.percentFormat": "Percent format",
    "toolbar.decreaseDecimalPlaces": "Decrease decimal places",
    "toolbar.increaseDecimalPlaces": "Increase decimal places",
    "toolbar.numberFormat": "Number format",
    "toolbar.numberFormatCurrent": "Number format: {{label}}",
    "toolbar.numberFormatOptions": "Number format options",
    "toolbar.displayFormat.automatic": "Automatic",
    "toolbar.displayFormat.plainText": "Plain text",
    "toolbar.displayFormat.number": "Number",
    "toolbar.displayFormat.percent": "Percent",
    "toolbar.displayFormat.scientific": "Scientific",
    "toolbar.displayFormat.currency": "Currency",
    "toolbar.displayFormat.currencyRounded": "Currency rounded",
    "toolbar.displayFormat.date": "Date",
    "toolbar.displayFormat.time": "Time",
    "toolbar.displayFormat.dateTime": "Date time",
    "toolbar.displayFormat.duration": "Duration",
    "toolbar.displayFormat.custom": "Custom",
    "toolbar.displayFormat.customFormat": "Custom format ...",
    "toolbar.displayFormat.typePattern": "Type a pattern",
    "toolbar.customFormat.dialogLabel": "Custom number format",
    "toolbar.customFormat.title": "Custom format",
    "toolbar.customFormat.close": "Close",
    "toolbar.customFormat.description": "Type a spreadsheet display pattern to control how the selected cells render.",
    "toolbar.customFormat.formatPattern": "Format pattern",
    "toolbar.customFormat.examples": "Examples:",
    "toolbar.customFormat.preview": "Preview",
    "toolbar.customFormat.usingSample": "Using sample value 1234.56",
    "toolbar.customFormat.usingCell": "Using {{label}}: {{input}}",
    "toolbar.customFormat.cancel": "Cancel",
    "toolbar.customFormat.apply": "Apply",
    "toolbar.fontFamily.label": "Font family",
    "toolbar.fontFamily.current": "Font family: {{label}}",
    "toolbar.fontFamily.options": "Font family options",
    "toolbar.fontFamily.option": "Font family option: {{label}}",
    "toolbar.fontFamily.default": "Default",
    "toolbar.fontFamily.custom": "Custom",
    "toolbar.fontSize.label": "Font size",
    "toolbar.fontSize.decrease": "Decrease font size",
    "toolbar.fontSize.increase": "Increase font size",
    "toolbar.bold": "Bold (Ctrl+B)",
    "toolbar.italic": "Italic (Ctrl+I)",
    "toolbar.underline": "Underline (Ctrl+U)",
    "toolbar.strikethrough": "Strikethrough",
    "toolbar.alignLeft": "Align Left",
    "toolbar.alignment": "Alignment",
    "toolbar.alignCenter": "Align Center",
    "toolbar.alignRight": "Align Right",
    "toolbar.alignTop": "Align Top",
    "toolbar.alignMiddle": "Align Middle",
    "toolbar.alignBottom": "Align Bottom",
    "toolbar.textWrapping.label": "Text wrapping",
    "toolbar.textWrapping.options": "Text wrapping options",
    "toolbar.textWrapping.overflow": "Overflow",
    "toolbar.textWrapping.wrap": "Wrap",
    "toolbar.textWrapping.clip": "Clip",
    "toolbar.borders.label": "Borders",
    "toolbar.borders.options": "Border options",
    "toolbar.borders.color": "Border Color",
    "toolbar.borders.thickness": "Border Thickness",
    "toolbar.borders.thicknessOptions": "Border thickness options",
    "toolbar.border.all": "All Borders",
    "toolbar.border.inner": "Inside Borders",
    "toolbar.border.horizontal": "Inner Horizontal Borders",
    "toolbar.border.vertical": "Inner Vertical Borders",
    "toolbar.border.outer": "Outside Borders",
    "toolbar.border.left": "Left Border",
    "toolbar.border.top": "Top Border",
    "toolbar.border.bottom": "Bottom Border",
    "toolbar.border.right": "Right Border",
    "toolbar.border.none": "No Borders",
    "toolbar.borderStroke.thin": "Thin",
    "toolbar.borderStroke.medium": "Medium",
    "toolbar.borderStroke.thick": "Thick",
    "toolbar.borderStroke.dotted": "Dotted",
    "toolbar.borderStroke.dashed": "Dashed",
    "toolbar.borderStroke.double": "Double",
    "toolbar.merge.all": "Merge all",
    "toolbar.merge.horizontal": "Merge horizontally",
    "toolbar.merge.vertical": "Merge vertically",
    "toolbar.merge.splitSelection": "Split merged cells in selection",
    "toolbar.merge.singleRangeUnavailable": "Merge and split are only available for a single range",
    "toolbar.merge.selectedCells": "Merge selected cells",
    "toolbar.merge.allUnavailable": "Merge selected cells (all) is unavailable for this selection",
    "toolbar.merge.editingUnavailable": "Merge is unavailable while editing",
    "toolbar.merge.optionsSingleRangeUnavailable": "Merge options are only available for a single range",
    "toolbar.merge.options": "Merge options",
    "toolbar.merge.noOptions": "No merge options are available for this selection",
    "toolbar.freezePanesOptions": "Freeze panes",
    "toolbar.freezePanes": "Freeze panes at active cell",
    "toolbar.freezeTopRow": "Freeze top row",
    "toolbar.freezeFirstColumn": "Freeze first column",
    "toolbar.unfreezePanes": "Unfreeze panes",
    "toolbar.gridlines": "Gridlines",
    "toolbar.textColor": "Text color",
    "toolbar.textColorOptions": "Text color options",
    "toolbar.useTextColor": "Use text color {{color}}",
    "toolbar.textColorMoreColors": "Text color more colors",
    "toolbar.backgroundColor": "Background color",
    "toolbar.backgroundColorOptions": "Background color options",
    "toolbar.useBackgroundColor": "Use background color {{color}}",
    "toolbar.backgroundColorMoreColors": "Background color more colors",
    "toolbar.conditionalFormatting": "Conditional formatting",
    "toolbar.customColors": "Custom colors",
    "toolbar.moreColors": "More colors",
    "toolbar.reset": "Reset",
    "toolbar.clearContent": "Clear content",
    "toolbar.clearFormatting": "Clear formatting",
    "toolbar.clearAll": "Clear all",
    "toolbar.clearOptions": "Clear options",
    "toolbar.filterUnavailableWhileEditing": "Filter is unavailable while editing",
    "toolbar.createTable": "Create table",
    "toolbar.tableLabel": "Table",
    "toolbar.tableName": "Table name",
    "toolbar.renameTable": "Rename table",
    "toolbar.invalidTableName": "Enter a unique table name.",
    "toolbar.convertTableToRange": "Convert to range",
    "toolbar.sortTable": "Sort...",
    "toolbar.sortTable.dialogLabel": "Sort",
    "toolbar.sortTable.title": "Sort",
    "toolbar.sortTable.addLevel": "Add Level",
    "toolbar.sortTable.deleteLevel": "Delete Level",
    "toolbar.sortTable.sortBy": "Sort by",
    "toolbar.sortTable.thenBy": "Then by",
    "toolbar.sortTable.order": "Order",
    "toolbar.sortTable.ascending": "A to Z",
    "toolbar.sortTable.descending": "Z to A",
    "toolbar.sortTable.ok": "OK",
    "toolbar.sortTable.cancel": "Cancel",
    "toolbar.removeDuplicates": "Remove duplicates...",
    "toolbar.removeDuplicates.dialogLabel": "Remove Duplicates",
    "toolbar.removeDuplicates.title": "Remove Duplicates",
    "toolbar.removeDuplicates.columns": "Columns",
    "toolbar.removeDuplicates.selectAll": "Select All",
    "toolbar.removeDuplicates.unselectAll": "Unselect All",
    "toolbar.removeDuplicates.ok": "OK",
    "toolbar.removeDuplicates.cancel": "Cancel",
    "removeDuplicates.description": "Remove duplicate rows from {{range}}. The first matching row is kept.",
    "removeDuplicates.hasHeaders": "My data has headers",
    "removeDuplicates.columnFallback": "Column {{column}}",
    "removeDuplicates.error.editing": "Finish editing the active cell first.",
    "removeDuplicates.error.invalidSelection": "Select one continuous rectangular range.",
    "removeDuplicates.error.sourceTooLarge": "Select at most 100,000 cells.",
    "removeDuplicates.error.noDataRows": "Include at least one data row or turn off the header option.",
    "removeDuplicates.error.noColumns": "Select at least one comparison column.",
    "removeDuplicates.error.structuredRange": "This range intersects a table, merged cells, a spilled formula, or PivotTable output and cannot be changed.",
    "trimWhitespace.title": "Trim whitespace",
    "toolbar.tableStyleOptions": "Style options",
    "toolbar.tableHeaderRow": "Header row",
    "toolbar.tableTotalRow": "Total row",
    "toolbar.tableBandedRows": "Banded rows",
    "toolbar.tableBandedColumns": "Banded columns",
    "toolbar.tableFirstColumn": "First column",
    "toolbar.tableLastColumn": "Last column",
    "toolbar.tableFilterButton": "Filter button",
    "toolbar.tableTotalFunction": "Table total function",
    "toolbar.tableTotalFunction.none": "None",
    "toolbar.tableTotalFunction.sum": "Sum",
    "toolbar.tableTotalFunction.average": "Average",
    "toolbar.tableTotalFunction.count": "Count",
    "toolbar.tableTotalFunction.countNums": "Count Numbers",
    "toolbar.tableTotalFunction.min": "Min",
    "toolbar.tableTotalFunction.max": "Max",
    "toolbar.tableTotalFunction.stdDev": "StdDev",
    "toolbar.tableTotalFunction.var": "Var",
    "toolbar.settings": "Settings",
    "chartEditor.title": "Chart",
    "chartEditor.setup": "Setup",
    "chartEditor.customize": "Customize",
    "chartEditor.close": "Close",
    "chartEditor.chartTitle": "Chart title",
    "chartEditor.chartType": "Chart type",
    "chartEditor.chartType.column": "Column",
    "chartEditor.chartType.bar": "Bar",
    "chartEditor.chartType.line": "Line",
    "chartEditor.chartType.area": "Area",
    "chartEditor.chartType.pie": "Pie",
    "chartEditor.chartType.doughnut": "Doughnut",
    "chartEditor.chartType.scatter": "Scatter",
    "chartEditor.dataRange": "Data range",
    "chartEditor.dataSource": "Data source",
    "chartEditor.pivotDataManaged": "PivotChart data stays synchronized with its PivotTable. Edit fields and filters from the PivotTable.",
    "chartEditor.convertPivotChart": "Convert to regular chart",
    "chartEditor.source.range": "Cell range",
    "chartEditor.source.table": "Table",
    "chartEditor.source.namedRange": "Named range",
    "chartEditor.source.pivotTable": "PivotTable result",
    "chartEditor.table": "Table",
    "chartEditor.tableColumns": "Columns",
    "chartEditor.includeTotals": "Include totals row",
    "chartEditor.namedRange": "Named range",
    "chartEditor.pivotTable": "PivotTable",
    "chartEditor.invalidDataRange": "Enter one valid range, like A1:B6.",
    "chartEditor.sourceOrientation": "Series in",
    "chartEditor.orientation.columns": "Plot columns as series",
    "chartEditor.orientation.rows": "Plot rows as series",
    "chartEditor.orientation.columnsShort": "Columns",
    "chartEditor.orientation.rowsShort": "Rows",
    "chartEditor.legend": "Legend",
    "chartEditor.series": "Series",
    "chartEditor.addSeries": "Add series",
    "chartEditor.newSeriesName": "Series {{index}}",
    "chartEditor.seriesNameLabel": "Name",
    "chartEditor.seriesValues": "Values",
    "chartEditor.seriesXValues": "X values",
    "chartEditor.bubbleSizes": "Bubble sizes",
    "chartEditor.seriesType": "Series type",
    "chartEditor.inheritChartType": "Use chart type",
    "chartEditor.axisGroup": "Axis",
    "chartEditor.primaryAxis": "Primary",
    "chartEditor.secondaryAxis": "Secondary",
    "chartEditor.optionalRange": "Optional",
    "chartEditor.invalidSeriesValues": "Select cells in one row or column.",
    "chartEditor.moveSeriesUp": "Move {{series}} up",
    "chartEditor.moveSeriesDown": "Move {{series}} down",
    "chartEditor.removeSeries": "Remove {{series}}",
    "chartEditor.expandSeries": "Edit {{series}}",
    "chartEditor.collapseSeries": "Collapse {{series}}",
    "chartEditor.xAxisLabels": "X-axis labels",
    "chartEditor.automaticCategories": "Automatic",
    "chartEditor.invalidCategoryRange": "Select cells in one row or column.",
    "chartEditor.useAutomaticCategories": "Reset to automatic",
    "chartEditor.pickSourceRange": "Select data range from the sheet",
    "chartEditor.pickSourceHint": "Select the cells you want to chart, then choose Done.",
    "chartEditor.pickCategoryRange": "Select X-axis labels from the sheet",
    "chartEditor.pickSeriesValues": "Select {{series}} values from the sheet",
    "chartEditor.pickSeriesXValues": "Select {{series}} X values from the sheet",
    "chartEditor.pickBubbleSizes": "Select {{series}} bubble sizes from the sheet",
    "chartEditor.pickSeriesNameCell": "Link {{series}} name to a cell",
    "chartEditor.donePicking": "Done",
    "chartEditor.cancelPicking": "Cancel",
    "chartEditor.pickingHint": "Select cells on any sheet, then choose Done. Press Esc to cancel.",
    "chartEditor.pendingSeriesHint": "Select this series' values in the sheet, or type a range.",
    "chartEditor.linkedNameCell": "Uses cell {{cell}}",
    "chartEditor.resetSeriesName": "Reset to automatic",
    "chartEditor.seriesStyle": "Series style",
    "chartEditor.resetSeriesStyle": "Reset style",
    "chartEditor.fillColor": "Fill color",
    "chartEditor.fillTransparency": "Fill transparency",
    "chartEditor.lineColor": "Line color",
    "chartEditor.lineWidth": "Line width",
    "chartEditor.lineDash": "Dash type",
    "chartEditor.lineTransparency": "Line transparency",
    "chartEditor.markerShape": "Marker shape",
    "chartEditor.markerSize": "Marker size",
    "chartEditor.markerFillColor": "Marker fill",
    "chartEditor.markerLineColor": "Outline",
    "chartEditor.seriesFillColor": "{{series}} fill color",
    "chartEditor.seriesLineColor": "{{series}} line color",
    "chartEditor.seriesMarkerFillColor": "{{series}} marker fill color",
    "chartEditor.seriesMarkerLineColor": "{{series}} marker outline color",
    "chartEditor.styleColorOptions": "{{label}} options",
    "chartEditor.useStyleColor": "Use {{label}} {{color}}",
    "chartEditor.styleColorMoreColors": "More colors for {{label}}",
    "chartEditor.lineDash.solid": "Solid",
    "chartEditor.lineDash.dash": "Dash",
    "chartEditor.lineDash.dot": "Dot",
    "chartEditor.lineDash.dashDot": "Dash-dot",
    "chartEditor.lineDash.longDash": "Long dash",
    "chartEditor.markerShape.automatic": "Automatic",
    "chartEditor.markerShape.circle": "Circle",
    "chartEditor.markerShape.square": "Square",
    "chartEditor.markerShape.diamond": "Diamond",
    "chartEditor.markerShape.triangle": "Triangle",
    "chartEditor.markerShape.dash": "Dash",
    "chartEditor.markerShape.dot": "Dot",
    "chartEditor.markerShape.plus": "Plus",
    "chartEditor.markerShape.x": "X",
    "chartEditor.markerShape.star": "Star",
    "chartEditor.markerShape.none": "None",
    "chartEditor.rangeCountMismatch": "This range has {{count}} cells — the chart plots {{expected}} points.",
    "chartEditor.options": "Options",
    "chartEditor.showTitle": "Title",
    "chartEditor.dataLabels": "Data labels",
    "chartEditor.gridlines": "Gridlines",
    "chartEditor.categoryAxis": "X-axis",
    "chartEditor.valueAxis": "Y-axis",
    "chartEditor.seriesColor": "{{series}} color",
    "chartEditor.seriesColorOptions": "{{series}} color options",
    "chartEditor.useSeriesColor": "Use {{series}} color {{color}}",
    "chartEditor.seriesColorMoreColors": "{{series}} color more colors",
    "chartEditor.sliceColors": "Slice colors",
    "chartEditor.sliceColor": "{{category}} slice color",
    "chartEditor.sliceColorOptions": "{{category}} slice color options",
    "chartEditor.useSliceColor": "Use {{category}} slice color {{color}}",
    "chartEditor.sliceColorMoreColors": "{{category}} slice color more colors",
    "chartEditor.legendAndLabels": "Legend & labels",
    "chartEditor.legendPosition": "Legend position",
    "chartEditor.position.right": "Right",
    "chartEditor.position.left": "Left",
    "chartEditor.position.top": "Top",
    "chartEditor.position.bottom": "Bottom",
    "chartEditor.position.topRight": "Top right",
    "chartEditor.overlay": "Overlay chart",
    "chartEditor.labelContents": "Label contents",
    "chartEditor.labelValue": "Value",
    "chartEditor.labelCategory": "Category name",
    "chartEditor.labelSeries": "Series name",
    "chartEditor.labelPercentage": "Percentage",
    "chartEditor.labelLegendKey": "Legend key",
    "chartEditor.labelPosition": "Label position",
    "chartEditor.labelPosition.auto": "Automatic",
    "chartEditor.labelPosition.bestFit": "Best fit",
    "chartEditor.labelPosition.callout": "Data callout",
    "chartEditor.labelPosition.center": "Center",
    "chartEditor.labelPosition.insideBase": "Inside base",
    "chartEditor.labelPosition.insideEnd": "Inside end",
    "chartEditor.labelPosition.outsideEnd": "Outside end",
    "chartEditor.labelSeparator": "Separator (use \\n for a new line)",
    "chartEditor.labelNumberFormat": "Label number format",
    "chartEditor.axisOptions": "Axis options",
    "chartEditor.axisMinimum": "Minimum",
    "chartEditor.axisMaximum": "Maximum",
    "chartEditor.axisMajorUnit": "Major unit",
    "chartEditor.labelRotation": "Label rotation",
    "chartEditor.numberFormat": "Number format",
    "chartEditor.automatic": "Automatic",
    "chartEditor.logarithmicScale": "Logarithmic scale",
    "chartEditor.logarithmBase": "Logarithm base",
    "chartEditor.axisCrossing": "Axis crosses at",
    "chartEditor.axisCrossing.auto": "Automatic",
    "chartEditor.axisCrossing.minimum": "Minimum",
    "chartEditor.axisCrossing.maximum": "Maximum",
    "chartEditor.axisCrossing.zero": "Zero",
    "chartEditor.axisCrossing.custom": "Custom value",
    "chartEditor.axisCrossingValue": "Crossing value",
    "chartEditor.secondaryCategoryAxis": "Secondary category axis",
    "chartEditor.categoriesReverseOrder": "Categories in reverse order",
    "chartEditor.dataAndStyle": "Data & style",
    "chartEditor.blankCells": "Blank cells",
    "chartEditor.blankCells.gap": "Show as gaps",
    "chartEditor.blankCells.zero": "Show as zero",
    "chartEditor.blankCells.connect": "Connect data points",
    "chartEditor.includeHiddenRows": "Include hidden rows",
    "chartEditor.includeHiddenColumns": "Include hidden columns",
    "chartEditor.includeFilteredRows": "Include filtered rows",
    "chartEditor.palette": "Color palette",
    "chartEditor.palette.default": "Default",
    "chartEditor.palette.office": "Office",
    "chartEditor.palette.earth": "Earth",
    "chartEditor.palette.spectrum": "Spectrum",
    "chartEditor.palette.custom": "Custom",
    "conditionalFormat.dialogLabel": "Conditional formatting rule",
    "conditionalFormat.title": "Conditional formatting",
    "conditionalFormat.close": "Close",
    "conditionalFormat.rule": "Format cells if",
    "conditionalFormat.ruleFamily": "Rule family",
    "conditionalFormat.applyToRange": "Apply to range",
    "conditionalFormat.applyScope": "Apply rule to",
    "conditionalFormat.applyScopeSelection": "Selected cells",
    "conditionalFormat.applyScopePivotValues": "All cells showing {{measure}} values in {{pivot}}",
    "conditionalFormat.invalidRange": "Enter a valid range",
    "conditionalFormat.invalidNumberOperand": "Enter a number or valid formula",
    "conditionalFormat.invalidTextOperand": "Enter text or a valid formula",
    "conditionalFormat.invalidDateOperand": "Enter a date or valid formula",
    "conditionalFormat.invalidFormula": "Enter a valid formula",
    "conditionalFormat.operator": "Condition",
    "conditionalFormat.greaterThan": "Greater than",
    "conditionalFormat.greaterThanOrEqual": "Greater than or equal to",
    "conditionalFormat.lessThan": "Less than",
    "conditionalFormat.lessThanOrEqual": "Less than or equal to",
    "conditionalFormat.equalTo": "Equal to",
    "conditionalFormat.notEqualTo": "Not equal to",
    "conditionalFormat.between": "Between",
    "conditionalFormat.notBetween": "Not between",
    "conditionalFormat.textContains": "Text contains",
    "conditionalFormat.textDoesNotContain": "Text does not contain",
    "conditionalFormat.textBeginsWith": "Text starts with",
    "conditionalFormat.textEndsWith": "Text ends with",
    "conditionalFormat.textEqualTo": "Text is exactly",
    "conditionalFormat.blank": "Is empty",
    "conditionalFormat.nonBlank": "Is not empty",
    "conditionalFormat.error": "Errors",
    "conditionalFormat.nonError": "No errors",
    "conditionalFormat.duplicateValues": "Duplicate values",
    "conditionalFormat.uniqueValues": "Unique values",
    "conditionalFormat.colorScale": "Color scale",
    "conditionalFormat.dataBar": "Data bar",
    "conditionalFormat.topRankedValues": "Top values",
    "conditionalFormat.bottomRankedValues": "Bottom values",
    "conditionalFormat.aboveAverage": "Above average",
    "conditionalFormat.belowAverage": "Below average",
    "conditionalFormat.atOrAboveAverage": "At or above average",
    "conditionalFormat.atOrBelowAverage": "At or below average",
    "conditionalFormat.customFormula": "Custom formula is",
    "conditionalFormat.dateIs": "Date is",
    "conditionalFormat.dateBefore": "Date is before",
    "conditionalFormat.dateOnOrBefore": "Date is on or before",
    "conditionalFormat.dateAfter": "Date is after",
    "conditionalFormat.dateOnOrAfter": "Date is on or after",
    "conditionalFormat.today": "Date is today",
    "conditionalFormat.yesterday": "Date is yesterday",
    "conditionalFormat.tomorrow": "Date is tomorrow",
    "conditionalFormat.last7Days": "In the last 7 days",
    "conditionalFormat.lastWeek": "Last week",
    "conditionalFormat.thisWeek": "This week",
    "conditionalFormat.nextWeek": "Next week",
    "conditionalFormat.lastMonth": "Last month",
    "conditionalFormat.thisMonth": "This month",
    "conditionalFormat.nextMonth": "Next month",
    "conditionalFormat.numberRules": "Numbers",
    "conditionalFormat.textRules": "Text",
    "conditionalFormat.dateRules": "Dates",
    "conditionalFormat.specialRules": "Cell state",
    "conditionalFormat.visualRules": "Visual",
    "conditionalFormat.blankRules": "Empty cells",
    "conditionalFormat.errorRules": "Errors",
    "conditionalFormat.duplicateRules": "Duplicates",
    "conditionalFormat.rankedRules": "Top / bottom",
    "conditionalFormat.averageRules": "Average",
    "conditionalFormat.rankedAverageRules": "Top / bottom & average",
    "conditionalFormat.colorScaleRules": "Color scales",
    "conditionalFormat.dataBarRules": "Data bars",
    "conditionalFormat.formulaRules": "Formula",
    "conditionalFormat.threshold": "Threshold",
    "conditionalFormat.threshold2": "Second threshold",
    "conditionalFormat.textValue": "Text",
    "conditionalFormat.dateValue": "Date",
    "conditionalFormat.formulaValue": "Formula",
    "conditionalFormat.rankedValue": "Value",
    "conditionalFormat.rankMode": "Mode",
    "conditionalFormat.rankModeItems": "Items",
    "conditionalFormat.rankModePercent": "%",
    "conditionalFormat.fillColor": "Fill color",
    "conditionalFormat.textColor": "Text color",
    "conditionalFormat.formatToolbar": "Formatting",
    "conditionalFormat.textStyle": "Text style",
    "conditionalFormat.bold": "Bold",
    "conditionalFormat.italic": "Italic",
    "conditionalFormat.underline": "Underline",
    "conditionalFormat.strikethrough": "Strikethrough",
    "conditionalFormat.styleRequired": "Choose at least one style.",
    "conditionalFormat.stopIfTrue": "Stop if true",
    "conditionalFormat.minColor": "Min color",
    "conditionalFormat.midColor": "Mid color",
    "conditionalFormat.maxColor": "Max color",
    "conditionalFormat.barColor": "Bar color",
    "conditionalFormat.negativeBarColor": "Negative color",
    "conditionalFormat.axisColor": "Axis color",
    "conditionalFormat.showValue": "Show value",
    "conditionalFormat.minValue": "Min value",
    "conditionalFormat.midValue": "Midpoint value",
    "conditionalFormat.maxValue": "Max value",
    "conditionalFormat.minValueType": "Min value type",
    "conditionalFormat.midValueType": "Midpoint value type",
    "conditionalFormat.maxValueType": "Max value type",
    "conditionalFormat.stopAutomaticMin": "Lowest value",
    "conditionalFormat.stopAutomaticMid": "Midpoint",
    "conditionalFormat.stopAutomaticMax": "Highest value",
    "conditionalFormat.stopNumber": "Number",
    "conditionalFormat.stopPercent": "Percent",
    "conditionalFormat.stopPercentile": "Percentile",
    "conditionalFormat.stopFormula": "Formula",
    "conditionalFormat.colorScaleStops": "Color scale stops",
    "conditionalFormat.twoColorScale": "2-color",
    "conditionalFormat.threeColorScale": "3-color",
    "conditionalFormat.preview": "Preview",
    "conditionalFormat.cancel": "Cancel",
    "conditionalFormat.apply": "Apply",
    "conditionalFormat.rules": "Rules",
    "conditionalFormat.ruleScope": "Show formatting rules for",
    "conditionalFormat.ruleScopeSelection": "Current selection",
    "conditionalFormat.ruleScopeWorksheet": "This worksheet",
    "conditionalFormat.newRule": "New rule",
    "conditionalFormat.createFirstRule": "Create first rule",
    "conditionalFormat.editRule": "Edit rule",
    "conditionalFormat.noRules": "No conditional format rules",
    "conditionalFormat.noRulesForSelection": "No conditional format rules for the current selection",
    "conditionalFormat.addRule": "Add rule",
    "conditionalFormat.saveRule": "Save rule",
    "conditionalFormat.cancelEdit": "Cancel edit",
    "conditionalFormat.ruleSummary": "Greater than {{value}}",
    "conditionalFormat.ruleSummary.greaterThan": "Greater than {{value}}",
    "conditionalFormat.ruleSummary.greaterThanOrEqual": "Greater than or equal to {{value}}",
    "conditionalFormat.ruleSummary.lessThan": "Less than {{value}}",
    "conditionalFormat.ruleSummary.lessThanOrEqual": "Less than or equal to {{value}}",
    "conditionalFormat.ruleSummary.equalTo": "Equal to {{value}}",
    "conditionalFormat.ruleSummary.notEqualTo": "Not equal to {{value}}",
    "conditionalFormat.ruleSummary.between": "Between {{value}} and {{value2}}",
    "conditionalFormat.ruleSummary.notBetween": "Not between {{value}} and {{value2}}",
    "conditionalFormat.ruleSummary.textContains": "Text contains {{value}}",
    "conditionalFormat.ruleSummary.textDoesNotContain": "Text does not contain {{value}}",
    "conditionalFormat.ruleSummary.textBeginsWith": "Text starts with {{value}}",
    "conditionalFormat.ruleSummary.textEndsWith": "Text ends with {{value}}",
    "conditionalFormat.ruleSummary.textEqualTo": "Text is exactly {{value}}",
    "conditionalFormat.ruleSummary.blank": "Is empty",
    "conditionalFormat.ruleSummary.nonBlank": "Is not empty",
    "conditionalFormat.ruleSummary.error": "Errors",
    "conditionalFormat.ruleSummary.nonError": "No errors",
    "conditionalFormat.ruleSummary.duplicateValues": "Duplicate values",
    "conditionalFormat.ruleSummary.uniqueValues": "Unique values",
    "conditionalFormat.ruleSummary.colorScale": "Color scale",
    "conditionalFormat.ruleSummary.dataBar": "Data bar",
    "conditionalFormat.ruleSummary.topRankedCount": "Top {{value}} items",
    "conditionalFormat.ruleSummary.bottomRankedCount": "Bottom {{value}} items",
    "conditionalFormat.ruleSummary.topRankedPercent": "Top {{value}}%",
    "conditionalFormat.ruleSummary.bottomRankedPercent": "Bottom {{value}}%",
    "conditionalFormat.ruleSummary.aboveAverage": "Above average",
    "conditionalFormat.ruleSummary.belowAverage": "Below average",
    "conditionalFormat.ruleSummary.atOrAboveAverage": "At or above average",
    "conditionalFormat.ruleSummary.atOrBelowAverage": "At or below average",
    "conditionalFormat.ruleSummary.customFormula": "Formula {{formula}}",
    "conditionalFormat.ruleSummary.dateIs": "Date is {{value}}",
    "conditionalFormat.ruleSummary.dateBefore": "Date before {{value}}",
    "conditionalFormat.ruleSummary.dateOnOrBefore": "Date on or before {{value}}",
    "conditionalFormat.ruleSummary.dateAfter": "Date after {{value}}",
    "conditionalFormat.ruleSummary.dateOnOrAfter": "Date on or after {{value}}",
    "conditionalFormat.ruleSummary.today": "Date is today",
    "conditionalFormat.ruleSummary.yesterday": "Date is yesterday",
    "conditionalFormat.ruleSummary.tomorrow": "Date is tomorrow",
    "conditionalFormat.ruleSummary.last7Days": "In the last 7 days",
    "conditionalFormat.ruleSummary.lastWeek": "Last week",
    "conditionalFormat.ruleSummary.thisWeek": "This week",
    "conditionalFormat.ruleSummary.nextWeek": "Next week",
    "conditionalFormat.ruleSummary.lastMonth": "Last month",
    "conditionalFormat.ruleSummary.thisMonth": "This month",
    "conditionalFormat.ruleSummary.nextMonth": "Next month",
    "conditionalFormat.rangeLabel": "Range {{range}}",
    "conditionalFormat.pivotScopeRuleLabel": "{{pivot}} · all {{measure}} values",
    "conditionalFormat.editRuleAction": "Edit rule {{summary}}",
    "conditionalFormat.duplicateRuleAction": "Duplicate rule {{summary}}",
    "conditionalFormat.deleteRuleAction": "Delete rule {{summary}}",
    "conditionalFormat.moveRuleUpAction": "Move rule up {{summary}}",
    "conditionalFormat.moveRuleDownAction": "Move rule down {{summary}}",
    "conditionalFormat.ruleActions": "Rule actions",
    "conditionalFormat.clearSelectedRules": "Clear rules from selected range",
    "conditionalFormat.clearAllRules": "Clear all rules on this sheet",
    "conditionalFormat.clearAllRulesConfirm": "Clear all conditional format rules on this sheet?",
    "sheet.add": "Add sheet",
    "sheet.deleteConfirm": "Delete \"{{name}}\"?",
    "sheet.allSheets": "All sheets",
    "sheet.tabs": "Worksheets",
    "sheet.actions": "Sheet actions",
    "sheet.rename": "Rename sheet",
    "sheet.duplicate": "Duplicate sheet",
    "sheet.tabColor": "Tab color…",
    "sheet.tabColorTitle": "Worksheet tab color",
    "sheet.tabColorDescription": "Choose a tab color for “{{name}}”.",
    "sheet.tabColorPalette": "Tab color palette",
    "sheet.tabColorNone": "No tab color",
    "sheet.tabColorCustom": "Custom color",
    "sheet.tabColorSwatch": "Tab color {{color}}",
    "sheet.tabColorApply": "Apply",
    "sheet.tabColorFailed": "The worksheet tab color could not be changed.",
    "sheet.hide": "Hide sheet",
    "sheet.unhide": "Unhide",
    "sheet.unhideMenu": "Unhide sheet…",
    "sheet.unhideTitle": "Unhide worksheet",
    "sheet.unhideDescription": "Choose a hidden worksheet to show again.",
    "sheet.unhideSelection": "Hidden worksheet",
    "sheet.unhideFailed": "The worksheet could not be unhidden.",
    "sheet.moveOrCopy": "Move or copy…",
    "sheet.moveLeft": "Move sheet left",
    "sheet.moveRight": "Move sheet right",
    "sheet.moveCopyTitle": "Move or Copy",
    "sheet.moveCopyDescription": "Choose where to place “{{name}}”.",
    "sheet.moveCopyPosition": "Position",
    "sheet.moveCopyBefore": "Before {{name}}",
    "sheet.moveCopyEnd": "Move to end",
    "sheet.createCopy": "Create a copy",
    "sheet.moveCopyFailed": "The worksheet could not be moved or copied to that position.",
    "sheet.move": "Move",
    "sheet.copy": "Copy",
    "sheet.delete": "Delete sheet",
    "sheet.deleteTitle": "Delete worksheet?",
    "sheet.deleteDescription": "\"{{name}}\" and its data will be permanently removed.",
    "sheet.cancel": "Cancel",
    "sheet.scrollLeft": "Scroll sheet tabs left",
    "sheet.scrollRight": "Scroll sheet tabs right",
    "sheet.keyboardHint": "Use Left and Right Arrow to switch sheets, F2 to rename, and Shift+F10 for sheet actions",
    "status.ready": "Ready",
    "status.edit": "Edit",
    "status.selectionTooLarge": "Selection too large to summarize",
    "status.countNonBlank": "Count Nonblank",
    "status.countNumbers": "Count Numbers",
    "status.average": "Average",
    "status.sum": "Sum",
    "status.minimum": "Minimum",
    "status.maximum": "Maximum",
    "status.calculationPicker": "Choose primary calculation",
    "status.primaryCalculation": "Primary calculation",
    "status.shownSummaries": "Shown summaries",
    "status.zoomControls": "Zoom controls",
    "status.zoomIn": "Zoom in",
    "status.zoomOut": "Zoom out",
    "status.zoomSlider": "Sheet zoom",
    "status.resetZoom": "Reset zoom to 100%",
    "autocomplete.function": "Function",
    "autocomplete.name": "Name",
    "autocomplete.table": "Table",
    "autocomplete.column": "Column",
    "autocomplete.reference": "Reference",
    "autocomplete.suggestions": "Formula suggestions",
    "signature.options": "Argument options",
    "signature.option.ignoreHiddenRows": "ignore hidden rows",
    "contextMenu.cellActions": "Cell actions",
    "contextMenu.rowActions": "Row actions",
    "contextMenu.columnActions": "Column actions",
    "contextMenu.clearContent": "Clear content",
    "contextMenu.clearFormatting": "Clear formatting",
    "contextMenu.clearAll": "Clear all",
    "contextMenu.insertCopiedCells": "Insert copied cells",
    "contextMenu.insertCutCells": "Insert cut cells",
    "contextMenu.createFilter": "Create filter",
    "contextMenu.groupPivotItems": "Group",
    "contextMenu.showPivotDetails": "Show Details",
    "contextMenu.selectPivotTable": "Select",
    "contextMenu.selectPivotTableOptions": "PivotTable selection",
    "contextMenu.selectEntirePivotTable": "Entire PivotTable",
    "contextMenu.selectPivotTableLabels": "Labels",
    "contextMenu.selectPivotTableValues": "Values",
    "contextMenu.filterByCellValue": "Filter by cell value",
    "contextMenu.clearFilter": "Clear filter",
    "contextMenu.ungroupPivotItems": "Ungroup",
    "contextMenu.hideRows": "Hide rows",
    "contextMenu.groupRows": "Group rows",
    "contextMenu.ungroupRows": "Ungroup rows",
    "contextMenu.showHiddenRows": "Show hidden rows",
    "contextMenu.insertRowsAbove": "Insert rows above",
    "contextMenu.insertRowsBelow": "Insert rows below",
    "contextMenu.deleteRows": "Delete rows",
    "contextMenu.table": "Table",
    "contextMenu.tableOptions": "Table options",
    "contextMenu.hideColumns": "Hide columns",
    "contextMenu.groupColumns": "Group columns",
    "contextMenu.ungroupColumns": "Ungroup columns",
    "contextMenu.showHiddenColumns": "Show hidden columns",
    "contextMenu.insertColumnsLeft": "Insert columns left",
    "contextMenu.insertColumnsRight": "Insert columns right",
    "contextMenu.deleteColumns": "Delete columns",
    "outline.collapseRows": "Collapse rows {{start}}–{{end}}",
    "outline.expandRows": "Expand rows {{start}}–{{end}}",
    "outline.collapseColumns": "Collapse columns {{start}}–{{end}}",
    "outline.expandColumns": "Expand columns {{start}}–{{end}}",
    "outline.showRowLevel": "Show row outline level {{level}}",
    "outline.showColumnLevel": "Show column outline level {{level}}",
    "filterMenu.options": "Filter options",
    "filterMenu.optionsForColumn": "Filter {{label}}",
    "filterMenu.columnButton": "Filter {{label}}",
    "filterMenu.blanks": "(Blanks)",
    "filterMenu.noValues": "No values",
    "filterMenu.searchLabel": "Search values for {{label}}",
    "filterMenu.searchPlaceholder": "Search values",
    "filterMenu.sortAscending": "Ascending",
    "filterMenu.sortDescending": "Descending",
    "filterMenu.sortSection": "Sort",
    "filterMenu.filterSection": "Filter",
    "filterMenu.byColor": "By color:",
    "filterMenu.cellColor": "Cell Color",
    "filterMenu.textColor": "Text Color",
    "filterMenu.sortColorChoices": "Sort by color",
    "filterMenu.filterColorChoices": "Filter by color",
    "filterMenu.cellColorChoices": "Cell color choices",
    "filterMenu.textColorChoices": "Text color choices",
    "filterMenu.sortByColorOption": "Sort by {{kind}} {{color}}",
    "filterMenu.filterByColorOption": "Use {{kind}} {{color}}",
    "filterMenu.chooseOne": "Choose One",
    "filterMenu.valuePlaceholder": "Value",
    "filterMenu.datePlaceholder": "Date",
    "filterMenu.and": "And",
    "filterMenu.or": "Or",
    "filterMenu.autoApply": "Auto Apply",
    "filterMenu.applyFilter": "Apply Filter",
    "filterMenu.clearFilter": "Clear Filter",
    "filterMenu.selectAllCheckbox": "(Select All)",
    "filterMenu.equals": "Equals",
    "filterMenu.doesNotEqual": "Does Not Equal",
    "filterMenu.onDate": "On Date",
    "filterMenu.notOnDate": "Not On Date",
    "filterMenu.beforeDate": "Before",
    "filterMenu.onOrBeforeDate": "On Or Before",
    "filterMenu.afterDate": "After",
    "filterMenu.onOrAfterDate": "On Or After",
    "filterMenu.greaterThan": "Greater Than",
    "filterMenu.greaterThanOrEqual": "Greater Than Or Equal",
    "filterMenu.lessThan": "Less Than",
    "filterMenu.lessThanOrEqual": "Less Than Or Equal",
    "filterMenu.blank": "Blanks",
    "filterMenu.nonBlank": "Non Blanks",
    "filterMenu.beginsWith": "Begins With",
    "filterMenu.doesNotBeginWith": "Does Not Begin With",
    "filterMenu.endsWith": "Ends With",
    "filterMenu.doesNotEndWith": "Does Not End With",
    "filterMenu.contains": "Contains",
    "filterMenu.doesNotContain": "Does Not Contain",
    "filterMenu.operatorLabel": "Filter operator for {{label}}",
    "filterMenu.valueLabel": "Filter value for {{label}}",
    "filterMenu.autoApplyLabel": "Auto apply filter changes for {{label}}",
    "filterMenu.selectAll": "Select all",
    "filterMenu.clearSelection": "Clear",
    "filterMenu.cancel": "Cancel",
    "filterMenu.apply": "Apply",
    "filterMenu.selectionSummary": "{{selected}} of {{total}} selected",
    "filterMenu.allValuesShown": "All values will remain visible.",
    "filterMenu.filteredSelectionReady": "Apply to update the visible rows.",
    "filterMenu.noMatches": "No matching values",
    "common.autoCurrent": "Auto (currently {{value}})",
    "common.none": "none",
    "common.space": "space",
  },
  fr: {
    "language.auto": "Auto",
    "language.english": "Anglais",
    "language.french": "Français",
    "language.englishUnitedStates": "Anglais (États-Unis)",
    "language.frenchFrance": "Français (France)",
    "settings.title": "Paramètres",
    "settings.dialogLabel": "Paramètres globaux",
    "settings.close": "Fermer",
    "settings.locale": "Paramètres régionaux",
    "settings.displayLanguage": "Langue d'affichage",
    "settings.functionLanguage": "Langue des fonctions",
    "settings.defaultCurrency": "Devise par défaut",
    "settings.dateOrder": "Ordre des dates",
    "settings.decimalSeparator": "Séparateur décimal",
    "settings.thousandsSeparator": "Séparateur des milliers",
    "settings.separatorDefaultsHint": "Laissez les séparateurs vides pour suivre les valeurs par défaut du paramètre régional.",
    "settings.cancel": "Annuler",
    "settings.apply": "Appliquer",
    "goTo.dialogLabel": "Atteindre",
    "goTo.title": "Atteindre",
    "goTo.close": "Fermer",
    "goTo.referenceLabel": "Référence",
    "goTo.placeholder": "A1, Sheet2!B4 ou Sales",
    "goTo.recent": "Récent",
    "goTo.namedRanges": "Plages nommées",
    "goTo.special": "Spécial",
    "goTo.specialButton": "Spécial...",
    "goTo.specialDialogLabel": "Atteindre spécial",
    "goTo.specialTitle": "Atteindre spécial",
    "goTo.specialSelect": "Sélection",
    "goTo.specialOptions": "Options",
    "goTo.noSpecialOptions": "Aucune option pour cette sélection.",
    "goTo.currentRegion": "Zone active",
    "goTo.lastCell": "Dernière cellule",
    "goTo.blanks": "Cellules vides",
    "goTo.constants": "Constantes",
    "goTo.formulas": "Formules",
    "goTo.errors": "Erreurs",
    "goTo.comments": "Commentaires",
    "goTo.precedents": "Antécédents",
    "goTo.dependents": "Dépendants",
    "goTo.visibleCellsOnly": "Cellules visibles seulement",
    "goTo.objects": "Objets",
    "goTo.currentArray": "Matrice active",
    "goTo.conditionalFormats": "Formats conditionnels",
    "goTo.rowDifferences": "Différences par ligne",
    "goTo.dataValidation": "Validation des données",
    "goTo.columnDifferences": "Différences par colonne",
    "goTo.valueType.numbers": "Nombres",
    "goTo.valueType.text": "Texte",
    "goTo.valueType.logicals": "Logiques",
    "goTo.valueType.errors": "Erreurs",
    "goTo.ok": "OK",
    "goTo.cancel": "Annuler",
    "goTo.submit": "Atteindre",
    "goTo.empty": "Saisissez une référence de cellule, une plage ou un nom.",
    "goTo.invalidReference": "Cette référence n'est pas valide pour ce classeur.",
    "goTo.unknownName": "Aucune référence ou plage nommée correspondante.",
    "goTo.unknownSheet": "Aucune feuille correspondante.",
    "goTo.noCurrentRegion": "Aucune zone active autour de la cellule active.",
    "goTo.noUsedCell": "Cette feuille ne contient aucune cellule utilisée.",
    "goTo.noMatchingCells": "Aucune cellule correspondante trouvée.",
    "namedRanges.dialogLabel": "Gestionnaire de plages nommées",
    "namedRanges.title": "Gestionnaire de plages nommées",
    "namedRanges.description": "Créez des références réutilisables pour le classeur et les feuilles.",
    "namedRanges.close": "Fermer le gestionnaire de plages nommées",
    "namedRanges.definedNames": "Noms définis",
    "namedRanges.select": "Sélectionner",
    "namedRanges.filter": "Filtrer les noms",
    "namedRanges.filter.all": "Tous les noms",
    "namedRanges.filter.errors": "Noms avec erreurs",
    "namedRanges.filter.noErrors": "Noms sans erreur",
    "namedRanges.filter.worksheet": "Portée feuille",
    "namedRanges.filter.workbook": "Portée classeur",
    "namedRanges.filter.defined": "Noms définis",
    "namedRanges.filter.tables": "Noms de tableaux",
    "namedRanges.new": "Nouveau nom",
    "namedRanges.empty": "Aucune plage nommée.",
    "namedRanges.createTitle": "Créer une plage nommée",
    "namedRanges.editTitle": "Modifier la plage nommée",
    "namedRanges.name": "Nom",
    "namedRanges.scope": "Portée",
    "namedRanges.scope.workbook": "Classeur",
    "namedRanges.scope.worksheet": "Feuille",
    "namedRanges.reference": "Fait référence à",
    "namedRanges.value": "Valeur",
    "namedRanges.comment": "Commentaire",
    "namedRanges.pickReference": "Sélectionner la référence dans la feuille",
    "namedRanges.donePicking": "OK",
    "namedRanges.pickingHint": "Sélectionnez une cellule ou une plage dans n’importe quelle feuille, puis choisissez OK.",
    "namedRanges.cancelPicking": "Annuler",
    "namedRanges.generatedHint": "Ce nom est géré par un rapport généré et ne peut pas être modifié ici.",
    "namedRanges.tableHint": "Vous pouvez renommer ce tableau ici ; sa plage est gérée depuis les outils de tableau.",
    "namedRanges.delete": "Supprimer",
    "namedRanges.goTo": "Atteindre la plage",
    "namedRanges.cancel": "Fermer",
    "namedRanges.save": "Enregistrer",
    "namedRanges.error.duplicateName": "Un nom existe déjà dans cette portée.",
    "namedRanges.error.commentTooLong": "Les commentaires peuvent contenir au maximum 255 caractères.",
    "namedRanges.error.emptyName": "Saisissez un nom.",
    "namedRanges.error.emptyReference": "Saisissez une référence de cellule ou de plage.",
    "namedRanges.error.generatedRange": "Les noms générés ne peuvent pas être modifiés ici.",
    "namedRanges.error.invalidName": "Utilisez un nom commençant par une lettre ou un trait de soulignement, différent d’une référence de cellule.",
    "namedRanges.error.invalidReference": "Saisissez une référence de cellule ou de plage valide.",
    "namedRanges.error.notFound": "Cette plage nommée n’existe plus.",
    "namedRanges.error.scopeChangeNotAllowed": "La portée ne peut pas être modifiée après la création d’un nom.",
    "namedRanges.error.tableNameConflict": "Ce nom est déjà utilisé par un tableau.",
    "namedRanges.error.unknownSheet": "La feuille référencée n’existe pas.",
    "hyperlink.insert": "Lien",
    "hyperlink.createTitle": "Insérer un lien",
    "hyperlink.editTitle": "Modifier le lien",
    "hyperlink.open": "Ouvrir le lien",
    "hyperlink.remove": "Supprimer le lien",
    "hyperlink.targetType": "Créer un lien vers",
    "hyperlink.target.url": "Page web",
    "hyperlink.target.email": "Adresse e-mail",
    "hyperlink.target.sheet": "Feuille de calcul",
    "hyperlink.target.range": "Plage de cellules",
    "hyperlink.target.namedRange": "Plage nommée",
    "hyperlink.displayText": "Texte à afficher",
    "hyperlink.url": "URL",
    "hyperlink.address": "Adresse e-mail",
    "hyperlink.sheet": "Feuille de calcul",
    "hyperlink.reference": "Référence de cellule",
    "hyperlink.namedRange": "Plage nommée",
    "hyperlink.tooltip": "Info-bulle (facultatif)",
    "hyperlink.save": "Enregistrer",
    "hyperlink.cancel": "Annuler",
    "hyperlink.error.editing": "Terminez d’abord la modification de la cellule active.",
    "hyperlink.error.invalidEmail": "Saisissez une adresse e-mail valide.",
    "hyperlink.error.invalidReference": "Saisissez une référence de cellule ou de plage valide.",
    "hyperlink.error.invalidUrl": "Saisissez une adresse web valide.",
    "hyperlink.error.missingTarget": "Choisissez une destination pour le lien.",
    "hyperlink.error.noHyperlink": "Cette cellule ne contient plus de lien.",
    "hyperlink.error.unknownName": "La plage nommée n’existe pas.",
    "hyperlink.error.unknownSheet": "La feuille référencée n’existe pas.",
    "hyperlink.error.unsafeProtocol": "Seuls les liens HTTP, HTTPS et e-mail peuvent être ouverts.",
    "hyperlink.error.writeRejected": "Le lien n’a pas pu être enregistré dans cette cellule.",
    "find.dialogLabel": "Rechercher",
    "find.replaceDialogLabel": "Remplacer",
    "find.title": "Rechercher",
    "find.replaceTitle": "Remplacer",
    "find.close": "Fermer",
    "find.tabFind": "Rechercher",
    "find.tabReplace": "Remplacer",
    "find.findWhat": "Rechercher",
    "find.replaceWith": "Remplacer par",
    "find.placeholder": "Texte ou nombre",
    "find.replacePlaceholder": "Remplacement",
    "find.options": "Options",
    "find.showOptions": "Options >>",
    "find.hideOptions": "<< Options",
    "find.within": "Dans",
    "find.sheet": "Feuille",
    "find.workbook": "Classeur",
    "find.search": "Rechercher",
    "find.byRows": "Par ligne",
    "find.byColumns": "Par colonne",
    "find.lookIn": "Regarder dans",
    "find.formulas": "Formules",
    "find.values": "Valeurs",
    "find.matchCase": "Respecter la casse",
    "find.matchEntireCell": "Totalité du contenu de la cellule",
    "find.findNext": "Suivant",
    "find.findAll": "Rechercher tout",
    "find.replace": "Remplacer",
    "find.replaceAll": "Remplacer tout",
    "find.empty": "Saisissez le texte à rechercher.",
    "find.noMatch": "Aucune cellule trouvée.",
    "find.dataValidation": "Remplacement refusé par la validation des données.",
    "find.writeRejected": "Le remplacement n'a pas pu être écrit.",
    "find.replacedCount": "{{count}} remplacement(s) effectué(s)",
    "find.resultCount": "{{count}} cellule(s) trouvée(s)",
    "find.results": "Résultats",
    "commandFinder.title": "Recherche de commandes",
    "commandFinder.open": "Rechercher des commandes",
    "commandFinder.placeholder": "Rechercher dans les menus et commandes",
    "commandFinder.noResults": "Aucune commande correspondante",
    "commandFinder.hintNavigate": "↑↓ Naviguer",
    "commandFinder.hintOpen": "Entrée pour exécuter",
    "commandFinder.closeConditionalFormatting": "Fermer la mise en forme conditionnelle",
    "commandFinder.category.edit": "Édition",
    "commandFinder.category.format": "Format",
    "commandFinder.category.data": "Données",
    "commandFinder.category.insert": "Insertion",
    "commandFinder.category.view": "Affichage",
    "commandFinder.category.tools": "Outils",
    "menu.menubar": "Menus de l’application",
    "menu.file": "Fichier",
    "menu.edit": "Édition",
    "menu.view": "Affichage",
    "menu.insert": "Insertion",
    "menu.format": "Format",
    "menu.data": "Données",
    "menu.download": "Télécharger",
    "menu.pageSetup": "Mise en page",
    "menu.findAndSelect": "Rechercher et sélectionner",
    "menu.fill": "Recopier",
    "menu.delete": "Supprimer",
    "menu.pasteSpecial": "Collage spécial",
    "menu.morePasteOptions": "Autres options de collage…",
    "menu.viewMode": "Mode d’affichage",
    "menu.show": "Afficher",
    "menu.freeze": "Figer",
    "menu.split": "Fractionner",
    "menu.zoom": "Zoom",
    "menu.cells": "Cellules",
    "menu.rows": "Lignes",
    "menu.columns": "Colonnes",
    "menu.functions": "Fonction",
    "menu.number": "Nombre",
    "menu.text": "Texte",
    "menu.fontSize": "Taille de police",
    "menu.mergeCells": "Fusionner les cellules",
    "menu.dataCleanup": "Nettoyage des données",
    "view.formulaBar": "Barre de formule",
    "view.formulas": "Afficher les formules",
    "view.headings": "En-têtes",
    "view.normal": "Normal",
    "view.pageLayout": "Mise en page",
    "view.pageBreakPreview": "Aperçu des sauts de page",
    "view.splitHorizontally": "Fractionner horizontalement",
    "view.splitVertically": "Fractionner verticalement",
    "view.removeSplit": "Supprimer le fractionnement",
    "file.newWorkbook": "Nouveau classeur",
    "file.openWorkbook": "Ouvrir un classeur",
    "file.saveCopy": "Enregistrer une copie",
    "file.downloadXlsx": "Télécharger au format XLSX",
    "file.openError.invalidJson": "Le fichier ne contient pas de JSON valide.",
    "file.openError.invalidEnvelope": "Le fichier n’est pas un classeur msheet.",
    "file.openError.invalidDocument": "Les données du classeur sont incomplètes ou non valides.",
    "file.openError.unsupportedVersion": "Ce classeur a été créé par une version plus récente et non prise en charge de msheet.",
    "file.openError.generic": "Impossible de lire le fichier.",
    "file.xlsx.compatibilityWarningDetail": "{{name}} ({{count}} avertissement(s) de compatibilité)",
    "file.xlsx.openError.emptyWorkbook": "Le fichier XLSX ne contient aucune feuille.",
    "file.xlsx.openError.fileTooLarge": "Le fichier XLSX dépasse les limites de sécurité prises en charge.",
    "file.xlsx.openError.invalidFile": "Le fichier n’est pas un classeur XLSX valide.",
    "file.xlsx.openError.generic": "Impossible de lire le classeur XLSX.",
    "print.command": "Imprimer",
    "print.title": "Paramètres d’impression",
    "print.dialogLabel": "Aperçu avant impression",
    "print.close": "Fermer l’aperçu avant impression",
    "print.print": "Imprimer",
    "print.pages": "{{count}} page(s)",
    "print.pageOf": "Page {{page}} sur {{count}}",
    "print.scope": "Imprimer",
    "print.scope.selection": "Cellules sélectionnées",
    "print.scope.activeSheet": "Feuille active",
    "print.scope.workbook": "Classeur entier",
    "print.orientation": "Orientation",
    "print.orientation.portrait": "Portrait",
    "print.orientation.landscape": "Paysage",
    "print.paperSize": "Format de papier",
    "print.paper.letter": "Lettre",
    "print.paper.legal": "Légal",
    "print.paper.tabloid": "Tabloïd",
    "print.paper.a3": "A3",
    "print.paper.a4": "A4",
    "print.paper.a5": "A5",
    "print.paper.custom": "Personnalisé",
    "print.widthMm": "Largeur (mm)",
    "print.heightMm": "Hauteur (mm)",
    "print.margins": "Marges",
    "print.margins.normal": "Normales",
    "print.margins.narrow": "Étroites",
    "print.margins.wide": "Larges",
    "print.margins.custom": "Personnalisées",
    "print.margin.top": "Haut",
    "print.margin.right": "Droite",
    "print.margin.bottom": "Bas",
    "print.margin.left": "Gauche",
    "print.scaling": "Échelle",
    "print.scaling.actual": "Taille réelle",
    "print.scaling.percentage": "Pourcentage personnalisé",
    "print.scaling.fitWidth": "Ajuster à la largeur",
    "print.scaling.fitHeight": "Ajuster à la hauteur",
    "print.scaling.fitPage": "Ajuster à la page",
    "print.gridlines": "Imprimer le quadrillage",
    "print.headings": "Imprimer les en-têtes de lignes et de colonnes",
    "print.activeSheetSettings": "La mise en page s’applique à la feuille active.",
    "print.area": "Zone d’impression",
    "print.area.automatic": "Automatique (cellules utilisées)",
    "print.area.set": "Définir la zone d’impression",
    "print.area.clear": "Effacer la zone d’impression",
    "print.breaks": "Sauts de page",
    "print.breaks.automatic": "Sauts automatiques uniquement",
    "print.breaks.insertRow": "Insérer un saut de ligne",
    "print.breaks.insertColumn": "Insérer un saut de colonne",
    "print.breaks.clear": "Effacer les sauts de page",
    "print.breaks.beforeRow": "Avant la ligne {{value}}",
    "print.breaks.beforeColumn": "Avant la colonne {{value}}",
    "print.breaks.moveRowPosition": "Déplacer le saut avant la ligne",
    "print.breaks.moveColumnPosition": "Déplacer le saut avant le numéro de colonne",
    "print.breaks.move": "Déplacer",
    "print.breaks.remove": "Supprimer",
    "print.breaks.rowIndicator": "Saut de ligne manuel",
    "print.breaks.columnIndicator": "Saut de colonne manuel",
    "print.titles": "Titres répétés",
    "print.titles.none": "Aucun",
    "print.titles.rows": "Lignes",
    "print.titles.columns": "Colonnes",
    "print.titles.setRows": "Utiliser les lignes sélectionnées",
    "print.titles.setColumns": "Utiliser les colonnes sélectionnées",
    "print.titles.clearRows": "Effacer les lignes",
    "print.titles.clearColumns": "Effacer les colonnes",
    "print.titles.clear": "Effacer les titres répétés",
    "print.headerFooter": "En-têtes et pieds de page",
    "print.headerFooter.header": "En-tête",
    "print.headerFooter.footer": "Pied de page",
    "print.headerFooter.left": "Gauche",
    "print.headerFooter.center": "Centre",
    "print.headerFooter.right": "Droite",
    "print.headerFooter.none": "Aucun",
    "print.headerFooter.customText": "Texte personnalisé",
    "print.headerFooter.customTextLabel": "Texte personnalisé {{location}} {{alignment}}",
    "print.headerFooter.pageNumber": "Numéro de page",
    "print.headerFooter.pageCount": "Nombre de pages",
    "print.headerFooter.workbookName": "Nom du classeur",
    "print.headerFooter.sheetName": "Nom de la feuille",
    "print.headerFooter.date": "Date",
    "print.headerFooter.time": "Heure",
    "print.headerFooter.clear": "Effacer les en-têtes et pieds de page",
    "print.headerFooter.clearAll": "Tout effacer",
    "print.warnings": "Avertissements d’impression",
    "print.warning.unsupportedObject": "{{name}} ne peut pas encore être imprimé ({{kind}}). Un avertissement apparaît dans l’aperçu.",
    "print.warning.clippedObject": "{{name}} dépasse la limite imprimable sur {{sheet}} et est tronqué.",
    "print.object.slicer": "segment",
    "print.object.timeline": "chronologie",
    "formulaBar.expand": "Développer la barre de formule",
    "formulaBar.collapse": "Réduire la barre de formule",
    "formulaBar.accept": "Valider la modification",
    "formulaBar.cancel": "Annuler la modification",
    "inspector.collapse": "Réduire l’inspecteur",
    "inspector.expand": "Développer l’inspecteur",
    "inspector.close": "Fermer l’inspecteur",
    "workbook.name": "Nom du classeur",
    "workbook.untitled": "Feuille de calcul sans titre",
    "workbook.rename": "Renommer {{name}}",
    "workbook.saving": "Enregistrement…",
    "workbook.savedLocally": "Enregistré localement",
    "workbook.saveError": "Échec de l’enregistrement",
    "feedback.calculationFailed": "Échec du calcul. Consultez le panneau actif pour plus de détails.",
    "feedback.copied": "Sélection copiée",
    "feedback.cut": "Sélection coupée",
    "feedback.exported": "{{detail}} exporté",
    "feedback.imported": "{{detail}} importé",
    "feedback.importFailed": "Échec de l’importation",
    "feedback.hyperlinkBlocked": "Ce lien a été bloqué, car sa destination n’est pas sûre.",
    "feedback.nativeOpened": "{{detail}} ouvert",
    "feedback.nativeOpenFailed": "Impossible d’ouvrir le classeur : {{detail}}",
    "feedback.nativeSaved": "Copie enregistrée sous {{detail}}",
    "feedback.pasted": "Sélection collée",
    "feedback.pasteFailed": "Collage refusé : {{detail}}",
    "feedback.saveFailed": "Les modifications n’ont pas pu être enregistrées localement",
    "feedback.sheetAdded": "Feuille ajoutée",
    "feedback.sheetCopied": "{{detail}} copiée",
    "feedback.sheetDeleted": "{{detail}} supprimée",
    "feedback.sheetHidden": "{{detail}} masquée",
    "feedback.sheetMoved": "{{detail}} déplacée",
    "feedback.sheetRenamed": "Feuille renommée en {{detail}}",
    "feedback.sheetTabColorCleared": "Couleur d’onglet effacée pour {{detail}}",
    "feedback.sheetTabColorSet": "Couleur d’onglet modifiée pour {{detail}}",
    "feedback.sheetUnhidden": "{{detail}} réaffichée",
    "feedback.workbookCreated": "Nouveau classeur créé",
    "feedback.xlsxExportFailed": "Impossible de créer la copie XLSX",
    "feedback.xlsxOpened": "{{detail}} ouvert",
    "feedback.xlsxOpenedWithWarnings": "{{detail}} ouvert",
    "feedback.xlsxOpenFailed": "Impossible d’ouvrir le classeur XLSX : {{detail}}",
    "feedback.xlsxSaved": "{{detail}} téléchargé",
    "feedback.xlsxSavedWithWarnings": "{{detail}} téléchargé",
    "feedback.compatibilityDetails": "Détails de compatibilité ({{count}})",
    "feedback.dismiss": "Fermer la notification",
    "createTable.dialogLabel": "Créer un tableau",
    "createTable.title": "Créer un tableau",
    "createTable.rangeQuestion": "Où se trouvent les données de votre tableau ?",
    "createTable.useCurrentSelection": "Utiliser la sélection actuelle",
    "createTable.hasHeaders": "Mon tableau comporte des en-têtes",
    "createTable.ok": "OK",
    "createTable.cancel": "Annuler",
    "createTable.empty": "Saisissez une plage de tableau.",
    "createTable.invalidReference": "Saisissez une plage valide pour ce classeur.",
    "createTable.invalidTableRange": "Cette plage ne peut pas être utilisée pour un tableau.",
    "dataValidation.dialogLabel": "Validation des données",
    "dataValidation.title": "Validation des données",
    "dataValidation.appliesTo": "S’applique à {{range}}",
    "dataValidation.source": "Source",
    "dataValidation.source.values": "Valeurs",
    "dataValidation.source.range": "Plage",
    "dataValidation.source.namedRange": "Plage nommée",
    "dataValidation.source.checkbox": "Case à cocher",
    "dataValidation.source.wholeNumber": "Nombre entier",
    "dataValidation.source.decimal": "Nombre décimal",
    "dataValidation.source.date": "Date",
    "dataValidation.source.time": "Heure",
    "dataValidation.source.textLength": "Longueur du texte",
    "dataValidation.source.customFormula": "Formule personnalisée",
    "dataValidation.checkboxLabel": "Case à cocher",
    "dataValidation.checkboxChecked": "Cochée",
    "dataValidation.checkboxUnchecked": "Décochée",
    "dataValidation.checkboxBlank": "Décochée (valeur vide)",
    "dataValidation.checkboxInvalid": "Valeur de case à cocher incorrecte",
    "dataValidation.booleanError": "Saisissez TRUE ou FALSE.",
    "dataValidation.booleanWarning": "Cette valeur n’est pas TRUE ou FALSE.",
    "dataValidation.wholeNumberError": "Saisissez un nombre entier qui respecte la règle de validation.",
    "dataValidation.wholeNumberWarning": "Cette valeur n’est pas un nombre entier autorisé par la règle de validation.",
    "dataValidation.decimalError": "Saisissez un nombre qui respecte la règle de validation.",
    "dataValidation.decimalWarning": "Cette valeur n’est pas autorisée par la règle de validation numérique.",
    "dataValidation.dateError": "Saisissez une date qui respecte la règle de validation.",
    "dataValidation.dateWarning": "Cette valeur n’est pas une date autorisée par la règle de validation.",
    "dataValidation.timeError": "Saisissez une heure qui respecte la règle de validation.",
    "dataValidation.timeWarning": "Cette valeur n’est pas une heure autorisée par la règle de validation.",
    "dataValidation.textLengthError": "Saisissez un texte dont la longueur respecte la règle de validation.",
    "dataValidation.textLengthWarning": "Ce texte ne respecte pas la règle de validation de longueur.",
    "dataValidation.customFormulaError": "Saisissez une valeur qui respecte la formule personnalisée.",
    "dataValidation.customFormulaWarning": "Cette valeur ne respecte pas la formule personnalisée.",
    "dataValidation.comparison": "Comparaison",
    "dataValidation.operator.equal": "Égal à",
    "dataValidation.operator.notEqual": "Différent de",
    "dataValidation.operator.greaterThan": "Supérieur à",
    "dataValidation.operator.lessThan": "Inférieur à",
    "dataValidation.operator.greaterThanOrEqual": "Supérieur ou égal à",
    "dataValidation.operator.lessThanOrEqual": "Inférieur ou égal à",
    "dataValidation.operator.between": "Entre",
    "dataValidation.operator.notBetween": "Pas entre",
    "dataValidation.numberValue": "Valeur",
    "dataValidation.numberMinimum": "Minimum",
    "dataValidation.numberMaximum": "Maximum",
    "dataValidation.invalidNumber": "Saisissez un nombre valide avec le format numérique du classeur.",
    "dataValidation.dateValue": "Date",
    "dataValidation.dateMinimum": "Date de début",
    "dataValidation.dateMaximum": "Date de fin",
    "dataValidation.invalidDate": "Saisissez une date valide avec le format du classeur, ou une formule.",
    "dataValidation.timeValue": "Heure",
    "dataValidation.timeMinimum": "Heure de début",
    "dataValidation.timeMaximum": "Heure de fin",
    "dataValidation.invalidTime": "Saisissez une heure valide, ou une formule.",
    "dataValidation.textLengthValue": "Longueur",
    "dataValidation.textLengthMinimum": "Longueur minimale",
    "dataValidation.textLengthMaximum": "Longueur maximale",
    "dataValidation.invalidTextLength": "Saisissez une longueur entière positive ou nulle, ou une formule.",
    "dataValidation.customFormula": "Formule",
    "dataValidation.customFormulaPlaceholder": "=A1>0",
    "dataValidation.invalidCustomFormula": "Saisissez une formule valide commençant par =.",
    "dataValidation.sourceSheet": "Feuille source",
    "dataValidation.sourceRange": "Plage source",
    "dataValidation.pickSourceRange": "Sélectionner la plage source dans la feuille",
    "dataValidation.pickFormulaReference": "Insérer une référence de formule depuis la feuille",
    "dataValidation.donePicking": "Terminé",
    "dataValidation.pickingHint": "Sélectionnez des cellules dans n’importe quelle feuille, puis choisissez Terminé. Appuyez sur Échap pour annuler.",
    "dataValidation.formulaPickingHint": "Sélectionnez une cellule ou une plage dans n’importe quelle feuille, puis choisissez Terminé. Appuyez sur Échap pour annuler.",
    "dataValidation.cancelPicking": "Annuler",
    "dataValidation.sourceNamedRange": "Plage nommée",
    "dataValidation.sourceChooseNamedRange": "Choisissez une plage nommée",
    "dataValidation.listValues": "Valeurs autorisées (une par ligne)",
    "dataValidation.listPlaceholder": "Nord\nSud\nOuest",
    "dataValidation.invalidBehavior": "Lorsque la valeur est invalide",
    "dataValidation.behavior.reject": "Refuser la saisie",
    "dataValidation.behavior.warn": "Avertir mais autoriser",
    "dataValidation.behavior.allow": "Autoriser la saisie",
    "dataValidation.allowBlank": "Autoriser les valeurs vides",
    "dataValidation.inputMessage": "Aide à la saisie (facultatif)",
    "dataValidation.errorMessage": "Message de valeur invalide (facultatif)",
    "dataValidation.invalidList": "Ajoutez au moins une valeur autorisée.",
    "dataValidation.invalidRange": "Saisissez une plage valide pour ce classeur.",
    "dataValidation.invalidNamedRange": "Choisissez une plage nommée existante.",
    "dataValidation.sourceError.missingSheet": "La feuille source de validation n’existe plus. Choisissez une autre plage.",
    "dataValidation.sourceError.missingNamedRange": "La plage nommée n’existe plus. Choisissez une autre plage nommée.",
    "dataValidation.sourceError.invalidRange": "La plage source de validation est incorrecte. Choisissez une plage valide.",
    "dataValidation.sourceError.deletedRange": "La plage source de validation a été supprimée. Choisissez une autre plage.",
    "dataValidation.sourceError.empty": "La source de validation est vide. Ajoutez une cellule non vide.",
    "dataValidation.sourceError.unresolved": "La source de validation n’a pas pu être résolue. Choisissez une autre source.",
    "dataValidation.applyFailed": "La règle de validation n’a pas pu être appliquée.",
    "dataValidation.clear": "Effacer la validation",
    "dataValidation.cancel": "Annuler",
    "dataValidation.apply": "Appliquer",
    "dataValidation.openDropdown": "Ouvrir la liste de validation",
    "dataValidation.dropdownLabel": "Valeurs autorisées",
    "pivotTable.dialogLabel": "Créer un tableau croisé dynamique",
    "pivotTable.title": "Créer un tableau croisé dynamique",
    "pivotTable.description": "Synthétisez le tableau ou la plage sélectionnée à un emplacement du classeur.",
    "pivotTable.source": "Source",
    "pivotTable.sourceUnavailable": "Aucune source valide sélectionnée",
    "pivotTable.destination": "Destination",
    "pivotTable.newWorksheet": "Nouvelle feuille",
    "pivotTable.existingWorksheet": "Feuille existante",
    "pivotTable.worksheet": "Feuille",
    "pivotTable.location": "Emplacement",
    "pivotTable.create": "Créer",
    "pivotTable.cancel": "Annuler",
    "pivotTable.moveDialogLabel": "Déplacer le tableau croisé dynamique",
    "pivotTable.moveTitle": "Déplacer le tableau croisé dynamique",
    "pivotTable.moveDescription": "Choisissez un nouvel emplacement de départ pour « {{name}} ».",
    "pivotTable.movePivotTable": "Déplacer le tableau croisé dynamique…",
    "pivotTable.move": "Déplacer",
    "pivotTable.duplicateDialogLabel": "Dupliquer le tableau croisé dynamique",
    "pivotTable.duplicateTitle": "Dupliquer le tableau croisé dynamique",
    "pivotTable.duplicateDescription": "Choisissez l'emplacement de départ d'une copie de « {{name}} ».",
    "pivotTable.duplicatePivotTable": "Dupliquer le tableau croisé dynamique…",
    "pivotTable.duplicate": "Dupliquer",
    "pivotTable.changeSourceDialogLabel": "Modifier la source de données du tableau croisé dynamique",
    "pivotTable.changeSourceTitle": "Modifier la source de données",
    "pivotTable.changeSourceDescription": "Choisissez la plage de feuille utilisée par « {{name}} ».",
    "pivotTable.changeSource": "Modifier la source de données…",
    "pivotTable.sourceWorksheet": "Feuille source",
    "pivotTable.sourceRange": "Plage source",
    "pivotTable.apply": "Appliquer",
    "pivotTable.noFields": "Aucun champ",
    "pivotTable.fieldListTitle": "Champs du tableau croisé dynamique",
    "pivotTable.gridSelectField": "Sélectionner {{label}} dans les champs du tableau croisé dynamique",
    "pivotTable.gridFieldMenuButton": "Ouvrir le menu du tableau croisé dynamique pour {{label}}",
    "pivotTable.gridFieldMenuTitle": "Menu du champ croisé dynamique pour {{label}}",
    "pivotTable.availableFields": "Champs disponibles",
    "pivotTable.searchFields": "Rechercher des champs",
    "pivotTable.toggleField": "Afficher ou masquer {{label}}",
    "pivotTable.noMatchingFields": "Aucun champ correspondant",
    "pivotTable.advancedOptions": "Disposition et style",
    "pivotTable.refreshing": "Actualisation du tableau croisé dynamique…",
    "slicer.insert": "Insérer un segment",
    "slicer.insertFor": "Insérer un segment pour {{name}}",
    "slicer.chooseField": "Choisir un champ",
    "slicer.items": "Éléments du segment {{label}}",
    "slicer.memberLabelOne": "{{label}}, 1 élément",
    "slicer.memberLabelMany": "{{label}}, {{count}} éléments",
    "slicer.allItems": "Tous les éléments",
    "slicer.filteredSummary": "{{selected}} sur {{total}} sélectionné(s)",
    "slicer.clearFilter": "Effacer le filtre du segment",
    "slicer.reportConnections": "Connexions de rapports",
    "slicer.incompatible": "Indisponible",
    "slicer.unavailable": "Les données du segment sont indisponibles.",
    "slicer.updating": "Mise à jour…",
    "slicer.updateFailed": "Impossible de mettre à jour le segment : {{message}}",
    "timeline.insert": "Insérer une chronologie",
    "timeline.insertFor": "Insérer une chronologie pour {{name}}",
    "timeline.chooseField": "Choisir un champ de date",
    "timeline.level": "Intervalle de chronologie",
    "timeline.level.year": "Années",
    "timeline.level.quarter": "Trimestres",
    "timeline.level.month": "Mois",
    "timeline.level.day": "Jours",
    "timeline.buckets": "Périodes de la chronologie {{label}}",
    "timeline.bucketLabelOne": "{{label}}, 1 élément",
    "timeline.bucketLabelMany": "{{label}}, {{count}} éléments",
    "timeline.rangeHint": "Maj-clic pour sélectionner une plage",
    "pivotChart.insert": "Insérer un graphique croisé dynamique",
    "pivotChart.editorTitle": "Graphique croisé dynamique",
    "pivotChart.field.filters": "Filtres",
    "pivotChart.field.axis": "Axe",
    "pivotChart.field.legend": "Légende",
    "pivotChart.field.values": "Valeurs",
    "pivotChart.openField": "Ouvrir {{label}} dans {{name}}",
    "pivotTable.grandTotals": "Totaux généraux",
    "pivotTable.grandTotals.rowsAndColumns": "Activés pour les lignes et les colonnes",
    "pivotTable.grandTotals.rowsOnly": "Activés pour les lignes uniquement",
    "pivotTable.grandTotals.columnsOnly": "Activés pour les colonnes uniquement",
    "pivotTable.grandTotals.off": "Désactivés pour les lignes et les colonnes",
    "pivotTable.reportLayout": "Disposition du rapport",
    "pivotTable.reportLayout.compact": "Afficher sous forme compacte",
    "pivotTable.reportLayout.outline": "Afficher sous forme hiérarchique",
    "pivotTable.reportLayout.tabular": "Afficher sous forme tabulaire",
    "pivotTable.style": "Style du tableau croisé dynamique",
    "pivotTable.style.none": "Aucun",
    "pivotTable.style.lightGreen": "Vert clair",
    "pivotTable.style.mediumGreen": "Vert moyen",
    "pivotTable.style.showRowHeaders": "En-têtes de lignes",
    "pivotTable.style.showColumnHeaders": "En-têtes de colonnes",
    "pivotTable.style.bandedRows": "Lignes à bandes",
    "pivotTable.style.bandedColumns": "Colonnes à bandes",
    "pivotTable.itemLabels": "Étiquettes d’éléments",
    "pivotTable.itemLabels.repeat": "Répéter toutes les étiquettes d’éléments",
    "pivotTable.itemLabels.doNotRepeat": "Ne pas répéter les étiquettes d’éléments",
    "pivotTable.expandMember": "Développer {{label}}",
    "pivotTable.collapseMember": "Réduire {{label}}",
    "pivotTable.subtotalsFor": "Sous-totaux pour {{label}}",
    "pivotTable.subtotal.none": "Aucun sous-total",
    "pivotTable.subtotal.automatic": "Sous-totaux automatiques",
    "pivotTable.showItemsWithNoData": "Afficher les éléments sans données",
    "pivotTable.showItemsWithNoDataFor": "Afficher les éléments sans données pour {{label}}",
    "pivotTable.dateGroupingFor": "Regrouper les dates pour {{label}}",
    "pivotTable.dateGrouping.none": "Ne pas regrouper",
    "pivotTable.dateGrouping.years": "Années",
    "pivotTable.dateGrouping.quarters": "Trimestres",
    "pivotTable.dateGrouping.months": "Mois",
    "pivotTable.dateGrouping.days": "Jours",
    "pivotTable.dateGrouping.yearsQuarters": "Années, trimestres",
    "pivotTable.dateGrouping.yearsMonths": "Années, mois",
    "pivotTable.dateGrouping.quartersMonths": "Trimestres, mois",
    "pivotTable.dateGrouping.yearsQuartersMonths": "Années, trimestres, mois",
    "pivotTable.dateGrouping.yearsMonthsDays": "Années, mois, jours",
    "pivotTable.dateGrouping.yearsQuartersMonthsDays": "Années, trimestres, mois, jours",
    "pivotTable.numericGroupingFor": "Regrouper les nombres pour {{label}}",
    "pivotTable.numericGrouping.open": "Regrouper les nombres…",
    "pivotTable.numericGrouping.active": "{{start}} à {{end}} par {{step}}",
    "pivotTable.numericGroupingTitle": "Regrouper les nombres pour {{label}}",
    "pivotTable.numericGroupingDescription": "Choisissez la première valeur, la dernière valeur et la taille d’intervalle des groupes.",
    "pivotTable.numericGrouping.start": "Début",
    "pivotTable.numericGrouping.end": "Fin",
    "pivotTable.numericGrouping.step": "Par",
    "pivotTable.numericGrouping.clear": "Effacer le regroupement",
    "pivotTable.manualGroupingFor": "Paramètres du regroupement manuel pour {{label}}",
    "pivotTable.manualGrouping.summary.one": "1 groupe · {{name}}",
    "pivotTable.manualGrouping.summary.many": "{{count}} groupes · {{name}}",
    "pivotTable.manualGroupingTitle": "Paramètres du regroupement manuel pour {{label}}",
    "pivotTable.manualGroupingDescription": "Renommez le champ regroupé et ses groupes sans modifier les éléments sources qu’ils contiennent.",
    "pivotTable.manualGrouping.fieldName": "Nom du champ regroupé",
    "pivotTable.manualGrouping.groupName": "Nom du groupe {{index}}",
    "pivotTable.manualGrouping.members": "Éléments",
    "pivotTable.area.filters": "Filtres",
    "pivotTable.area.columns": "Colonnes",
    "pivotTable.area.rows": "Lignes",
    "pivotTable.area.values": "Valeurs",
    "pivotTable.addTo": "Ajouter à…",
    "pivotTable.addAnotherValue": "Valeurs (ajouter une autre)",
    "pivotTable.addField": "Ajouter {{label}} au tableau croisé dynamique",
    "pivotTable.dragField": "Faire glisser {{label}}",
    "pivotTable.configureField": "Configurer {{label}}",
    "pivotTable.fieldActions": "Actions pour {{label}}",
    "pivotTable.dropInArea": "Déposer dans {{area}}",
    "pivotTable.dropNotAllowed": "Placement impossible ici",
    "pivotTable.moveTo": "Déplacer vers…",
    "pivotTable.moveField": "Déplacer {{label}} vers une autre zone",
    "pivotTable.remove": "Supprimer",
    "pivotTable.removeField": "Supprimer {{label}}",
    "pivotTable.moveUp": "Monter",
    "pivotTable.moveDown": "Descendre",
    "pivotTable.moveFieldUp": "Monter {{label}}",
    "pivotTable.moveFieldDown": "Descendre {{label}}",
    "pivotTable.summarizeField": "Synthétiser {{label}} par",
    "pivotTable.valueFieldSettings": "Paramètres du champ de valeurs",
    "pivotTable.valueFieldSettingsFor": "Paramètres du champ de valeurs pour {{label}}",
    "pivotTable.valueFieldSettingsDescription": "Définissez le calcul, le nom et le format numérique affichés pour ce champ de valeurs dans le rapport.",
    "pivotTable.customName": "Nom personnalisé",
    "pivotTable.showValuesAs": "Afficher les valeurs en",
    "pivotTable.showValuesAs.normal": "Aucun calcul",
    "pivotTable.showValuesAs.percentOfGrandTotal": "% du total général",
    "pivotTable.showValuesAs.percentOfRowTotal": "% du total de la ligne",
    "pivotTable.showValuesAs.percentOfColumnTotal": "% du total de la colonne",
    "pivotTable.showValuesAs.percentOfParentRowTotal": "% du total de la ligne parente",
    "pivotTable.showValuesAs.percentOfParentColumnTotal": "% du total de la colonne parente",
    "pivotTable.showValuesAs.differenceFrom": "Différence par rapport à",
    "pivotTable.showValuesAs.percentDifferenceFrom": "% de différence par rapport à",
    "pivotTable.showValuesAs.runningTotal": "Total cumulé",
    "pivotTable.showValuesAs.percentRunningTotal": "% du total cumulé",
    "pivotTable.showValuesAs.rankSmallestToLargest": "Rang du plus petit au plus grand",
    "pivotTable.showValuesAs.rankLargestToSmallest": "Rang du plus grand au plus petit",
    "pivotTable.baseField": "Champ de base",
    "pivotTable.baseItem": "Élément de base",
    "pivotTable.baseItem.previous": "(précédent)",
    "pivotTable.baseItem.next": "(suivant)",
    "pivotTable.baseItem.blank": "(vide)",
    "pivotTable.save": "Enregistrer",
    "pivotTable.aggregation.sum": "Somme",
    "pivotTable.aggregation.count": "Nombre",
    "pivotTable.aggregation.countNumbers": "Nombre de valeurs numériques",
    "pivotTable.aggregation.average": "Moyenne",
    "pivotTable.aggregation.min": "Minimum",
    "pivotTable.aggregation.max": "Maximum",
    "pivotTable.sortField": "Trier {{label}}",
    "pivotTable.sort.none": "Ordre de la source",
    "pivotTable.sort.labelAscending": "Libellé — croissant",
    "pivotTable.sort.labelDescending": "Libellé — décroissant",
    "pivotTable.sort.valueAscending": "{{measure}} — du plus petit au plus grand",
    "pivotTable.sort.valueDescending": "{{measure}} — du plus grand au plus petit",
    "pivotTable.sort": "Trier",
    "pivotTable.sortBy": "Trier par",
    "pivotTable.sortAscending": "Croissant",
    "pivotTable.sortDescending": "Décroissant",
    "pivotTable.filter": "Filtrer",
    "pivotTable.filterByLabel": "Par étiquette",
    "pivotTable.filterByValue": "Par valeur",
    "pivotTable.filterChooseOne": "Choisir",
    "pivotTable.labelFilters": "Filtres d’étiquette…",
    "pivotTable.clearLabelFilter": "Effacer le filtre d’étiquette",
    "pivotTable.valueFilters": "Filtres de valeurs…",
    "pivotTable.top10Filter": "10 premiers…",
    "pivotTable.clearFieldFilter": "Effacer le filtre de « {{label}} »",
    "pivotTable.filterField": "Filtrer {{label}}",
    "pivotTable.filterTitle": "Filtrer {{label}}",
    "pivotTable.filterSearch": "Rechercher dans les valeurs de {{label}}",
    "pivotTable.filterSearchPlaceholder": "Rechercher des valeurs",
    "pivotTable.filterSelectAll": "Tout sélectionner",
    "pivotTable.filterBlank": "(Vide)",
    "pivotTable.filterEmptyString": "(Chaîne vide)",
    "pivotTable.filterNoMatches": "Aucune valeur correspondante",
    "pivotTable.filterSelected": "{{selected}} sur {{total}} sélectionné(s)",
    "pivotTable.filterClear": "Effacer le filtre",
    "pivotTable.filterCancel": "Annuler",
    "pivotTable.filterApply": "Appliquer",
    "pivotTable.labelFilterField": "Filtre d’étiquette {{label}}",
    "pivotTable.labelFilterTitle": "Filtre d’étiquette pour {{label}}",
    "pivotTable.labelFilterDescription": "Affichez les éléments de l’axe dont les étiquettes correspondent à cette condition.",
    "pivotTable.labelFilterOperator": "Condition",
    "pivotTable.labelFilterValue": "Valeur",
    "pivotTable.labelFilter.equals": "Est égal à",
    "pivotTable.labelFilter.notEquals": "N’est pas égal à",
    "pivotTable.labelFilter.beginsWith": "Commence par",
    "pivotTable.labelFilter.endsWith": "Se termine par",
    "pivotTable.labelFilter.contains": "Contient",
    "pivotTable.labelFilter.doesNotContain": "Ne contient pas",
    "pivotTable.activeFilterConditions": "Conditions de filtre actives",
    "pivotTable.labelFilterActiveSummary": "Étiquette : {{operator}} « {{value}} »",
    "pivotTable.valueFilterTitle": "Filtre de valeurs pour {{label}}",
    "pivotTable.valueFilterDescription": "Affichez les éléments de l’axe dont la valeur agrégée correspond à cette condition.",
    "pivotTable.valueFilterMeasure": "Champ de valeurs",
    "pivotTable.valueFilterOperator": "Condition",
    "pivotTable.valueFilterValue": "Valeur",
    "pivotTable.valueFilterMinimum": "Minimum",
    "pivotTable.valueFilterMaximum": "Maximum",
    "pivotTable.valueFilter.equals": "Est égal à",
    "pivotTable.valueFilter.notEquals": "N’est pas égal à",
    "pivotTable.valueFilter.greaterThan": "Est supérieur à",
    "pivotTable.valueFilter.greaterThanOrEqual": "Est supérieur ou égal à",
    "pivotTable.valueFilter.lessThan": "Est inférieur à",
    "pivotTable.valueFilter.lessThanOrEqual": "Est inférieur ou égal à",
    "pivotTable.valueFilter.between": "Est compris entre",
    "pivotTable.valueFilter.notBetween": "N’est pas compris entre",
    "pivotTable.valueFilterActiveSummary": "Valeur : {{measure}} · {{operator}} {{value}}",
    "pivotTable.valueFilterRangeActiveSummary": "Valeur : {{measure}} · {{operator}} {{value}} et {{secondValue}}",
    "pivotTable.rankFilterTitle": "Filtre des 10 premiers pour {{label}}",
    "pivotTable.rankFilterDescription": "Conservez les éléments les plus élevés ou les plus faibles selon une valeur agrégée.",
    "pivotTable.rankFilterShow": "Afficher",
    "pivotTable.rankFilterDirection": "Premiers ou derniers",
    "pivotTable.rankFilterCount": "Nombre d’éléments",
    "pivotTable.rankFilterItems": "Éléments",
    "pivotTable.rankFilterBy": "Par champ de valeurs",
    "pivotTable.rankFilterMeasure": "Champ de valeurs",
    "pivotTable.rankFilter.top": "Premiers",
    "pivotTable.rankFilter.bottom": "Derniers",
    "pivotTable.rankFilterSummary": "{{direction}} {{count}} éléments · {{measure}}",
    "pivotTable.rankFilterActiveSummary": "Classement : {{direction}} {{count}} éléments · {{measure}}",
    "pivotTable.commands": "Actions du tableau croisé dynamique",
    "pivotTable.refresh": "Actualiser",
    "pivotTable.refreshAll": "Tout actualiser",
    "pivotTable.refreshAutomatically": "Actualiser automatiquement lorsque la source change",
    "pivotTable.delete": "Supprimer le tableau croisé dynamique",
    "pivotTable.deleteConfirm": "Supprimer « {{name}} » ? Vous pouvez annuler cette action.",
    "pivotTable.error.editing": "Terminez la modification de la cellule avant de créer un tableau croisé dynamique.",
    "pivotTable.error.invalidSelection": "Sélectionnez un seul tableau ou une seule plage continue.",
    "pivotTable.error.emptySource": "La source sélectionnée ne contient aucune ligne de données.",
    "pivotTable.error.invalidSource": "La source sélectionnée doit avoir des en-têtes de colonne valides et uniques.",
    "pivotTable.error.invalidDestination": "Choisissez une feuille et saisissez une cellule valide, par exemple E1.",
    "pivotTable.error.creationFailed": "Le tableau croisé dynamique n'a pas pu être créé à sa destination.",
    "pivotTable.error.minimumMeasure": "Un tableau croisé dynamique doit conserver au moins une valeur.",
    "pivotTable.error.duplicatePlacement": "Ce champ se trouve déjà dans la zone sélectionnée.",
    "pivotTable.error.invalidCaption": "Saisissez un nom de champ de valeurs comprenant entre 1 et 255 caractères.",
    "pivotTable.error.duplicateCaption": "Utilisez un nom de champ de valeurs unique.",
    "pivotTable.error.invalidNumberFormat": "Saisissez un format numérique ne dépassant pas 255 caractères.",
    "pivotTable.error.invalidLabelFilter": "Saisissez un texte de filtre d’étiquette comprenant entre 1 et 255 caractères.",
    "pivotTable.error.invalidValueFilter": "Saisissez des valeurs numériques valides. Pour une plage, le minimum ne peut pas dépasser le maximum.",
    "pivotTable.error.invalidRankFilter": "Saisissez un nombre entier d’éléments compris entre 1 et 1000 et choisissez un champ de valeurs.",
    "pivotTable.error.invalidSubtotal": "Choisissez une option de sous-total valide pour un champ de ligne ou de colonne.",
    "pivotTable.error.invalidDateGrouping": "Choisissez un regroupement calendaire valide pour un champ de date placé dans Lignes ou Colonnes.",
    "pivotTable.error.invalidNumericGrouping": "Saisissez des nombres valides avec un début inférieur à la fin et un intervalle supérieur à zéro.",
    "pivotTable.error.invalidManualGrouping": "Saisissez un nom unique et non vide pour le champ regroupé et chaque groupe.",
    "pivotTable.error.refreshFailed": "Le tableau croisé dynamique n'a pas pu être actualisé. Le rapport précédent a été conservé.",
    "pivotTable.error.moveFailed": "Le tableau croisé dynamique ne peut pas tenir à cet emplacement. Le rapport précédent a été conservé.",
    "pivotTable.error.duplicateFailed": "La copie du tableau croisé dynamique ne peut pas tenir à cet emplacement. Aucune copie n'a été créée.",
    "pivotTable.error.invalidChangeSource": "Choisissez une plage avec des en-têtes valides et uniques, et au moins une ligne de données.",
    "pivotTable.error.changeSourceFailed": "La nouvelle source n'est pas compatible avec ce tableau croisé dynamique. La source et le rapport précédents ont été conservés.",
    "pivotTable.error.missingPivotTable": "Ce tableau croisé dynamique n'existe plus.",
    "pivotTable.error.deleteFailed": "Le tableau croisé dynamique n'a pas pu être supprimé.",
    "pivotTable.error.fieldUpdateFailed": "La disposition des champs du tableau croisé dynamique n'a pas pu être mise à jour.",
    "toolbar.undo": "Annuler",
    "toolbar.redo": "Rétablir",
    "toolbar.copy": "Copier",
    "toolbar.cut": "Couper",
    "toolbar.formatPainter": "Reproduire la mise en forme",
    "toolbar.paste": "Coller",
    "toolbar.pasteUnavailableWhileEditing": "Le collage est indisponible pendant l'édition",
    "toolbar.pasteSpecial": "Collage spécial",
    "toolbar.pasteSpecialUnavailableWhileEditing": "Le collage spécial est indisponible pendant l'édition",
    "toolbar.pasteSpecialRequiresCopiedSelection": "Le collage spécial nécessite une sélection copiée",
    "toolbar.pasteSpecialOptions": "Options de collage spécial",
    "toolbar.pasteSpecial.values": "Valeurs",
    "toolbar.pasteSpecial.formats": "Formats",
    "toolbar.pasteSpecial.formulas": "Formules",
    "toolbar.pasteSpecial.validation": "Validation",
    "toolbar.pasteSpecial.columnWidths": "Largeurs de colonnes",
    "pasteSpecial.title": "Collage spécial",
    "pasteSpecial.rangeSummary": "Copier {{source}} vers {{target}}",
    "pasteSpecial.pasteType": "Coller",
    "pasteSpecial.operation": "Opération",
    "pasteSpecial.operation.none": "Aucune",
    "pasteSpecial.operation.add": "Ajouter",
    "pasteSpecial.operation.subtract": "Soustraire",
    "pasteSpecial.operation.multiply": "Multiplier",
    "pasteSpecial.operation.divide": "Diviser",
    "pasteSpecial.skipBlanks": "Ignorer les cellules vides",
    "pasteSpecial.transpose": "Transposer",
    "pasteSpecial.moreOptions": "Plus d’options de collage…",
    "pasteSpecial.cancel": "Annuler",
    "pasteSpecial.apply": "Coller",
    "textToColumns.title": "Convertir le texte en colonnes",
    "textToColumns.description": "Répartissez le texte de {{range}} dans des colonnes distinctes.",
    "textToColumns.splitOptions": "Options de séparation",
    "textToColumns.delimiter": "Délimiteur",
    "textToColumns.delimiter.comma": "Virgule",
    "textToColumns.delimiter.tab": "Tabulation",
    "textToColumns.delimiter.semicolon": "Point-virgule",
    "textToColumns.delimiter.space": "Espace",
    "textToColumns.delimiter.custom": "Personnalisé",
    "textToColumns.customDelimiter": "Délimiteur personnalisé",
    "textToColumns.quote": "Identificateur de texte",
    "textToColumns.quote.double": "Guillemet double (\")",
    "textToColumns.quote.single": "Apostrophe (')",
    "textToColumns.quote.none": "Aucun",
    "textToColumns.destination": "Destination",
    "textToColumns.worksheet": "Feuille de calcul",
    "textToColumns.startingCell": "Cellule de départ",
    "textToColumns.outputRange": "Plage de sortie",
    "textToColumns.outputUnavailable": "Indisponible",
    "textToColumns.preview": "Aperçu des données",
    "textToColumns.previewSummary": "{{rows}} lignes · {{columns}} colonnes",
    "textToColumns.previewColumn": "Colonne {{column}}",
    "textToColumns.previewUnavailable": "Choisissez des options de séparation valides pour afficher l’aperçu.",
    "textToColumns.previewTruncated": "Affichage des {{rows}} premières lignes et des {{columns}} premières colonnes.",
    "textToColumns.overwriteConfirmation": "Cellules de destination occupées : {{count}} (à partir de {{cell}}). Remplacer leur contenu.",
    "textToColumns.cancel": "Annuler",
    "textToColumns.apply": "Convertir",
    "textToColumns.error.editing": "Terminez d’abord la modification de la cellule active.",
    "textToColumns.error.invalidSelection": "Sélectionnez une seule colonne continue de cellules sources.",
    "textToColumns.error.multipleColumns": "La conversion du texte en colonnes nécessite une sélection dans une seule colonne.",
    "textToColumns.error.sourceTooLarge": "Sélectionnez au maximum 10 000 lignes sources.",
    "textToColumns.error.emptySource": "Les cellules sources sélectionnées sont vides.",
    "textToColumns.error.invalidDelimiter": "Saisissez exactement un caractère de délimitation.",
    "textToColumns.error.delimiterMatchesQuote": "Le délimiteur et l’identificateur de texte doivent être différents.",
    "textToColumns.error.unterminatedQuote": "Le champ entre guillemets de {{cell}} n’est pas fermé.",
    "textToColumns.error.invalidDestination": "Choisissez une feuille et saisissez une cellule de départ valide, par exemple A1.",
    "textToColumns.error.destinationTooLarge": "Le résultat est trop volumineux pour la feuille de calcul.",
    "textToColumns.error.mergedCells": "La conversion ne peut pas utiliser des cellules sources ou de destination fusionnées.",
    "textToColumns.error.spillChildDestination": "Les champs vides ne peuvent pas remplacer une partie d’une formule matricielle dynamique. Choisissez une destination hors de la plage déversée ou effacez d’abord la formule.",
    "textToColumns.error.overwriteRequired": "Confirmez le remplacement des données existantes à la destination.",
    "textToColumns.error.writeRejected": "La destination a refusé les valeurs converties.",
    "toolbar.delimitedText": "Import/export CSV/TSV",
    "toolbar.delimitedTextOptions": "Options CSV/TSV",
    "toolbar.importDelimitedText": "Importer CSV/TSV",
    "toolbar.importDelimitedTextError": "Impossible d'importer le fichier.",
    "toolbar.importDelimitedTextInvalid": "Texte délimité non valide.",
    "toolbar.exportCsv": "Exporter CSV",
    "toolbar.exportTsv": "Exporter TSV",
    "toolbar.find": "Rechercher",
    "toolbar.insertChart": "Insérer un graphique",
    "toolbar.insertPivotTable": "Insérer un tableau croisé dynamique",
    "formulaSuggestions.autoSum": "Somme automatique",
    "formulaSuggestions.average": "Moyenne",
    "formulaSuggestions.count": "Nombre",
    "formulaSuggestions.min": "Min",
    "formulaSuggestions.max": "Max",
    "formulaSuggestions.options": "Options de somme automatique",
    "fill.down": "Recopier vers le bas",
    "fill.up": "Recopier vers le haut",
    "fill.left": "Recopier vers la gauche",
    "fill.right": "Recopier vers la droite",
    "fill.series": "Série…",
    "fill.seriesDialogLabel": "Série de remplissage",
    "fill.seriesDescription": "Créez une séquence dans les cellules sélectionnées.",
    "fill.selection": "Sélection",
    "fill.direction": "Direction",
    "fill.seriesType": "Type de série",
    "fill.seriesType.number": "Nombre",
    "fill.seriesType.date": "Date",
    "fill.seriesType.weekday": "Jour ouvré",
    "fill.seriesType.month": "Mois",
    "fill.seriesType.textNumber": "Texte et nombre",
    "fill.step": "Valeur du pas",
    "fill.stopValue": "Valeur limite",
    "fill.stopValueOptional": "Facultatif",
    "fill.invalidStep": "Saisissez un pas différent de zéro. Les pas de date doivent être des nombres entiers pris en charge.",
    "fill.cancel": "Annuler",
    "fill.apply": "Remplir",
    "cellShift.insertCells": "Insérer des cellules…",
    "cellShift.deleteCells": "Supprimer des cellules…",
    "cellShift.insertTitle": "Insérer des cellules",
    "cellShift.deleteTitle": "Supprimer des cellules",
    "cellShift.chooseShift": "Déplacer les cellules existantes",
    "cellShift.shiftDown": "Décaler les cellules vers le bas",
    "cellShift.shiftRight": "Décaler les cellules vers la droite",
    "cellShift.shiftUp": "Décaler les cellules vers le haut",
    "cellShift.shiftLeft": "Décaler les cellules vers la gauche",
    "cellShift.entireRow": "Ligne entière",
    "cellShift.entireColumn": "Colonne entière",
    "cellShift.insertDown": "Insérer des cellules, décaler vers le bas",
    "cellShift.insertRight": "Insérer des cellules, décaler vers la droite",
    "cellShift.deleteUp": "Supprimer des cellules, décaler vers le haut",
    "cellShift.deleteLeft": "Supprimer des cellules, décaler vers la gauche",
    "cellShift.cancel": "Annuler",
    "cellShift.insert": "Insérer",
    "cellShift.delete": "Supprimer",
    "toolbar.moreTools": "Plus d’outils",
    "toolbar.main": "Barre d’outils de la feuille de calcul",
    "toolbar.group.historyClipboard": "Historique et presse-papiers",
    "toolbar.group.numberFont": "Nombre et police",
    "toolbar.group.textStyle": "Style du texte et des cellules",
    "toolbar.group.alignment": "Alignement",
    "toolbar.group.dataInsert": "Données et insertion",
    "toolbar.currencyFormat": "Format monétaire",
    "toolbar.percentFormat": "Format pourcentage",
    "toolbar.decreaseDecimalPlaces": "Réduire les décimales",
    "toolbar.increaseDecimalPlaces": "Augmenter les décimales",
    "toolbar.numberFormat": "Format numérique",
    "toolbar.numberFormatCurrent": "Format numérique : {{label}}",
    "toolbar.numberFormatOptions": "Options de format numérique",
    "toolbar.displayFormat.automatic": "Automatique",
    "toolbar.displayFormat.plainText": "Texte brut",
    "toolbar.displayFormat.number": "Nombre",
    "toolbar.displayFormat.percent": "Pourcentage",
    "toolbar.displayFormat.scientific": "Scientifique",
    "toolbar.displayFormat.currency": "Devise",
    "toolbar.displayFormat.currencyRounded": "Devise arrondie",
    "toolbar.displayFormat.date": "Date",
    "toolbar.displayFormat.time": "Heure",
    "toolbar.displayFormat.dateTime": "Date et heure",
    "toolbar.displayFormat.duration": "Durée",
    "toolbar.displayFormat.custom": "Personnalisé",
    "toolbar.displayFormat.customFormat": "Format personnalisé ...",
    "toolbar.displayFormat.typePattern": "Saisir un motif",
    "toolbar.customFormat.dialogLabel": "Format numérique personnalisé",
    "toolbar.customFormat.title": "Format personnalisé",
    "toolbar.customFormat.close": "Fermer",
    "toolbar.customFormat.description": "Saisissez un motif d'affichage de feuille de calcul pour contrôler le rendu des cellules sélectionnées.",
    "toolbar.customFormat.formatPattern": "Motif de format",
    "toolbar.customFormat.examples": "Exemples :",
    "toolbar.customFormat.preview": "Aperçu",
    "toolbar.customFormat.usingSample": "Utilisation de la valeur exemple 1234.56",
    "toolbar.customFormat.usingCell": "Utilisation de {{label}} : {{input}}",
    "toolbar.customFormat.cancel": "Annuler",
    "toolbar.customFormat.apply": "Appliquer",
    "toolbar.fontFamily.label": "Police",
    "toolbar.fontFamily.current": "Police : {{label}}",
    "toolbar.fontFamily.options": "Options de police",
    "toolbar.fontFamily.option": "Option de police : {{label}}",
    "toolbar.fontFamily.default": "Par défaut",
    "toolbar.fontFamily.custom": "Personnalisé",
    "toolbar.fontSize.label": "Taille de police",
    "toolbar.fontSize.decrease": "Réduire la taille de police",
    "toolbar.fontSize.increase": "Augmenter la taille de police",
    "toolbar.bold": "Gras (Ctrl+B)",
    "toolbar.italic": "Italique (Ctrl+I)",
    "toolbar.underline": "Souligner (Ctrl+U)",
    "toolbar.strikethrough": "Barré",
    "toolbar.alignLeft": "Aligner à gauche",
    "toolbar.alignment": "Alignement",
    "toolbar.alignCenter": "Aligner au centre",
    "toolbar.alignRight": "Aligner à droite",
    "toolbar.alignTop": "Aligner en haut",
    "toolbar.alignMiddle": "Aligner au milieu",
    "toolbar.alignBottom": "Aligner en bas",
    "toolbar.textWrapping.label": "Habillage du texte",
    "toolbar.textWrapping.options": "Options d'habillage du texte",
    "toolbar.textWrapping.overflow": "Débordement",
    "toolbar.textWrapping.wrap": "Renvoyer à la ligne",
    "toolbar.textWrapping.clip": "Tronquer",
    "toolbar.borders.label": "Bordures",
    "toolbar.borders.options": "Options de bordure",
    "toolbar.borders.color": "Couleur de bordure",
    "toolbar.borders.thickness": "Épaisseur de bordure",
    "toolbar.borders.thicknessOptions": "Options d'épaisseur de bordure",
    "toolbar.border.all": "Toutes les bordures",
    "toolbar.border.inner": "Bordures intérieures",
    "toolbar.border.horizontal": "Bordures horizontales intérieures",
    "toolbar.border.vertical": "Bordures verticales intérieures",
    "toolbar.border.outer": "Bordures extérieures",
    "toolbar.border.left": "Bordure gauche",
    "toolbar.border.top": "Bordure supérieure",
    "toolbar.border.bottom": "Bordure inférieure",
    "toolbar.border.right": "Bordure droite",
    "toolbar.border.none": "Aucune bordure",
    "toolbar.borderStroke.thin": "Fin",
    "toolbar.borderStroke.medium": "Moyen",
    "toolbar.borderStroke.thick": "Épais",
    "toolbar.borderStroke.dotted": "Pointillé",
    "toolbar.borderStroke.dashed": "Tirets",
    "toolbar.borderStroke.double": "Double",
    "toolbar.merge.all": "Fusionner tout",
    "toolbar.merge.horizontal": "Fusionner horizontalement",
    "toolbar.merge.vertical": "Fusionner verticalement",
    "toolbar.merge.splitSelection": "Scinder les cellules fusionnées de la sélection",
    "toolbar.merge.singleRangeUnavailable": "La fusion et la scission ne sont disponibles que pour une seule plage",
    "toolbar.merge.selectedCells": "Fusionner les cellules sélectionnées",
    "toolbar.merge.allUnavailable": "Fusionner les cellules sélectionnées (tout) est indisponible pour cette sélection",
    "toolbar.merge.editingUnavailable": "La fusion est indisponible pendant l'édition",
    "toolbar.merge.optionsSingleRangeUnavailable": "Les options de fusion ne sont disponibles que pour une seule plage",
    "toolbar.merge.options": "Options de fusion",
    "toolbar.merge.noOptions": "Aucune option de fusion n'est disponible pour cette sélection",
    "toolbar.freezePanesOptions": "Figer les volets",
    "toolbar.freezePanes": "Figer les volets à la cellule active",
    "toolbar.freezeTopRow": "Figer la ligne supérieure",
    "toolbar.freezeFirstColumn": "Figer la première colonne",
    "toolbar.unfreezePanes": "Libérer les volets",
    "toolbar.gridlines": "Quadrillage",
    "toolbar.textColor": "Couleur du texte",
    "toolbar.textColorOptions": "Options de couleur du texte",
    "toolbar.useTextColor": "Utiliser la couleur du texte {{color}}",
    "toolbar.textColorMoreColors": "Autres couleurs du texte",
    "toolbar.backgroundColor": "Couleur d'arrière-plan",
    "toolbar.backgroundColorOptions": "Options de couleur d'arrière-plan",
    "toolbar.useBackgroundColor": "Utiliser la couleur d'arrière-plan {{color}}",
    "toolbar.backgroundColorMoreColors": "Autres couleurs d'arrière-plan",
    "toolbar.conditionalFormatting": "Mise en forme conditionnelle",
    "toolbar.customColors": "Couleurs personnalisées",
    "toolbar.moreColors": "Autres couleurs",
    "toolbar.reset": "Réinitialiser",
    "toolbar.clearContent": "Effacer le contenu",
    "toolbar.clearFormatting": "Effacer la mise en forme",
    "toolbar.clearAll": "Tout effacer",
    "toolbar.clearOptions": "Options d'effacement",
    "toolbar.filterUnavailableWhileEditing": "Le filtre est indisponible pendant l'édition",
    "toolbar.createTable": "Créer un tableau",
    "toolbar.tableLabel": "Tableau",
    "toolbar.tableName": "Nom du tableau",
    "toolbar.renameTable": "Renommer le tableau",
    "toolbar.invalidTableName": "Saisissez un nom de tableau unique.",
    "toolbar.convertTableToRange": "Convertir en plage",
    "toolbar.sortTable": "Trier...",
    "toolbar.sortTable.dialogLabel": "Trier",
    "toolbar.sortTable.title": "Trier",
    "toolbar.sortTable.addLevel": "Ajouter un niveau",
    "toolbar.sortTable.deleteLevel": "Supprimer le niveau",
    "toolbar.sortTable.sortBy": "Trier par",
    "toolbar.sortTable.thenBy": "Puis par",
    "toolbar.sortTable.order": "Ordre",
    "toolbar.sortTable.ascending": "De A à Z",
    "toolbar.sortTable.descending": "De Z à A",
    "toolbar.sortTable.ok": "OK",
    "toolbar.sortTable.cancel": "Annuler",
    "toolbar.removeDuplicates": "Supprimer les doublons...",
    "toolbar.removeDuplicates.dialogLabel": "Supprimer les doublons",
    "toolbar.removeDuplicates.title": "Supprimer les doublons",
    "toolbar.removeDuplicates.columns": "Colonnes",
    "toolbar.removeDuplicates.selectAll": "Sélectionner tout",
    "toolbar.removeDuplicates.unselectAll": "Désélectionner tout",
    "toolbar.removeDuplicates.ok": "OK",
    "toolbar.removeDuplicates.cancel": "Annuler",
    "removeDuplicates.description": "Supprimez les lignes en double de {{range}}. La première ligne correspondante est conservée.",
    "removeDuplicates.hasHeaders": "Mes données comportent des en-têtes",
    "removeDuplicates.columnFallback": "Colonne {{column}}",
    "removeDuplicates.error.editing": "Terminez d’abord la modification de la cellule active.",
    "removeDuplicates.error.invalidSelection": "Sélectionnez une seule plage rectangulaire continue.",
    "removeDuplicates.error.sourceTooLarge": "Sélectionnez au maximum 100 000 cellules.",
    "removeDuplicates.error.noDataRows": "Incluez au moins une ligne de données ou désactivez l’option d’en-tête.",
    "removeDuplicates.error.noColumns": "Sélectionnez au moins une colonne de comparaison.",
    "removeDuplicates.error.structuredRange": "Cette plage chevauche un tableau, des cellules fusionnées, une formule déversée ou le résultat d’un tableau croisé dynamique et ne peut pas être modifiée.",
    "trimWhitespace.title": "Supprimer les espaces superflus",
    "toolbar.tableStyleOptions": "Options de style",
    "toolbar.tableHeaderRow": "Ligne d'en-tête",
    "toolbar.tableTotalRow": "Ligne des totaux",
    "toolbar.tableBandedRows": "Lignes à bandes",
    "toolbar.tableBandedColumns": "Colonnes à bandes",
    "toolbar.tableFirstColumn": "Première colonne",
    "toolbar.tableLastColumn": "Dernière colonne",
    "toolbar.tableFilterButton": "Bouton de filtre",
    "toolbar.tableTotalFunction": "Fonction de total du tableau",
    "toolbar.tableTotalFunction.none": "Aucun",
    "toolbar.tableTotalFunction.sum": "Somme",
    "toolbar.tableTotalFunction.average": "Moyenne",
    "toolbar.tableTotalFunction.count": "Nombre",
    "toolbar.tableTotalFunction.countNums": "Nombre de nombres",
    "toolbar.tableTotalFunction.min": "Min",
    "toolbar.tableTotalFunction.max": "Max",
    "toolbar.tableTotalFunction.stdDev": "Écart type",
    "toolbar.tableTotalFunction.var": "Variance",
    "toolbar.settings": "Paramètres",
    "chartEditor.title": "Graphique",
    "chartEditor.setup": "Configuration",
    "chartEditor.customize": "Personnaliser",
    "chartEditor.close": "Fermer",
    "chartEditor.chartTitle": "Titre du graphique",
    "chartEditor.chartType": "Type de graphique",
    "chartEditor.chartType.column": "Colonnes",
    "chartEditor.chartType.bar": "Barres",
    "chartEditor.chartType.line": "Ligne",
    "chartEditor.chartType.area": "Aires",
    "chartEditor.chartType.pie": "Secteurs",
    "chartEditor.chartType.doughnut": "Anneau",
    "chartEditor.chartType.scatter": "Nuage de points",
    "chartEditor.dataRange": "Plage de données",
    "chartEditor.dataSource": "Source de données",
    "chartEditor.pivotDataManaged": "Les données du graphique croisé dynamique restent synchronisées avec son tableau croisé dynamique. Modifiez les champs et les filtres depuis le tableau croisé dynamique.",
    "chartEditor.convertPivotChart": "Convertir en graphique standard",
    "chartEditor.source.range": "Plage de cellules",
    "chartEditor.source.table": "Tableau",
    "chartEditor.source.namedRange": "Plage nommée",
    "chartEditor.source.pivotTable": "Résultat du tableau croisé dynamique",
    "chartEditor.table": "Tableau",
    "chartEditor.tableColumns": "Colonnes",
    "chartEditor.includeTotals": "Inclure la ligne des totaux",
    "chartEditor.namedRange": "Plage nommée",
    "chartEditor.pivotTable": "Tableau croisé dynamique",
    "chartEditor.invalidDataRange": "Saisissez une seule plage valide, ex. A1:B6.",
    "chartEditor.sourceOrientation": "Séries en",
    "chartEditor.orientation.columns": "Tracer les colonnes en séries",
    "chartEditor.orientation.rows": "Tracer les lignes en séries",
    "chartEditor.orientation.columnsShort": "Colonnes",
    "chartEditor.orientation.rowsShort": "Lignes",
    "chartEditor.legend": "Légende",
    "chartEditor.series": "Séries",
    "chartEditor.addSeries": "Ajouter une série",
    "chartEditor.newSeriesName": "Série {{index}}",
    "chartEditor.seriesNameLabel": "Nom",
    "chartEditor.seriesValues": "Valeurs",
    "chartEditor.seriesXValues": "Valeurs X",
    "chartEditor.bubbleSizes": "Tailles des bulles",
    "chartEditor.seriesType": "Type de série",
    "chartEditor.inheritChartType": "Utiliser le type du graphique",
    "chartEditor.axisGroup": "Axe",
    "chartEditor.primaryAxis": "Principal",
    "chartEditor.secondaryAxis": "Secondaire",
    "chartEditor.optionalRange": "Facultatif",
    "chartEditor.invalidSeriesValues": "Sélectionnez des cellules dans une seule ligne ou colonne.",
    "chartEditor.moveSeriesUp": "Monter {{series}}",
    "chartEditor.moveSeriesDown": "Descendre {{series}}",
    "chartEditor.removeSeries": "Supprimer {{series}}",
    "chartEditor.expandSeries": "Modifier {{series}}",
    "chartEditor.collapseSeries": "Réduire {{series}}",
    "chartEditor.xAxisLabels": "Étiquettes de l’axe X",
    "chartEditor.automaticCategories": "Automatique",
    "chartEditor.invalidCategoryRange": "Sélectionnez des cellules dans une seule ligne ou colonne.",
    "chartEditor.useAutomaticCategories": "Rétablir automatique",
    "chartEditor.pickSourceRange": "Sélectionner la plage de données dans la feuille",
    "chartEditor.pickSourceHint": "Sélectionnez les cellules à représenter, puis choisissez Terminé.",
    "chartEditor.pickCategoryRange": "Sélectionner les étiquettes de l’axe X dans la feuille",
    "chartEditor.pickSeriesValues": "Sélectionner les valeurs de {{series}} dans la feuille",
    "chartEditor.pickSeriesXValues": "Sélectionner les valeurs X de {{series}} dans la feuille",
    "chartEditor.pickBubbleSizes": "Sélectionner les tailles de bulles de {{series}} dans la feuille",
    "chartEditor.pickSeriesNameCell": "Lier le nom de {{series}} à une cellule",
    "chartEditor.donePicking": "Terminé",
    "chartEditor.cancelPicking": "Annuler",
    "chartEditor.pickingHint": "Sélectionnez des cellules dans n’importe quelle feuille, puis choisissez Terminé. Appuyez sur Échap pour annuler.",
    "chartEditor.pendingSeriesHint": "Sélectionnez les valeurs de cette série dans la feuille, ou saisissez une plage.",
    "chartEditor.linkedNameCell": "Utilise la cellule {{cell}}",
    "chartEditor.resetSeriesName": "Rétablir automatique",
    "chartEditor.seriesStyle": "Style de la série",
    "chartEditor.resetSeriesStyle": "Réinitialiser le style",
    "chartEditor.fillColor": "Couleur de remplissage",
    "chartEditor.fillTransparency": "Transparence du remplissage",
    "chartEditor.lineColor": "Couleur du trait",
    "chartEditor.lineWidth": "Épaisseur du trait",
    "chartEditor.lineDash": "Type de tiret",
    "chartEditor.lineTransparency": "Transparence du trait",
    "chartEditor.markerShape": "Forme du marqueur",
    "chartEditor.markerSize": "Taille du marqueur",
    "chartEditor.markerFillColor": "Remplissage du marqueur",
    "chartEditor.markerLineColor": "Contour",
    "chartEditor.seriesFillColor": "Couleur de remplissage de {{series}}",
    "chartEditor.seriesLineColor": "Couleur du trait de {{series}}",
    "chartEditor.seriesMarkerFillColor": "Remplissage du marqueur de {{series}}",
    "chartEditor.seriesMarkerLineColor": "Contour du marqueur de {{series}}",
    "chartEditor.styleColorOptions": "Options de {{label}}",
    "chartEditor.useStyleColor": "Utiliser {{label}} {{color}}",
    "chartEditor.styleColorMoreColors": "Autres couleurs pour {{label}}",
    "chartEditor.lineDash.solid": "Continu",
    "chartEditor.lineDash.dash": "Tirets",
    "chartEditor.lineDash.dot": "Points",
    "chartEditor.lineDash.dashDot": "Tiret-point",
    "chartEditor.lineDash.longDash": "Tirets longs",
    "chartEditor.markerShape.automatic": "Automatique",
    "chartEditor.markerShape.circle": "Cercle",
    "chartEditor.markerShape.square": "Carré",
    "chartEditor.markerShape.diamond": "Losange",
    "chartEditor.markerShape.triangle": "Triangle",
    "chartEditor.markerShape.dash": "Tiret",
    "chartEditor.markerShape.dot": "Point",
    "chartEditor.markerShape.plus": "Plus",
    "chartEditor.markerShape.x": "X",
    "chartEditor.markerShape.star": "Étoile",
    "chartEditor.markerShape.none": "Aucun",
    "chartEditor.rangeCountMismatch": "Cette plage contient {{count}} cellules — le graphique trace {{expected}} points.",
    "chartEditor.options": "Options",
    "chartEditor.showTitle": "Titre",
    "chartEditor.dataLabels": "Étiquettes de données",
    "chartEditor.gridlines": "Quadrillage",
    "chartEditor.categoryAxis": "Axe X",
    "chartEditor.valueAxis": "Axe Y",
    "chartEditor.seriesColor": "Couleur de {{series}}",
    "chartEditor.seriesColorOptions": "Options de couleur de {{series}}",
    "chartEditor.useSeriesColor": "Utiliser {{color}} pour {{series}}",
    "chartEditor.seriesColorMoreColors": "Autres couleurs pour {{series}}",
    "chartEditor.sliceColors": "Couleurs des secteurs",
    "chartEditor.sliceColor": "Couleur du secteur {{category}}",
    "chartEditor.sliceColorOptions": "Options de couleur du secteur {{category}}",
    "chartEditor.useSliceColor": "Utiliser {{color}} pour le secteur {{category}}",
    "chartEditor.sliceColorMoreColors": "Autres couleurs pour le secteur {{category}}",
    "chartEditor.legendAndLabels": "Légende et étiquettes",
    "chartEditor.legendPosition": "Position de la légende",
    "chartEditor.position.right": "Droite",
    "chartEditor.position.left": "Gauche",
    "chartEditor.position.top": "Haut",
    "chartEditor.position.bottom": "Bas",
    "chartEditor.position.topRight": "En haut à droite",
    "chartEditor.overlay": "Superposer au graphique",
    "chartEditor.labelContents": "Contenu des étiquettes",
    "chartEditor.labelValue": "Valeur",
    "chartEditor.labelCategory": "Nom de catégorie",
    "chartEditor.labelSeries": "Nom de série",
    "chartEditor.labelPercentage": "Pourcentage",
    "chartEditor.labelLegendKey": "Clé de légende",
    "chartEditor.labelPosition": "Position des étiquettes",
    "chartEditor.labelPosition.auto": "Automatique",
    "chartEditor.labelPosition.bestFit": "Meilleur ajustement",
    "chartEditor.labelPosition.callout": "Légende de données",
    "chartEditor.labelPosition.center": "Centré",
    "chartEditor.labelPosition.insideBase": "À l’intérieur de la base",
    "chartEditor.labelPosition.insideEnd": "À l’intérieur de l’extrémité",
    "chartEditor.labelPosition.outsideEnd": "À l’extérieur de l’extrémité",
    "chartEditor.labelSeparator": "Séparateur (utilisez \\n pour une nouvelle ligne)",
    "chartEditor.labelNumberFormat": "Format numérique des étiquettes",
    "chartEditor.axisOptions": "Options des axes",
    "chartEditor.axisMinimum": "Minimum",
    "chartEditor.axisMaximum": "Maximum",
    "chartEditor.axisMajorUnit": "Unité principale",
    "chartEditor.labelRotation": "Rotation des étiquettes",
    "chartEditor.numberFormat": "Format numérique",
    "chartEditor.automatic": "Automatique",
    "chartEditor.logarithmicScale": "Échelle logarithmique",
    "chartEditor.logarithmBase": "Base logarithmique",
    "chartEditor.axisCrossing": "Croisement de l’axe",
    "chartEditor.axisCrossing.auto": "Automatique",
    "chartEditor.axisCrossing.minimum": "Minimum",
    "chartEditor.axisCrossing.maximum": "Maximum",
    "chartEditor.axisCrossing.zero": "Zéro",
    "chartEditor.axisCrossing.custom": "Valeur personnalisée",
    "chartEditor.axisCrossingValue": "Valeur de croisement",
    "chartEditor.secondaryCategoryAxis": "Axe secondaire des catégories",
    "chartEditor.categoriesReverseOrder": "Catégories en ordre inverse",
    "chartEditor.dataAndStyle": "Données et style",
    "chartEditor.blankCells": "Cellules vides",
    "chartEditor.blankCells.gap": "Afficher des espaces",
    "chartEditor.blankCells.zero": "Afficher zéro",
    "chartEditor.blankCells.connect": "Relier les points",
    "chartEditor.includeHiddenRows": "Inclure les lignes masquées",
    "chartEditor.includeHiddenColumns": "Inclure les colonnes masquées",
    "chartEditor.includeFilteredRows": "Inclure les lignes filtrées",
    "chartEditor.palette": "Palette de couleurs",
    "chartEditor.palette.default": "Par défaut",
    "chartEditor.palette.office": "Office",
    "chartEditor.palette.earth": "Terre",
    "chartEditor.palette.spectrum": "Spectre",
    "chartEditor.palette.custom": "Personnalisée",
    "conditionalFormat.dialogLabel": "Règle de mise en forme conditionnelle",
    "conditionalFormat.title": "Mise en forme conditionnelle",
    "conditionalFormat.close": "Fermer",
    "conditionalFormat.rule": "Mettre en forme les cellules si",
    "conditionalFormat.ruleFamily": "Famille de regles",
    "conditionalFormat.applyToRange": "Appliquer à la plage",
    "conditionalFormat.applyScope": "Appliquer la règle à",
    "conditionalFormat.applyScopeSelection": "Cellules sélectionnées",
    "conditionalFormat.applyScopePivotValues": "Toutes les cellules affichant les valeurs {{measure}} dans {{pivot}}",
    "conditionalFormat.invalidRange": "Saisissez une plage valide",
    "conditionalFormat.invalidNumberOperand": "Saisissez un nombre ou une formule valide",
    "conditionalFormat.invalidTextOperand": "Saisissez du texte ou une formule valide",
    "conditionalFormat.invalidDateOperand": "Saisissez une date ou une formule valide",
    "conditionalFormat.invalidFormula": "Saisissez une formule valide",
    "conditionalFormat.operator": "Condition",
    "conditionalFormat.greaterThan": "Supérieur à",
    "conditionalFormat.greaterThanOrEqual": "Supérieur ou égal à",
    "conditionalFormat.lessThan": "Inférieur à",
    "conditionalFormat.lessThanOrEqual": "Inférieur ou égal à",
    "conditionalFormat.equalTo": "Égal à",
    "conditionalFormat.notEqualTo": "Différent de",
    "conditionalFormat.between": "Entre",
    "conditionalFormat.notBetween": "Pas entre",
    "conditionalFormat.textContains": "Le texte contient",
    "conditionalFormat.textDoesNotContain": "Le texte ne contient pas",
    "conditionalFormat.textBeginsWith": "Le texte commence par",
    "conditionalFormat.textEndsWith": "Le texte se termine par",
    "conditionalFormat.textEqualTo": "Le texte est exactement",
    "conditionalFormat.blank": "Est vide",
    "conditionalFormat.nonBlank": "N'est pas vide",
    "conditionalFormat.error": "Erreurs",
    "conditionalFormat.nonError": "Aucune erreur",
    "conditionalFormat.duplicateValues": "Valeurs en double",
    "conditionalFormat.uniqueValues": "Valeurs uniques",
    "conditionalFormat.colorScale": "Échelle de couleurs",
    "conditionalFormat.dataBar": "Barre de données",
    "conditionalFormat.topRankedValues": "Valeurs les plus élevées",
    "conditionalFormat.bottomRankedValues": "Valeurs les plus basses",
    "conditionalFormat.aboveAverage": "Au-dessus de la moyenne",
    "conditionalFormat.belowAverage": "En dessous de la moyenne",
    "conditionalFormat.atOrAboveAverage": "À la moyenne ou au-dessus",
    "conditionalFormat.atOrBelowAverage": "À la moyenne ou en dessous",
    "conditionalFormat.customFormula": "La formule personnalisée est",
    "conditionalFormat.dateIs": "La date est",
    "conditionalFormat.dateBefore": "La date est avant",
    "conditionalFormat.dateOnOrBefore": "La date est le ou avant",
    "conditionalFormat.dateAfter": "La date est après",
    "conditionalFormat.dateOnOrAfter": "La date est le ou après",
    "conditionalFormat.today": "La date est aujourd'hui",
    "conditionalFormat.yesterday": "La date est hier",
    "conditionalFormat.tomorrow": "La date est demain",
    "conditionalFormat.last7Days": "Au cours des 7 derniers jours",
    "conditionalFormat.lastWeek": "La semaine dernière",
    "conditionalFormat.thisWeek": "Cette semaine",
    "conditionalFormat.nextWeek": "La semaine prochaine",
    "conditionalFormat.lastMonth": "Le mois dernier",
    "conditionalFormat.thisMonth": "Ce mois-ci",
    "conditionalFormat.nextMonth": "Le mois prochain",
    "conditionalFormat.numberRules": "Nombres",
    "conditionalFormat.textRules": "Texte",
    "conditionalFormat.dateRules": "Dates",
    "conditionalFormat.specialRules": "Etat des cellules",
    "conditionalFormat.visualRules": "Visuel",
    "conditionalFormat.blankRules": "Cellules vides",
    "conditionalFormat.errorRules": "Erreurs",
    "conditionalFormat.duplicateRules": "Doublons",
    "conditionalFormat.rankedRules": "Haut / bas",
    "conditionalFormat.averageRules": "Moyenne",
    "conditionalFormat.rankedAverageRules": "Haut / bas et moyenne",
    "conditionalFormat.colorScaleRules": "Échelles de couleurs",
    "conditionalFormat.dataBarRules": "Barres de données",
    "conditionalFormat.formulaRules": "Formule",
    "conditionalFormat.threshold": "Seuil",
    "conditionalFormat.threshold2": "Second seuil",
    "conditionalFormat.textValue": "Texte",
    "conditionalFormat.dateValue": "Date",
    "conditionalFormat.formulaValue": "Formule",
    "conditionalFormat.rankedValue": "Valeur",
    "conditionalFormat.rankMode": "Mode",
    "conditionalFormat.rankModeItems": "Éléments",
    "conditionalFormat.rankModePercent": "%",
    "conditionalFormat.fillColor": "Couleur de remplissage",
    "conditionalFormat.textColor": "Couleur du texte",
    "conditionalFormat.formatToolbar": "Mise en forme",
    "conditionalFormat.textStyle": "Style du texte",
    "conditionalFormat.bold": "Gras",
    "conditionalFormat.italic": "Italique",
    "conditionalFormat.underline": "Souligner",
    "conditionalFormat.strikethrough": "Barré",
    "conditionalFormat.styleRequired": "Choisissez au moins un style.",
    "conditionalFormat.stopIfTrue": "Arrêter si vrai",
    "conditionalFormat.minColor": "Couleur min.",
    "conditionalFormat.midColor": "Couleur milieu",
    "conditionalFormat.maxColor": "Couleur max.",
    "conditionalFormat.barColor": "Couleur de la barre",
    "conditionalFormat.negativeBarColor": "Couleur négative",
    "conditionalFormat.axisColor": "Couleur de l'axe",
    "conditionalFormat.showValue": "Afficher la valeur",
    "conditionalFormat.minValue": "Valeur min.",
    "conditionalFormat.midValue": "Valeur milieu",
    "conditionalFormat.maxValue": "Valeur max.",
    "conditionalFormat.minValueType": "Type de valeur min.",
    "conditionalFormat.midValueType": "Type de valeur milieu",
    "conditionalFormat.maxValueType": "Type de valeur max.",
    "conditionalFormat.stopAutomaticMin": "Valeur la plus basse",
    "conditionalFormat.stopAutomaticMid": "Milieu automatique",
    "conditionalFormat.stopAutomaticMax": "Valeur la plus haute",
    "conditionalFormat.stopNumber": "Nombre",
    "conditionalFormat.stopPercent": "Pourcentage",
    "conditionalFormat.stopPercentile": "Centile",
    "conditionalFormat.stopFormula": "Formule",
    "conditionalFormat.colorScaleStops": "Paliers de l'échelle",
    "conditionalFormat.twoColorScale": "2 couleurs",
    "conditionalFormat.threeColorScale": "3 couleurs",
    "conditionalFormat.preview": "Aperçu",
    "conditionalFormat.cancel": "Annuler",
    "conditionalFormat.apply": "Appliquer",
    "conditionalFormat.rules": "Règles",
    "conditionalFormat.ruleScope": "Afficher les règles de mise en forme pour",
    "conditionalFormat.ruleScopeSelection": "Sélection actuelle",
    "conditionalFormat.ruleScopeWorksheet": "Cette feuille",
    "conditionalFormat.newRule": "Nouvelle règle",
    "conditionalFormat.createFirstRule": "Créer la première règle",
    "conditionalFormat.editRule": "Modifier la règle",
    "conditionalFormat.noRules": "Aucune règle de mise en forme conditionnelle",
    "conditionalFormat.noRulesForSelection": "Aucune règle de mise en forme conditionnelle pour la sélection actuelle",
    "conditionalFormat.addRule": "Ajouter une règle",
    "conditionalFormat.saveRule": "Enregistrer la règle",
    "conditionalFormat.cancelEdit": "Annuler la modification",
    "conditionalFormat.ruleSummary": "Supérieur à {{value}}",
    "conditionalFormat.ruleSummary.greaterThan": "Supérieur à {{value}}",
    "conditionalFormat.ruleSummary.greaterThanOrEqual": "Supérieur ou égal à {{value}}",
    "conditionalFormat.ruleSummary.lessThan": "Inférieur à {{value}}",
    "conditionalFormat.ruleSummary.lessThanOrEqual": "Inférieur ou égal à {{value}}",
    "conditionalFormat.ruleSummary.equalTo": "Égal à {{value}}",
    "conditionalFormat.ruleSummary.notEqualTo": "Différent de {{value}}",
    "conditionalFormat.ruleSummary.between": "Entre {{value}} et {{value2}}",
    "conditionalFormat.ruleSummary.notBetween": "Pas entre {{value}} et {{value2}}",
    "conditionalFormat.ruleSummary.textContains": "Le texte contient {{value}}",
    "conditionalFormat.ruleSummary.textDoesNotContain": "Le texte ne contient pas {{value}}",
    "conditionalFormat.ruleSummary.textBeginsWith": "Le texte commence par {{value}}",
    "conditionalFormat.ruleSummary.textEndsWith": "Le texte se termine par {{value}}",
    "conditionalFormat.ruleSummary.textEqualTo": "Le texte est exactement {{value}}",
    "conditionalFormat.ruleSummary.blank": "Est vide",
    "conditionalFormat.ruleSummary.nonBlank": "N'est pas vide",
    "conditionalFormat.ruleSummary.error": "Erreurs",
    "conditionalFormat.ruleSummary.nonError": "Aucune erreur",
    "conditionalFormat.ruleSummary.duplicateValues": "Valeurs en double",
    "conditionalFormat.ruleSummary.uniqueValues": "Valeurs uniques",
    "conditionalFormat.ruleSummary.colorScale": "Échelle de couleurs",
    "conditionalFormat.ruleSummary.dataBar": "Barre de données",
    "conditionalFormat.ruleSummary.topRankedCount": "{{value}} éléments les plus élevés",
    "conditionalFormat.ruleSummary.bottomRankedCount": "{{value}} éléments les plus bas",
    "conditionalFormat.ruleSummary.topRankedPercent": "{{value}} % les plus élevés",
    "conditionalFormat.ruleSummary.bottomRankedPercent": "{{value}} % les plus bas",
    "conditionalFormat.ruleSummary.aboveAverage": "Au-dessus de la moyenne",
    "conditionalFormat.ruleSummary.belowAverage": "En dessous de la moyenne",
    "conditionalFormat.ruleSummary.atOrAboveAverage": "À la moyenne ou au-dessus",
    "conditionalFormat.ruleSummary.atOrBelowAverage": "À la moyenne ou en dessous",
    "conditionalFormat.ruleSummary.customFormula": "Formule {{formula}}",
    "conditionalFormat.ruleSummary.dateIs": "La date est {{value}}",
    "conditionalFormat.ruleSummary.dateBefore": "Date avant {{value}}",
    "conditionalFormat.ruleSummary.dateOnOrBefore": "Date le ou avant {{value}}",
    "conditionalFormat.ruleSummary.dateAfter": "Date après {{value}}",
    "conditionalFormat.ruleSummary.dateOnOrAfter": "Date le ou après {{value}}",
    "conditionalFormat.ruleSummary.today": "La date est aujourd'hui",
    "conditionalFormat.ruleSummary.yesterday": "La date est hier",
    "conditionalFormat.ruleSummary.tomorrow": "La date est demain",
    "conditionalFormat.ruleSummary.last7Days": "Au cours des 7 derniers jours",
    "conditionalFormat.ruleSummary.lastWeek": "La semaine dernière",
    "conditionalFormat.ruleSummary.thisWeek": "Cette semaine",
    "conditionalFormat.ruleSummary.nextWeek": "La semaine prochaine",
    "conditionalFormat.ruleSummary.lastMonth": "Le mois dernier",
    "conditionalFormat.ruleSummary.thisMonth": "Ce mois-ci",
    "conditionalFormat.ruleSummary.nextMonth": "Le mois prochain",
    "conditionalFormat.rangeLabel": "Plage {{range}}",
    "conditionalFormat.pivotScopeRuleLabel": "{{pivot}} · toutes les valeurs {{measure}}",
    "conditionalFormat.editRuleAction": "Modifier la règle {{summary}}",
    "conditionalFormat.duplicateRuleAction": "Dupliquer la règle {{summary}}",
    "conditionalFormat.deleteRuleAction": "Supprimer la règle {{summary}}",
    "conditionalFormat.moveRuleUpAction": "Monter la règle {{summary}}",
    "conditionalFormat.moveRuleDownAction": "Descendre la règle {{summary}}",
    "conditionalFormat.ruleActions": "Actions sur les règles",
    "conditionalFormat.clearSelectedRules": "Effacer les règles de la plage sélectionnée",
    "conditionalFormat.clearAllRules": "Effacer toutes les règles de cette feuille",
    "conditionalFormat.clearAllRulesConfirm": "Effacer toutes les règles de mise en forme conditionnelle de cette feuille ?",
    "sheet.add": "Ajouter une feuille",
    "sheet.deleteConfirm": "Supprimer \"{{name}}\" ?",
    "sheet.allSheets": "Toutes les feuilles",
    "sheet.tabs": "Feuilles de calcul",
    "sheet.actions": "Actions de la feuille",
    "sheet.rename": "Renommer la feuille",
    "sheet.duplicate": "Dupliquer la feuille",
    "sheet.tabColor": "Couleur d’onglet…",
    "sheet.tabColorTitle": "Couleur de l’onglet",
    "sheet.tabColorDescription": "Choisissez une couleur d’onglet pour « {{name}} ».",
    "sheet.tabColorPalette": "Palette de couleurs d’onglet",
    "sheet.tabColorNone": "Aucune couleur d’onglet",
    "sheet.tabColorCustom": "Couleur personnalisée",
    "sheet.tabColorSwatch": "Couleur d’onglet {{color}}",
    "sheet.tabColorApply": "Appliquer",
    "sheet.tabColorFailed": "La couleur de l’onglet n’a pas pu être modifiée.",
    "sheet.hide": "Masquer la feuille",
    "sheet.unhide": "Réafficher",
    "sheet.unhideMenu": "Réafficher une feuille…",
    "sheet.unhideTitle": "Réafficher une feuille",
    "sheet.unhideDescription": "Choisissez une feuille masquée à afficher de nouveau.",
    "sheet.unhideSelection": "Feuille masquée",
    "sheet.unhideFailed": "La feuille n’a pas pu être réaffichée.",
    "sheet.moveOrCopy": "Déplacer ou copier…",
    "sheet.moveLeft": "Déplacer la feuille vers la gauche",
    "sheet.moveRight": "Déplacer la feuille vers la droite",
    "sheet.moveCopyTitle": "Déplacer ou copier",
    "sheet.moveCopyDescription": "Choisissez où placer « {{name}} ».",
    "sheet.moveCopyPosition": "Position",
    "sheet.moveCopyBefore": "Avant {{name}}",
    "sheet.moveCopyEnd": "Déplacer à la fin",
    "sheet.createCopy": "Créer une copie",
    "sheet.moveCopyFailed": "La feuille n’a pas pu être déplacée ou copiée à cet emplacement.",
    "sheet.move": "Déplacer",
    "sheet.copy": "Copier",
    "sheet.delete": "Supprimer la feuille",
    "sheet.deleteTitle": "Supprimer la feuille ?",
    "sheet.deleteDescription": "« {{name}} » et ses données seront définitivement supprimés.",
    "sheet.cancel": "Annuler",
    "sheet.scrollLeft": "Faire défiler les onglets vers la gauche",
    "sheet.scrollRight": "Faire défiler les onglets vers la droite",
    "sheet.keyboardHint": "Utilisez les flèches gauche et droite pour changer de feuille, F2 pour renommer et Maj+F10 pour les actions",
    "status.ready": "Prêt",
    "status.edit": "Modifier",
    "status.selectionTooLarge": "Sélection trop grande pour être résumée",
    "status.countNonBlank": "Cellules non vides",
    "status.countNumbers": "Nombres",
    "status.average": "Moyenne",
    "status.sum": "Somme",
    "status.minimum": "Minimum",
    "status.maximum": "Maximum",
    "status.calculationPicker": "Choisir le calcul principal",
    "status.primaryCalculation": "Calcul principal",
    "status.shownSummaries": "Calculs affichés",
    "status.zoomControls": "Contrôles de zoom",
    "status.zoomIn": "Zoom avant",
    "status.zoomOut": "Zoom arrière",
    "status.zoomSlider": "Zoom de la feuille",
    "status.resetZoom": "Réinitialiser le zoom à 100 %",
    "autocomplete.function": "Fonction",
    "autocomplete.name": "Nom",
    "autocomplete.table": "Tableau",
    "autocomplete.column": "Colonne",
    "autocomplete.reference": "Référence",
    "autocomplete.suggestions": "Suggestions de formules",
    "signature.options": "Options d'argument",
    "signature.option.ignoreHiddenRows": "ignorer les lignes masquees",
    "contextMenu.cellActions": "Actions de cellule",
    "contextMenu.rowActions": "Actions de ligne",
    "contextMenu.columnActions": "Actions de colonne",
    "contextMenu.clearContent": "Effacer le contenu",
    "contextMenu.clearFormatting": "Effacer la mise en forme",
    "contextMenu.clearAll": "Tout effacer",
    "contextMenu.insertCopiedCells": "Insérer les cellules copiées",
    "contextMenu.insertCutCells": "Insérer les cellules coupées",
    "contextMenu.createFilter": "Créer un filtre",
    "contextMenu.groupPivotItems": "Grouper",
    "contextMenu.showPivotDetails": "Afficher les détails",
    "contextMenu.selectPivotTable": "Sélectionner",
    "contextMenu.selectPivotTableOptions": "Sélection du tableau croisé dynamique",
    "contextMenu.selectEntirePivotTable": "Tableau croisé dynamique entier",
    "contextMenu.selectPivotTableLabels": "Étiquettes",
    "contextMenu.selectPivotTableValues": "Valeurs",
    "contextMenu.filterByCellValue": "Filtrer par la valeur de la cellule",
    "contextMenu.clearFilter": "Effacer le filtre",
    "contextMenu.ungroupPivotItems": "Dissocier",
    "contextMenu.hideRows": "Masquer les lignes",
    "contextMenu.groupRows": "Grouper les lignes",
    "contextMenu.ungroupRows": "Dissocier les lignes",
    "contextMenu.showHiddenRows": "Afficher les lignes masquées",
    "contextMenu.insertRowsAbove": "Insérer des lignes au-dessus",
    "contextMenu.insertRowsBelow": "Insérer des lignes en dessous",
    "contextMenu.deleteRows": "Supprimer les lignes",
    "contextMenu.table": "Tableau",
    "contextMenu.tableOptions": "Options de tableau",
    "contextMenu.hideColumns": "Masquer les colonnes",
    "contextMenu.groupColumns": "Grouper les colonnes",
    "contextMenu.ungroupColumns": "Dissocier les colonnes",
    "contextMenu.showHiddenColumns": "Afficher les colonnes masquées",
    "contextMenu.insertColumnsLeft": "Insérer des colonnes à gauche",
    "contextMenu.insertColumnsRight": "Insérer des colonnes à droite",
    "contextMenu.deleteColumns": "Supprimer les colonnes",
    "outline.collapseRows": "Réduire les lignes {{start}}–{{end}}",
    "outline.expandRows": "Développer les lignes {{start}}–{{end}}",
    "outline.collapseColumns": "Réduire les colonnes {{start}}–{{end}}",
    "outline.expandColumns": "Développer les colonnes {{start}}–{{end}}",
    "outline.showRowLevel": "Afficher le niveau de plan des lignes {{level}}",
    "outline.showColumnLevel": "Afficher le niveau de plan des colonnes {{level}}",
    "filterMenu.options": "Options de filtre",
    "filterMenu.optionsForColumn": "Filtrer {{label}}",
    "filterMenu.columnButton": "Filtrer {{label}}",
    "filterMenu.blanks": "(Vides)",
    "filterMenu.noValues": "Aucune valeur",
    "filterMenu.searchLabel": "Rechercher des valeurs pour {{label}}",
    "filterMenu.searchPlaceholder": "Rechercher des valeurs",
    "filterMenu.sortAscending": "Croissant",
    "filterMenu.sortDescending": "Décroissant",
    "filterMenu.sortSection": "Trier",
    "filterMenu.filterSection": "Filtrer",
    "filterMenu.byColor": "Par couleur :",
    "filterMenu.cellColor": "Couleur de cellule",
    "filterMenu.textColor": "Couleur du texte",
    "filterMenu.sortColorChoices": "Trier par couleur",
    "filterMenu.filterColorChoices": "Filtrer par couleur",
    "filterMenu.cellColorChoices": "Choix de couleur de cellule",
    "filterMenu.textColorChoices": "Choix de couleur du texte",
    "filterMenu.sortByColorOption": "Trier par {{kind}} {{color}}",
    "filterMenu.filterByColorOption": "Utiliser {{kind}} {{color}}",
    "filterMenu.chooseOne": "Choisir",
    "filterMenu.valuePlaceholder": "Valeur",
    "filterMenu.datePlaceholder": "Date",
    "filterMenu.and": "Et",
    "filterMenu.or": "Ou",
    "filterMenu.autoApply": "Application auto",
    "filterMenu.applyFilter": "Appliquer le filtre",
    "filterMenu.clearFilter": "Effacer le filtre",
    "filterMenu.selectAllCheckbox": "(Tout sélectionner)",
    "filterMenu.equals": "Égale",
    "filterMenu.doesNotEqual": "Différente de",
    "filterMenu.onDate": "À cette date",
    "filterMenu.notOnDate": "Pas à cette date",
    "filterMenu.beforeDate": "Avant",
    "filterMenu.onOrBeforeDate": "Le ou avant",
    "filterMenu.afterDate": "Après",
    "filterMenu.onOrAfterDate": "Le ou après",
    "filterMenu.greaterThan": "Supérieure à",
    "filterMenu.greaterThanOrEqual": "Supérieure ou égale à",
    "filterMenu.lessThan": "Inférieure à",
    "filterMenu.lessThanOrEqual": "Inférieure ou égale à",
    "filterMenu.blank": "Vides",
    "filterMenu.nonBlank": "Non vides",
    "filterMenu.beginsWith": "Commence par",
    "filterMenu.doesNotBeginWith": "Ne commence pas par",
    "filterMenu.endsWith": "Se termine par",
    "filterMenu.doesNotEndWith": "Ne se termine pas par",
    "filterMenu.contains": "Contient",
    "filterMenu.doesNotContain": "Ne contient pas",
    "filterMenu.operatorLabel": "Opérateur de filtre pour {{label}}",
    "filterMenu.valueLabel": "Valeur de filtre pour {{label}}",
    "filterMenu.autoApplyLabel": "Appliquer automatiquement les changements de filtre pour {{label}}",
    "filterMenu.selectAll": "Tout sélectionner",
    "filterMenu.clearSelection": "Effacer",
    "filterMenu.cancel": "Annuler",
    "filterMenu.apply": "Appliquer",
    "filterMenu.selectionSummary": "{{selected}} sur {{total}} sélectionné(s)",
    "filterMenu.allValuesShown": "Toutes les valeurs resteront visibles.",
    "filterMenu.filteredSelectionReady": "Appliquez pour mettre à jour les lignes visibles.",
    "filterMenu.noMatches": "Aucune valeur correspondante",
    "common.autoCurrent": "Auto (actuellement {{value}})",
    "common.none": "aucun",
    "common.space": "espace",
  },
};

export function getUiMessage(
  language: SupportedDisplayLanguage,
  key: UiMessageKey,
  values: UiMessageValues = {},
): string {
  const template = UI_MESSAGES[language][key];
  return template.replace(/\{\{(\w+)\}\}/g, (_match, name: string) => String(values[name] ?? ""));
}

export function useUiStrings() {
  const displayLanguage = useSpreadsheetStore((s) => s.displayLanguage);
  const language = resolveDisplayLanguage({ displayLanguage });
  const t = (key: UiMessageKey, values?: UiMessageValues) => getUiMessage(language, key, values);
  return {
    displayLanguage,
    language,
    t,
  };
}

export function getResolvedUiLanguageName(
  uiLanguage: SupportedDisplayLanguage,
  targetLanguage: SupportedDisplayLanguage,
): string {
  return getUiMessage(uiLanguage, targetLanguage === "fr" ? "language.french" : "language.english");
}

export function getResolvedUiLanguageLabel(
  uiLanguage: SupportedDisplayLanguage,
  displayLanguage: DisplayLanguageSetting,
): string {
  const resolvedLanguage = resolveDisplayLanguage({ displayLanguage });
  if (displayLanguage === "") {
    return getUiMessage(uiLanguage, "common.autoCurrent", {
      value: getResolvedUiLanguageName(uiLanguage, resolvedLanguage),
    });
  }
  return getResolvedUiLanguageName(uiLanguage, resolvedLanguage);
}
