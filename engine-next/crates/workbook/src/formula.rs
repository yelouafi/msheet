//! Formula entry resolution and workbook display-name services.

use msheet_next_formula::{
    DeterministicFormulaPrinter, FormulaDefinedNameDisplay, FormulaDefinedNameScope,
    FormulaDefinedNameTarget, FormulaDisplayNames, FormulaEnvironment, FormulaFunctionEnvironment,
    FormulaFunctionId, FormulaLookupName, FormulaNameEnvironment, FormulaResolver, ParsedFormula,
    ReferenceKernelEnvironment, ReferenceKernelFormulaValidator, function_metadata, function_name,
};
use msheet_next_semantics::{CellAddress, DefinedNameId, SheetId, TableColumnId, TableId};

use crate::{CanonicalWorkbook, CellContent, DefinedNameScope, DefinedNameTarget, PrepareError};

pub(crate) fn prepare_formula(
    formula: &ParsedFormula,
    address: CellAddress,
    canonical: &CanonicalWorkbook,
) -> Result<CellContent, PrepareError> {
    ReferenceKernelFormulaValidator::validate_parsed(formula)
        .map_err(PrepareError::UnsupportedFormula)?;
    let formula = FormulaResolver::resolve(formula, address, canonical)
        .map_err(PrepareError::FormulaResolution)?;
    Ok(CellContent::Formula { formula })
}

impl CanonicalWorkbook {
    /// Renders a formula's current deterministic text on demand.
    ///
    /// The result is derived from durable formula meaning and this exact
    /// workbook snapshot's current sheet, defined-name, and function display
    /// names. Formula text is not stored in canonical cells.
    #[must_use]
    pub fn formula_text(&self, address: CellAddress) -> Option<String> {
        let formula = self.cell(address)?.as_formula()?;
        Some(DeterministicFormulaPrinter::print(formula, self))
    }
}

impl FormulaEnvironment for CanonicalWorkbook {
    fn semantic_contract(&self) -> msheet_next_semantics::SemanticContractVersion {
        self.settings().contract()
    }

    fn contains_sheet(&self, sheet_id: SheetId) -> bool {
        self.sheet(sheet_id).is_some()
    }

    fn resolve_sheet(&self, name: &FormulaLookupName) -> Option<SheetId> {
        self.sheets()
            .iter()
            .find(|sheet| sheet.name().lookup_key() == name)
            .map(crate::Worksheet::id)
    }

    fn resolve_table(&self, name: &FormulaLookupName) -> Option<TableId> {
        self.tables()
            .iter()
            .find(|table| table.name().lookup_key() == name)
            .map(crate::Table::id)
    }

    fn resolve_table_at(&self, address: CellAddress) -> Option<TableId> {
        self.tables()
            .iter()
            .find(|table| table.data_range().contains(address))
            .map(crate::Table::id)
    }

    fn resolve_table_column(
        &self,
        table_id: TableId,
        name: &FormulaLookupName,
    ) -> Option<TableColumnId> {
        self.table(table_id)?
            .columns()
            .iter()
            .find(|column| column.name().lookup_key() == name)
            .map(crate::TableColumn::id)
    }
}

impl FormulaNameEnvironment for CanonicalWorkbook {
    fn resolve_workbook_name(&self, name: &FormulaLookupName) -> Option<DefinedNameId> {
        self.resolve_workbook_name(name).map(crate::DefinedName::id)
    }

    fn resolve_worksheet_name(
        &self,
        sheet_id: SheetId,
        name: &FormulaLookupName,
    ) -> Option<DefinedNameId> {
        self.resolve_worksheet_name(sheet_id, name)
            .map(crate::DefinedName::id)
    }
}

impl FormulaFunctionEnvironment for CanonicalWorkbook {
    fn contains_function(&self, function_id: FormulaFunctionId) -> bool {
        function_metadata(function_id).is_some()
    }
}

impl ReferenceKernelEnvironment for CanonicalWorkbook {
    fn contains_sheet(&self, sheet_id: SheetId) -> bool {
        self.sheet(sheet_id).is_some()
    }

    fn resolve_explicit_name(&self, name_id: DefinedNameId) -> Option<FormulaDefinedNameTarget> {
        self.defined_name(name_id)
            .map(crate::DefinedName::target)
            .map(map_defined_name_target)
    }

    fn resolve_contextual_name(
        &self,
        sheet_id: SheetId,
        name: &FormulaLookupName,
    ) -> Option<FormulaDefinedNameTarget> {
        self.resolve_worksheet_name(sheet_id, name)
            .or_else(|| self.resolve_workbook_name(name))
            .map(crate::DefinedName::target)
            .map(map_defined_name_target)
    }

    fn resolve_table_column(
        &self,
        table_id: TableId,
        column_id: TableColumnId,
    ) -> Option<msheet_next_semantics::CellRange> {
        self.table(table_id)?.column_range(column_id)
    }

    fn resolve_table_current_row(
        &self,
        table_id: TableId,
        column_id: TableColumnId,
        formula_address: CellAddress,
    ) -> Option<CellAddress> {
        self.table(table_id)?
            .current_row_cell(column_id, formula_address)
    }
}

const fn map_defined_name_target(target: DefinedNameTarget) -> FormulaDefinedNameTarget {
    match target {
        DefinedNameTarget::Cell(address) => FormulaDefinedNameTarget::Cell(address),
        DefinedNameTarget::DeletedCell => FormulaDefinedNameTarget::DeletedCell,
    }
}

impl FormulaDisplayNames for CanonicalWorkbook {
    fn sheet_name(&self, sheet_id: SheetId) -> Option<String> {
        self.sheet(sheet_id)
            .map(|sheet| sheet.name().display().to_owned())
    }

    fn defined_name(&self, name_id: DefinedNameId) -> Option<FormulaDefinedNameDisplay> {
        self.defined_name(name_id).map(|name| {
            let scope = match name.scope() {
                DefinedNameScope::Workbook => FormulaDefinedNameScope::Workbook,
                DefinedNameScope::Worksheet(sheet_id) => {
                    FormulaDefinedNameScope::Worksheet(sheet_id)
                }
            };
            FormulaDefinedNameDisplay::new(name.name().display(), scope)
        })
    }

    fn table_name(&self, table_id: TableId) -> Option<String> {
        self.table(table_id)
            .map(|table| table.name().display().to_owned())
    }

    fn table_column_name(&self, table_id: TableId, column_id: TableColumnId) -> Option<String> {
        self.table(table_id)?
            .column(column_id)
            .map(|column| column.name().display().to_owned())
    }

    fn function_name(&self, function_id: FormulaFunctionId) -> Option<String> {
        function_name(function_id).map(str::to_owned)
    }
}
