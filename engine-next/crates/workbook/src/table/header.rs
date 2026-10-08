//! Canonical synchronization between table-column names and literal header cells.

use msheet_next_formula::FormulaLookupName;
use msheet_next_semantics::{CellAddress, ScalarValue, SpreadsheetError, TableColumnId, TableId};

use crate::spill::SpillClaims;
use crate::{CanonicalWorkbook, PrepareError, TableColumn, TableColumnName};

use super::{Table, rename_table_column};

pub(crate) fn table_header_owner(
    canonical: &CanonicalWorkbook,
    address: CellAddress,
) -> Option<(TableId, TableColumnId)> {
    canonical.tables().iter().find_map(|table| {
        if address.sheet_id() != table.range().sheet_id()
            || address.coordinate().row() != table.range().start().row()
            || address.coordinate().column() < table.range().start().column()
            || address.coordinate().column() >= table.range().end_exclusive().column()
        {
            return None;
        }
        let offset =
            usize::try_from(address.coordinate().column() - table.range().start().column()).ok()?;
        table
            .columns()
            .get(offset)
            .map(|column| (table.id(), column.id()))
    })
}

pub(crate) fn set_table_header_literal(
    canonical: &mut CanonicalWorkbook,
    address: CellAddress,
    value: ScalarValue,
    spill_claims: &mut SpillClaims,
) -> Result<bool, PrepareError> {
    let Some((table_id, column_id)) = table_header_owner(canonical, address) else {
        return Ok(false);
    };
    let name = excel_header_name(canonical, table_id, column_id, value, address)?;
    rename_table_column(canonical, table_id, column_id, name, spill_claims)?;
    Ok(true)
}

pub(super) fn write_table_headers(
    canonical: &mut CanonicalWorkbook,
    table: &Table,
    spill_claims: &mut SpillClaims,
) -> Result<(), PrepareError> {
    for column in table.columns() {
        let address = table
            .header_cell(column.id())
            .ok_or(PrepareError::UnknownTableColumn {
                table_id: table.id(),
                column_id: column.id(),
            })?;
        write_header_literal(canonical, address, column.name().display(), spill_claims)?;
    }
    Ok(())
}

pub(super) fn write_header_literal(
    canonical: &mut CanonicalWorkbook,
    address: CellAddress,
    display: &str,
    spill_claims: &mut SpillClaims,
) -> Result<(), PrepareError> {
    canonical
        .sheet_mut(address.sheet_id())
        .ok_or(PrepareError::UnknownSheet(address.sheet_id()))?
        .set_literal(address.coordinate(), ScalarValue::Text(display.to_owned()));
    spill_claims.note_literal_write(address);
    Ok(())
}

pub(super) fn next_generated_column_name(
    table_id: TableId,
    columns: &[TableColumn],
) -> Result<TableColumnName, PrepareError> {
    for suffix in 1..=u32::MAX {
        let display = format!("Column{suffix}");
        let lookup = FormulaLookupName::from_normalized(display.to_lowercase())
            .map_err(|_| PrepareError::TableHeaderNameExhausted { table_id })?;
        let candidate = TableColumnName::new(display, lookup)
            .map_err(|_| PrepareError::TableHeaderNameExhausted { table_id })?;
        if columns
            .iter()
            .all(|column| column.name().lookup_key() != candidate.lookup_key())
        {
            return Ok(candidate);
        }
    }
    Err(PrepareError::TableHeaderNameExhausted { table_id })
}

fn excel_header_name(
    canonical: &CanonicalWorkbook,
    table_id: TableId,
    column_id: TableColumnId,
    value: ScalarValue,
    address: CellAddress,
) -> Result<TableColumnName, PrepareError> {
    let table = canonical
        .table(table_id)
        .ok_or(PrepareError::UnknownTable(table_id))?;
    let requested = header_text(value);
    if let Some(display) = requested {
        let candidate = header_name_from_display(display.clone(), address)?;
        if header_name_available(table, column_id, &candidate) {
            return Ok(candidate);
        }
        for suffix in 2..=u32::MAX {
            let candidate = header_name_from_display(format!("{display}{suffix}"), address)?;
            if header_name_available(table, column_id, &candidate) {
                return Ok(candidate);
            }
        }
    } else {
        for suffix in 1..=u32::MAX {
            let candidate = header_name_from_display(format!("Column{suffix}"), address)?;
            if header_name_available(table, column_id, &candidate) {
                return Ok(candidate);
            }
        }
    }
    Err(PrepareError::TableHeaderNameExhausted { table_id })
}

fn header_name_available(table: &Table, column_id: TableColumnId, name: &TableColumnName) -> bool {
    table
        .columns()
        .iter()
        .all(|column| column.id() == column_id || column.name().lookup_key() != name.lookup_key())
}

fn header_name_from_display(
    display: String,
    address: CellAddress,
) -> Result<TableColumnName, PrepareError> {
    let lookup = FormulaLookupName::from_normalized(display.to_lowercase())
        .map_err(|_| PrepareError::InvalidTableHeaderValue { address })?;
    TableColumnName::new(display, lookup)
        .map_err(|_| PrepareError::InvalidTableHeaderValue { address })
}

fn header_text(value: ScalarValue) -> Option<String> {
    match value {
        ScalarValue::Blank => None,
        ScalarValue::Number(number) => Some(number.get().to_string()),
        ScalarValue::Text(text) => (!text.trim().is_empty()).then_some(text),
        ScalarValue::Boolean(value) => Some(if value { "TRUE" } else { "FALSE" }.to_owned()),
        ScalarValue::Error(error) => Some(spreadsheet_error_text(error).to_owned()),
    }
}

const fn spreadsheet_error_text(error: SpreadsheetError) -> &'static str {
    match error {
        SpreadsheetError::Null => "#NULL!",
        SpreadsheetError::DivisionByZero => "#DIV/0!",
        SpreadsheetError::Value => "#VALUE!",
        SpreadsheetError::Reference => "#REF!",
        SpreadsheetError::Name => "#NAME?",
        SpreadsheetError::Number => "#NUM!",
        SpreadsheetError::NotAvailable => "#N/A",
        SpreadsheetError::Spill => "#SPILL!",
        SpreadsheetError::Calculation => "#CALC!",
        SpreadsheetError::CircularReference => "#CIRCULAR!",
    }
}
