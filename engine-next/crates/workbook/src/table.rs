//! Canonical table identity, spelling, columns, and header/data footprint.

use std::fmt;
use std::sync::Arc;

use msheet_next_formula::FormulaLookupName;
use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellRange, CellsDownInsertion, CellsLeftDeletion,
    CellsRightInsertion, CellsUpDeletion, ColumnDeletion, ColumnInsertion, RangeCopy, RangeMove,
    RowDeletion, RowInsertion, SheetId, TableColumnId, TableId,
};

use crate::{CanonicalWorkbook, CommandResult, PrepareError};

/// Failure to construct a canonical table or table-column spelling.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum TableNameError {
    /// Display text is empty or whitespace.
    EmptyDisplayName,
    /// The supplied normalized form is empty or whitespace.
    EmptyLookupKey,
}

impl fmt::Display for TableNameError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "invalid table name: {self:?}")
    }
}

impl std::error::Error for TableNameError {}

/// Table display text paired with its boundary-normalized lookup key.
#[derive(Clone, Debug, Eq, Hash, PartialEq)]
pub struct TableName {
    display: String,
    lookup_key: FormulaLookupName,
}

impl TableName {
    /// Constructs a table name from display text and a normalized key.
    ///
    /// # Errors
    ///
    /// Returns [`TableNameError::EmptyDisplayName`] for empty display text.
    pub fn new(
        display: impl Into<String>,
        lookup_key: FormulaLookupName,
    ) -> Result<Self, TableNameError> {
        let display = display.into();
        if display.trim().is_empty() {
            return Err(TableNameError::EmptyDisplayName);
        }
        Ok(Self {
            display,
            lookup_key,
        })
    }

    /// Constructs a table name whose display text is already normalized.
    ///
    /// # Errors
    ///
    /// Returns [`TableNameError`] when the normalized value is empty.
    pub fn from_normalized(normalized: impl Into<String>) -> Result<Self, TableNameError> {
        let normalized = normalized.into();
        let lookup_key = FormulaLookupName::from_normalized(normalized.clone())
            .map_err(|_| TableNameError::EmptyLookupKey)?;
        Self::new(normalized, lookup_key)
    }

    /// Returns the authored display spelling.
    #[must_use]
    pub fn display(&self) -> &str {
        &self.display
    }

    /// Returns the normalized lookup key.
    #[must_use]
    pub const fn lookup_key(&self) -> &FormulaLookupName {
        &self.lookup_key
    }
}

/// Table-column display text paired with its boundary-normalized lookup key.
#[derive(Clone, Debug, Eq, Hash, PartialEq)]
pub struct TableColumnName(TableName);

impl TableColumnName {
    /// Constructs a column name from display text and a normalized key.
    ///
    /// # Errors
    ///
    /// Returns [`TableNameError::EmptyDisplayName`] for empty display text.
    pub fn new(
        display: impl Into<String>,
        lookup_key: FormulaLookupName,
    ) -> Result<Self, TableNameError> {
        TableName::new(display, lookup_key).map(Self)
    }

    /// Constructs a column name whose display text is already normalized.
    ///
    /// # Errors
    ///
    /// Returns [`TableNameError`] when the normalized value is empty.
    pub fn from_normalized(normalized: impl Into<String>) -> Result<Self, TableNameError> {
        TableName::from_normalized(normalized).map(Self)
    }

    /// Returns the authored display spelling.
    #[must_use]
    pub fn display(&self) -> &str {
        self.0.display()
    }

    /// Returns the normalized lookup key.
    #[must_use]
    pub const fn lookup_key(&self) -> &FormulaLookupName {
        self.0.lookup_key()
    }
}

/// Failure to construct a canonical header-plus-data table definition.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum TableDefinitionError {
    /// A table requires one header row and at least one data row.
    MissingDataRow,
    /// The footprint width and supplied column count differ.
    ColumnCountMismatch,
    /// Two columns have the same normalized lookup key.
    DuplicateColumnName,
}

impl fmt::Display for TableDefinitionError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "invalid table definition: {self:?}")
    }
}

impl std::error::Error for TableDefinitionError {}

/// One stable canonical table column.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct TableColumn {
    id: TableColumnId,
    name: TableColumnName,
}

impl TableColumn {
    /// Constructs one stable table column.
    #[must_use]
    pub const fn new(id: TableColumnId, name: TableColumnName) -> Self {
        Self { id, name }
    }

    /// Returns the stable column identity.
    #[must_use]
    pub const fn id(&self) -> TableColumnId {
        self.id
    }

    /// Returns the current canonical spelling.
    #[must_use]
    pub const fn name(&self) -> &TableColumnName {
        &self.name
    }

    fn rename(&mut self, name: TableColumnName) {
        self.name = name;
    }
}

/// One stable canonical table with a header row and data-body rows.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct Table {
    id: TableId,
    name: TableName,
    range: CellRange,
    columns: Arc<Vec<TableColumn>>,
}

impl Table {
    /// Constructs a canonical table after validating its bounded shape.
    ///
    /// # Errors
    ///
    /// Returns [`TableDefinitionError`] when the footprint and columns do not
    /// form one non-empty header-plus-data table.
    pub fn new(
        id: TableId,
        name: TableName,
        range: CellRange,
        columns: Vec<TableColumn>,
    ) -> Result<Self, TableDefinitionError> {
        validate_shape(range, &columns)?;
        Ok(Self {
            id,
            name,
            range,
            columns: Arc::new(columns),
        })
    }

    /// Returns the stable table identity.
    #[must_use]
    pub const fn id(&self) -> TableId {
        self.id
    }

    /// Returns the current canonical table spelling.
    #[must_use]
    pub const fn name(&self) -> &TableName {
        &self.name
    }

    /// Returns the complete header-plus-data footprint.
    #[must_use]
    pub const fn range(&self) -> CellRange {
        self.range
    }

    /// Returns stable columns in positional order.
    #[must_use]
    pub fn columns(&self) -> &[TableColumn] {
        &self.columns
    }

    /// Returns one column by stable identity.
    #[must_use]
    pub fn column(&self, column_id: TableColumnId) -> Option<&TableColumn> {
        self.columns.iter().find(|column| column.id() == column_id)
    }

    /// Returns the header-excluding data-body range.
    #[must_use]
    pub fn data_range(&self) -> CellRange {
        CellRange::new(
            self.range.sheet_id(),
            CellCoordinate::new(self.range.start().row() + 1, self.range.start().column()),
            self.range.end_exclusive(),
        )
        .unwrap_or(self.range)
    }

    /// Returns one header-excluding data column by stable identity.
    #[must_use]
    pub fn column_range(&self, column_id: TableColumnId) -> Option<CellRange> {
        let offset = u32::try_from(
            self.columns
                .iter()
                .position(|column| column.id() == column_id)?,
        )
        .ok()?;
        let column = self.range.start().column().checked_add(offset)?;
        let end_column = column.checked_add(1)?;
        CellRange::new(
            self.range.sheet_id(),
            CellCoordinate::new(self.range.start().row() + 1, column),
            CellCoordinate::new(self.range.end_exclusive().row(), end_column),
        )
        .ok()
    }

    /// Resolves one current-row column cell within the data body.
    #[must_use]
    pub fn current_row_cell(
        &self,
        column_id: TableColumnId,
        formula_address: CellAddress,
    ) -> Option<CellAddress> {
        let range = self.column_range(column_id)?;
        let row = formula_address.coordinate().row();
        (formula_address.sheet_id() == range.sheet_id()
            && row >= range.start().row()
            && row < range.end_exclusive().row())
        .then(|| {
            CellAddress::new(
                range.sheet_id(),
                CellCoordinate::new(row, range.start().column()),
            )
        })
    }

    pub(crate) fn rename(&mut self, name: TableName) {
        self.name = name;
    }

    pub(crate) fn rename_column(
        &mut self,
        column_id: TableColumnId,
        name: TableColumnName,
    ) -> bool {
        let Some(column) = Arc::make_mut(&mut self.columns)
            .iter_mut()
            .find(|column| column.id() == column_id)
        else {
            return false;
        };
        column.rename(name);
        true
    }

    pub(crate) fn replace_range(&mut self, range: CellRange) {
        self.range = range;
    }
}

fn validate_shape(range: CellRange, columns: &[TableColumn]) -> Result<(), TableDefinitionError> {
    if range.end_exclusive().row() - range.start().row() < 2 {
        return Err(TableDefinitionError::MissingDataRow);
    }
    let width = range.end_exclusive().column() - range.start().column();
    if usize::try_from(width).ok() != Some(columns.len()) {
        return Err(TableDefinitionError::ColumnCountMismatch);
    }
    for (index, column) in columns.iter().enumerate() {
        if columns[..index]
            .iter()
            .any(|other| other.name().lookup_key() == column.name().lookup_key())
        {
            return Err(TableDefinitionError::DuplicateColumnName);
        }
    }
    Ok(())
}

pub(crate) struct TableIdAllocator {
    next_token: Option<u128>,
}

impl TableIdAllocator {
    pub(crate) const fn new(next_token: Option<u128>) -> Self {
        Self { next_token }
    }

    pub(crate) fn allocate(&mut self) -> Result<TableId, PrepareError> {
        let token = self
            .next_token
            .ok_or(PrepareError::TableIdentityExhausted)?;
        let id = TableId::new(token).map_err(|_| PrepareError::TableIdentityExhausted)?;
        self.next_token = token.checked_add(1);
        Ok(id)
    }

    pub(crate) const fn next_token(&self) -> Option<u128> {
        self.next_token
    }
}

pub(crate) struct TableColumnIdAllocator {
    next_token: Option<u128>,
}

pub(crate) struct TableIdentityAllocators<'a> {
    pub(crate) table: &'a mut TableIdAllocator,
    pub(crate) column: &'a mut TableColumnIdAllocator,
}

impl TableColumnIdAllocator {
    pub(crate) const fn new(next_token: Option<u128>) -> Self {
        Self { next_token }
    }

    pub(crate) fn allocate(&mut self) -> Result<TableColumnId, PrepareError> {
        let token = self
            .next_token
            .ok_or(PrepareError::TableColumnIdentityExhausted)?;
        let id =
            TableColumnId::new(token).map_err(|_| PrepareError::TableColumnIdentityExhausted)?;
        self.next_token = token.checked_add(1);
        Ok(id)
    }

    pub(crate) const fn next_token(&self) -> Option<u128> {
        self.next_token
    }
}

pub(crate) fn create_table(
    canonical: &mut CanonicalWorkbook,
    name: TableName,
    range: CellRange,
    column_names: Vec<TableColumnName>,
    identities: &mut TableIdentityAllocators<'_>,
) -> Result<CommandResult, PrepareError> {
    ensure_sheet_exists(canonical, range.sheet_id())?;
    ensure_unique_table_name(canonical, &name, None)?;
    ensure_unoccupied_range(canonical, range, None)?;
    let table_id = identities.table.allocate()?;
    let columns = column_names
        .into_iter()
        .map(|column_name| {
            identities
                .column
                .allocate()
                .map(|column_id| TableColumn::new(column_id, column_name))
        })
        .collect::<Result<Vec<_>, _>>()?;
    let table = Table::new(table_id, name, range, columns)
        .map_err(|reason| PrepareError::InvalidTableDefinition { table_id, reason })?;
    let column_ids = table.columns().iter().map(TableColumn::id).collect();
    canonical.push_table(table);
    Ok(CommandResult::TableCreated {
        table_id,
        column_ids,
    })
}

pub(crate) fn rename_table(
    canonical: &mut CanonicalWorkbook,
    table_id: TableId,
    name: TableName,
) -> Result<CommandResult, PrepareError> {
    canonical
        .table(table_id)
        .ok_or(PrepareError::UnknownTable(table_id))?;
    ensure_unique_table_name(canonical, &name, Some(table_id))?;
    canonical
        .table_mut(table_id)
        .ok_or(PrepareError::UnknownTable(table_id))?
        .rename(name);
    Ok(CommandResult::TableRenamed { table_id })
}

pub(crate) fn rename_table_column(
    canonical: &mut CanonicalWorkbook,
    table_id: TableId,
    column_id: TableColumnId,
    name: TableColumnName,
) -> Result<CommandResult, PrepareError> {
    let table = canonical
        .table(table_id)
        .ok_or(PrepareError::UnknownTable(table_id))?;
    if table.column(column_id).is_none() {
        return Err(PrepareError::UnknownTableColumn {
            table_id,
            column_id,
        });
    }
    if table
        .columns()
        .iter()
        .any(|column| column.id() != column_id && column.name().lookup_key() == name.lookup_key())
    {
        return Err(PrepareError::DuplicateTableColumnName { table_id, name });
    }
    canonical
        .table_mut(table_id)
        .ok_or(PrepareError::UnknownTable(table_id))?
        .rename_column(column_id, name);
    Ok(CommandResult::TableColumnRenamed {
        table_id,
        column_id,
    })
}

pub(crate) fn resize_table(
    canonical: &mut CanonicalWorkbook,
    table_id: TableId,
    range: CellRange,
) -> Result<CommandResult, PrepareError> {
    let table = canonical
        .table(table_id)
        .ok_or(PrepareError::UnknownTable(table_id))?;
    let previous = table.range();
    if range.sheet_id() != previous.sheet_id()
        || range.start() != previous.start()
        || range.end_exclusive().column() != previous.end_exclusive().column()
    {
        return Err(PrepareError::UnsupportedTableResize { table_id });
    }
    validate_shape(range, table.columns())
        .map_err(|reason| PrepareError::InvalidTableDefinition { table_id, reason })?;
    ensure_unoccupied_range(canonical, range, Some(table_id))?;
    canonical
        .table_mut(table_id)
        .ok_or(PrepareError::UnknownTable(table_id))?
        .replace_range(range);
    Ok(CommandResult::TableResized { table_id })
}

pub(crate) fn delete_table(
    canonical: &mut CanonicalWorkbook,
    table_id: TableId,
) -> Result<CommandResult, PrepareError> {
    canonical
        .remove_table(table_id)
        .ok_or(PrepareError::UnknownTable(table_id))?;
    Ok(CommandResult::TableDeleted { table_id })
}

fn ensure_unique_table_name(
    canonical: &CanonicalWorkbook,
    name: &TableName,
    excluded: Option<TableId>,
) -> Result<(), PrepareError> {
    if canonical
        .tables()
        .iter()
        .any(|table| Some(table.id()) != excluded && table.name().lookup_key() == name.lookup_key())
    {
        Err(PrepareError::DuplicateTableName(name.clone()))
    } else {
        Ok(())
    }
}

fn ensure_unoccupied_range(
    canonical: &CanonicalWorkbook,
    range: CellRange,
    excluded: Option<TableId>,
) -> Result<(), PrepareError> {
    if let Some(table) = canonical
        .tables()
        .iter()
        .find(|table| Some(table.id()) != excluded && ranges_intersect(table.range(), range))
    {
        Err(PrepareError::OverlappingTable {
            existing_table_id: table.id(),
        })
    } else {
        Ok(())
    }
}

pub(crate) fn ranges_intersect(left: CellRange, right: CellRange) -> bool {
    left.sheet_id() == right.sheet_id()
        && left.start().row() < right.end_exclusive().row()
        && right.start().row() < left.end_exclusive().row()
        && left.start().column() < right.end_exclusive().column()
        && right.start().column() < left.end_exclusive().column()
}

fn ensure_sheet_exists(
    canonical: &CanonicalWorkbook,
    sheet_id: SheetId,
) -> Result<(), PrepareError> {
    canonical
        .sheet(sheet_id)
        .map(|_| ())
        .ok_or(PrepareError::UnknownSheet(sheet_id))
}

pub(crate) fn insert_rows(
    canonical: &mut CanonicalWorkbook,
    insertion: RowInsertion,
) -> Result<(), PrepareError> {
    translate_tables(canonical, |table| {
        let range = table.range();
        if range.sheet_id() != insertion.sheet_id()
            || insertion.start_row() >= range.end_exclusive().row()
        {
            return Ok(range);
        }
        if insertion.start_row() > range.start().row() {
            return Err(touches(table.id()));
        }
        shift_range(range, insertion.count().get(), 0)
    })
}

pub(crate) fn delete_rows(
    canonical: &mut CanonicalWorkbook,
    deletion: RowDeletion,
) -> Result<(), PrepareError> {
    translate_tables(canonical, |table| {
        let range = table.range();
        if range.sheet_id() != deletion.sheet_id()
            || deletion.start_row() >= range.end_exclusive().row()
        {
            return Ok(range);
        }
        let deleted_end = u64::from(deletion.start_row()) + u64::from(deletion.count().get());
        if deleted_end > u64::from(range.start().row()) {
            return Err(touches(table.id()));
        }
        shift_range_back(range, deletion.count().get(), 0)
    })
}

pub(crate) fn insert_columns(
    canonical: &mut CanonicalWorkbook,
    insertion: ColumnInsertion,
) -> Result<(), PrepareError> {
    translate_tables(canonical, |table| {
        let range = table.range();
        if range.sheet_id() != insertion.sheet_id()
            || insertion.start_column() >= range.end_exclusive().column()
        {
            return Ok(range);
        }
        if insertion.start_column() > range.start().column() {
            return Err(touches(table.id()));
        }
        shift_range(range, 0, insertion.count().get())
    })
}

pub(crate) fn delete_columns(
    canonical: &mut CanonicalWorkbook,
    deletion: ColumnDeletion,
) -> Result<(), PrepareError> {
    translate_tables(canonical, |table| {
        let range = table.range();
        if range.sheet_id() != deletion.sheet_id()
            || deletion.start_column() >= range.end_exclusive().column()
        {
            return Ok(range);
        }
        let deleted_end = u64::from(deletion.start_column()) + u64::from(deletion.count().get());
        if deleted_end > u64::from(range.start().column()) {
            return Err(touches(table.id()));
        }
        shift_range_back(range, 0, deletion.count().get())
    })
}

pub(crate) fn insert_cells_down(
    canonical: &mut CanonicalWorkbook,
    insertion: CellsDownInsertion,
) -> Result<(), PrepareError> {
    translate_tables(canonical, |table| {
        let range = table.range();
        if range.sheet_id() != insertion.sheet_id()
            || range.end_exclusive().row() <= insertion.start_row()
            || !intervals_overlap(
                range.start().column(),
                range.end_exclusive().column(),
                insertion.start_column(),
                lane_end(insertion.start_column(), insertion.column_count().get()),
            )
        {
            return Ok(range);
        }
        let covers_width = insertion.start_column() <= range.start().column()
            && lane_end(insertion.start_column(), insertion.column_count().get())
                >= u64::from(range.end_exclusive().column());
        if !covers_width || insertion.start_row() > range.start().row() {
            return Err(touches(table.id()));
        }
        shift_range(range, insertion.count().get(), 0)
    })
}

pub(crate) fn delete_cells_up(
    canonical: &mut CanonicalWorkbook,
    deletion: CellsUpDeletion,
) -> Result<(), PrepareError> {
    translate_tables(canonical, |table| {
        let range = table.range();
        if range.sheet_id() != deletion.sheet_id()
            || range.end_exclusive().row() <= deletion.start_row()
            || !intervals_overlap(
                range.start().column(),
                range.end_exclusive().column(),
                deletion.start_column(),
                lane_end(deletion.start_column(), deletion.column_count().get()),
            )
        {
            return Ok(range);
        }
        let covers_width = deletion.start_column() <= range.start().column()
            && lane_end(deletion.start_column(), deletion.column_count().get())
                >= u64::from(range.end_exclusive().column());
        let deleted_end = u64::from(deletion.start_row()) + u64::from(deletion.count().get());
        if !covers_width || deleted_end > u64::from(range.start().row()) {
            return Err(touches(table.id()));
        }
        shift_range_back(range, deletion.count().get(), 0)
    })
}

pub(crate) fn insert_cells_right(
    canonical: &mut CanonicalWorkbook,
    insertion: CellsRightInsertion,
) -> Result<(), PrepareError> {
    translate_tables(canonical, |table| {
        let range = table.range();
        if range.sheet_id() != insertion.sheet_id()
            || range.end_exclusive().column() <= insertion.start_column()
            || !intervals_overlap(
                range.start().row(),
                range.end_exclusive().row(),
                insertion.start_row(),
                lane_end(insertion.start_row(), insertion.row_count().get()),
            )
        {
            return Ok(range);
        }
        let covers_height = insertion.start_row() <= range.start().row()
            && lane_end(insertion.start_row(), insertion.row_count().get())
                >= u64::from(range.end_exclusive().row());
        if !covers_height || insertion.start_column() > range.start().column() {
            return Err(touches(table.id()));
        }
        shift_range(range, 0, insertion.count().get())
    })
}

pub(crate) fn delete_cells_left(
    canonical: &mut CanonicalWorkbook,
    deletion: CellsLeftDeletion,
) -> Result<(), PrepareError> {
    translate_tables(canonical, |table| {
        let range = table.range();
        if range.sheet_id() != deletion.sheet_id()
            || range.end_exclusive().column() <= deletion.start_column()
            || !intervals_overlap(
                range.start().row(),
                range.end_exclusive().row(),
                deletion.start_row(),
                lane_end(deletion.start_row(), deletion.row_count().get()),
            )
        {
            return Ok(range);
        }
        let covers_height = deletion.start_row() <= range.start().row()
            && lane_end(deletion.start_row(), deletion.row_count().get())
                >= u64::from(range.end_exclusive().row());
        let deleted_end = u64::from(deletion.start_column()) + u64::from(deletion.count().get());
        if !covers_height || deleted_end > u64::from(range.start().column()) {
            return Err(touches(table.id()));
        }
        shift_range_back(range, 0, deletion.count().get())
    })
}

pub(crate) fn ensure_range_move_clear(
    canonical: &CanonicalWorkbook,
    movement: RangeMove,
) -> Result<(), PrepareError> {
    ensure_ranges_clear(canonical, movement.source(), movement.target())
}

pub(crate) fn ensure_range_copy_clear(
    canonical: &CanonicalWorkbook,
    copying: RangeCopy,
) -> Result<(), PrepareError> {
    ensure_ranges_clear(canonical, copying.source(), copying.target())
}

fn ensure_ranges_clear(
    canonical: &CanonicalWorkbook,
    source: CellRange,
    target: CellRange,
) -> Result<(), PrepareError> {
    canonical.tables().iter().try_for_each(|table| {
        if ranges_intersect(table.range(), source) || ranges_intersect(table.range(), target) {
            Err(touches(table.id()))
        } else {
            Ok(())
        }
    })
}

fn translate_tables(
    canonical: &mut CanonicalWorkbook,
    mut translate: impl FnMut(&Table) -> Result<CellRange, PrepareError>,
) -> Result<(), PrepareError> {
    let replacements = canonical
        .tables()
        .iter()
        .map(|table| translate(table).map(|range| (table.id(), range)))
        .collect::<Result<Vec<_>, _>>()?;
    for (table_id, range) in replacements {
        canonical
            .table_mut(table_id)
            .ok_or(PrepareError::UnknownTable(table_id))?
            .replace_range(range);
    }
    Ok(())
}

fn shift_range(range: CellRange, rows: u32, columns: u32) -> Result<CellRange, PrepareError> {
    let start_row = range.start().row().checked_add(rows);
    let end_row = range.end_exclusive().row().checked_add(rows);
    let start_column = range.start().column().checked_add(columns);
    let end_column = range.end_exclusive().column().checked_add(columns);
    let (Some(start_row), Some(end_row), Some(start_column), Some(end_column)) =
        (start_row, end_row, start_column, end_column)
    else {
        return Err(PrepareError::StructuralEditCoordinateOverflow(
            CellAddress::new(range.sheet_id(), range.start()),
        ));
    };
    CellRange::new(
        range.sheet_id(),
        CellCoordinate::new(start_row, start_column),
        CellCoordinate::new(end_row, end_column),
    )
    .map_err(|_| {
        PrepareError::StructuralEditCoordinateOverflow(CellAddress::new(
            range.sheet_id(),
            range.start(),
        ))
    })
}

fn shift_range_back(range: CellRange, rows: u32, columns: u32) -> Result<CellRange, PrepareError> {
    let start = CellCoordinate::new(range.start().row() - rows, range.start().column() - columns);
    let end = CellCoordinate::new(
        range.end_exclusive().row() - rows,
        range.end_exclusive().column() - columns,
    );
    CellRange::new(range.sheet_id(), start, end).map_err(|_| touches_table_range(range))
}

fn intervals_overlap(start: u32, end: u32, other_start: u32, other_end: u64) -> bool {
    u64::from(start) < other_end && u64::from(other_start) < u64::from(end)
}

fn lane_end(start: u32, count: u32) -> u64 {
    u64::from(start) + u64::from(count)
}

const fn touches(table_id: TableId) -> PrepareError {
    PrepareError::StructuralEditTouchesTable { table_id }
}

fn touches_table_range(range: CellRange) -> PrepareError {
    PrepareError::StructuralEditCoordinateOverflow(CellAddress::new(
        range.sheet_id(),
        range.start(),
    ))
}
