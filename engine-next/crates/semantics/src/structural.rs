//! Normalized positional algebra for implemented structural edits.

use std::fmt;
use std::num::NonZeroU32;

use crate::{CellAddress, CellCoordinate, CellRange, SheetId};

/// Failure to normalize a rectangular range move.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum RangeMoveError {
    /// The same-shaped target rectangle leaves the representable range domain.
    TargetOutOfBounds,
}

/// Failure to normalize a rectangular range copy.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum RangeCopyError {
    /// The same-shaped target rectangle leaves the representable range domain.
    TargetOutOfBounds,
}

impl fmt::Display for RangeCopyError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("range-copy target leaves the coordinate domain")
    }
}

impl std::error::Error for RangeCopyError {}

impl fmt::Display for RangeMoveError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("range-move target leaves the coordinate domain")
    }
}

impl std::error::Error for RangeMoveError {}

/// One normalized rectangular move from a source range to a same-shaped target.
///
/// Formula placement maps source addresses to corresponding target addresses
/// and leaves all others fixed. Direct-cell targets use the separate
/// [`RangeMove::transform_target_address`] projection because destination-only
/// cells are overwritten rather than retained at their old identity.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct RangeMove {
    source: CellRange,
    target: CellRange,
}

/// One normalized rectangular copy from a source range to a same-shaped target.
///
/// The source remains in place. [`RangeCopy::transform_source_address`] maps
/// source payload placements to corresponding destination placements and leaves
/// addresses outside the source fixed; it is not an external-reference
/// transform.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct RangeCopy {
    source: CellRange,
    target: CellRange,
}

/// One normalized bounded insertion that shifts cells down within a column lane.
///
/// Coordinates on another worksheet, outside the bounded column lane, or above
/// `start_row` remain fixed. Other coordinates move down by `count`; a mapping
/// outside the `u32` coordinate domain is rejected by returning `None`.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct CellsDownInsertion {
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
    start_column: u32,
    column_count: NonZeroU32,
}

/// One normalized bounded insertion that shifts cells right within a row lane.
///
/// Coordinates on another worksheet, outside the bounded row lane, or before
/// `start_column` remain fixed. Other coordinates move right by `count`; a
/// mapping outside the `u32` coordinate domain is rejected by returning `None`.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct CellsRightInsertion {
    sheet_id: SheetId,
    start_row: u32,
    row_count: NonZeroU32,
    start_column: u32,
    count: NonZeroU32,
}

/// One normalized bounded deletion that shifts cells up within a column lane.
///
/// Coordinates on another worksheet, outside the bounded column lane, or above
/// `start_row` remain fixed. Coordinates inside the deleted row interval are
/// removed; later coordinates move up by `count`.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct CellsUpDeletion {
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
    start_column: u32,
    column_count: NonZeroU32,
}

/// One normalized bounded deletion that shifts cells left within a row lane.
///
/// Coordinates on another worksheet, outside the bounded row lane, or before
/// `start_column` remain fixed. Coordinates inside the deleted column interval
/// are removed; later coordinates move left by `count`.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct CellsLeftDeletion {
    sheet_id: SheetId,
    start_row: u32,
    row_count: NonZeroU32,
    start_column: u32,
    count: NonZeroU32,
}

/// One normalized whole-column insertion on a stable worksheet.
///
/// Coordinates before `start_column` remain fixed. Coordinates at or after the
/// insertion move right by `count`; a mapping outside the `u32` coordinate
/// domain is rejected by returning `None`.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct ColumnInsertion {
    sheet_id: SheetId,
    start_column: u32,
    count: NonZeroU32,
}

/// One normalized whole-column deletion on a stable worksheet.
///
/// Coordinates before `start_column` remain fixed. Coordinates inside the
/// deleted interval are removed. Later coordinates move left by `count`.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct ColumnDeletion {
    sheet_id: SheetId,
    start_column: u32,
    count: NonZeroU32,
}

/// One normalized whole-row insertion on a stable worksheet.
///
/// Coordinates before `start_row` remain fixed. Coordinates at or after the
/// insertion move down by `count`; a mapping outside the `u32` coordinate
/// domain is rejected by returning `None`.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct RowInsertion {
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
}

/// One normalized whole-row deletion on a stable worksheet.
///
/// Coordinates before `start_row` remain fixed. Coordinates inside the
/// deleted interval are removed. Later coordinates move up by `count`.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct RowDeletion {
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
}

impl RangeMove {
    /// Constructs a normalized range move from a source and target top-left.
    ///
    /// # Errors
    ///
    /// Returns [`RangeMoveError::TargetOutOfBounds`] when the same-shaped target
    /// rectangle cannot be represented.
    pub fn new(source: CellRange, target_start: CellAddress) -> Result<Self, RangeMoveError> {
        let row_count = source.end_exclusive().row() - source.start().row();
        let column_count = source.end_exclusive().column() - source.start().column();
        let target_end = CellCoordinate::new(
            target_start
                .coordinate()
                .row()
                .checked_add(row_count)
                .ok_or(RangeMoveError::TargetOutOfBounds)?,
            target_start
                .coordinate()
                .column()
                .checked_add(column_count)
                .ok_or(RangeMoveError::TargetOutOfBounds)?,
        );
        let target = CellRange::new(
            target_start.sheet_id(),
            target_start.coordinate(),
            target_end,
        )
        .map_err(|_| RangeMoveError::TargetOutOfBounds)?;
        Ok(Self { source, target })
    }

    /// Returns the before-state source rectangle.
    #[must_use]
    pub const fn source(self) -> CellRange {
        self.source
    }

    /// Returns the same-shaped destination rectangle.
    #[must_use]
    pub const fn target(self) -> CellRange {
        self.target
    }

    /// Returns whether source and target are the identical rectangle.
    #[must_use]
    pub fn is_identity(self) -> bool {
        self.source == self.target
    }

    /// Maps one before-edit address through the move's semantic target transform.
    #[must_use]
    pub fn transform_address(self, address: CellAddress) -> CellAddress {
        if !self.source.contains(address) {
            return address;
        }
        let row_offset = address.coordinate().row() - self.source.start().row();
        let column_offset = address.coordinate().column() - self.source.start().column();
        CellAddress::new(
            self.target.sheet_id(),
            CellCoordinate::new(
                self.target.start().row() + row_offset,
                self.target.start().column() + column_offset,
            ),
        )
    }

    /// Maps one direct-cell target through source-following and destination
    /// overwrite.
    ///
    /// Source membership wins for overlapping moves. A source target follows
    /// to its corresponding destination, a destination-only target is removed,
    /// and every other target remains fixed.
    #[must_use]
    pub fn transform_target_address(self, address: CellAddress) -> Option<CellAddress> {
        if self.source.contains(address) {
            return Some(self.transform_address(address));
        }
        if self.target.contains(address) {
            return None;
        }
        Some(address)
    }
}

impl RangeCopy {
    /// Constructs a normalized range copy from a source and target top-left.
    ///
    /// # Errors
    ///
    /// Returns [`RangeCopyError::TargetOutOfBounds`] when the same-shaped target
    /// rectangle cannot be represented.
    pub fn new(source: CellRange, target_start: CellAddress) -> Result<Self, RangeCopyError> {
        let row_count = source.end_exclusive().row() - source.start().row();
        let column_count = source.end_exclusive().column() - source.start().column();
        let target_end = CellCoordinate::new(
            target_start
                .coordinate()
                .row()
                .checked_add(row_count)
                .ok_or(RangeCopyError::TargetOutOfBounds)?,
            target_start
                .coordinate()
                .column()
                .checked_add(column_count)
                .ok_or(RangeCopyError::TargetOutOfBounds)?,
        );
        let target = CellRange::new(
            target_start.sheet_id(),
            target_start.coordinate(),
            target_end,
        )
        .map_err(|_| RangeCopyError::TargetOutOfBounds)?;
        Ok(Self { source, target })
    }

    /// Returns the before-state source rectangle.
    #[must_use]
    pub const fn source(self) -> CellRange {
        self.source
    }

    /// Returns the same-shaped destination rectangle.
    #[must_use]
    pub const fn target(self) -> CellRange {
        self.target
    }

    /// Returns whether source and target are the identical rectangle.
    #[must_use]
    pub fn is_identity(self) -> bool {
        self.source == self.target
    }

    /// Maps one source payload address to its corresponding destination.
    #[must_use]
    pub fn transform_source_address(self, address: CellAddress) -> CellAddress {
        if !self.source.contains(address) {
            return address;
        }
        let row_offset = address.coordinate().row() - self.source.start().row();
        let column_offset = address.coordinate().column() - self.source.start().column();
        CellAddress::new(
            self.target.sheet_id(),
            CellCoordinate::new(
                self.target.start().row() + row_offset,
                self.target.start().column() + column_offset,
            ),
        )
    }
}

impl CellsDownInsertion {
    /// Constructs a normalized bounded downward cell insertion.
    #[must_use]
    pub const fn new(
        sheet_id: SheetId,
        start_row: u32,
        count: NonZeroU32,
        start_column: u32,
        column_count: NonZeroU32,
    ) -> Self {
        Self {
            sheet_id,
            start_row,
            count,
            start_column,
            column_count,
        }
    }

    /// Returns the worksheet containing the bounded lane.
    #[must_use]
    pub const fn sheet_id(self) -> SheetId {
        self.sheet_id
    }

    /// Returns the first zero-based row shifted within the lane.
    #[must_use]
    pub const fn start_row(self) -> u32 {
        self.start_row
    }

    /// Returns the non-zero downward shift count.
    #[must_use]
    pub const fn count(self) -> NonZeroU32 {
        self.count
    }

    /// Returns the first zero-based column in the bounded lane.
    #[must_use]
    pub const fn start_column(self) -> u32 {
        self.start_column
    }

    /// Returns the non-zero number of columns in the bounded lane.
    #[must_use]
    pub const fn column_count(self) -> NonZeroU32 {
        self.column_count
    }

    /// Returns whether a column belongs to the bounded lane.
    #[must_use]
    pub fn contains_column(self, column: u32) -> bool {
        column >= self.start_column
            && u64::from(column) < u64::from(self.start_column) + u64::from(self.column_count.get())
    }

    /// Returns whether a coordinate moves through this insertion.
    #[must_use]
    pub fn affects_coordinate(self, coordinate: CellCoordinate) -> bool {
        coordinate.row() >= self.start_row && self.contains_column(coordinate.column())
    }

    /// Maps one before-edit coordinate on the edited worksheet.
    #[must_use]
    pub fn transform_coordinate(self, coordinate: CellCoordinate) -> Option<CellCoordinate> {
        if !self.affects_coordinate(coordinate) {
            return Some(coordinate);
        }
        Some(CellCoordinate::new(
            coordinate.row().checked_add(self.count.get())?,
            coordinate.column(),
        ))
    }

    /// Maps one before-edit workbook address.
    #[must_use]
    pub fn transform_address(self, address: CellAddress) -> Option<CellAddress> {
        if address.sheet_id() != self.sheet_id {
            return Some(address);
        }
        Some(CellAddress::new(
            self.sheet_id,
            self.transform_coordinate(address.coordinate())?,
        ))
    }
}

impl CellsRightInsertion {
    /// Constructs a normalized bounded rightward cell insertion.
    #[must_use]
    pub const fn new(
        sheet_id: SheetId,
        start_row: u32,
        row_count: NonZeroU32,
        start_column: u32,
        count: NonZeroU32,
    ) -> Self {
        Self {
            sheet_id,
            start_row,
            row_count,
            start_column,
            count,
        }
    }

    /// Returns the worksheet containing the bounded lane.
    #[must_use]
    pub const fn sheet_id(self) -> SheetId {
        self.sheet_id
    }

    /// Returns the first zero-based row in the bounded lane.
    #[must_use]
    pub const fn start_row(self) -> u32 {
        self.start_row
    }

    /// Returns the non-zero number of rows in the bounded lane.
    #[must_use]
    pub const fn row_count(self) -> NonZeroU32 {
        self.row_count
    }

    /// Returns the first zero-based column shifted within the lane.
    #[must_use]
    pub const fn start_column(self) -> u32 {
        self.start_column
    }

    /// Returns the non-zero rightward shift count.
    #[must_use]
    pub const fn count(self) -> NonZeroU32 {
        self.count
    }

    /// Returns whether a row belongs to the bounded lane.
    #[must_use]
    pub fn contains_row(self, row: u32) -> bool {
        row >= self.start_row
            && u64::from(row) < u64::from(self.start_row) + u64::from(self.row_count.get())
    }

    /// Returns whether a coordinate moves through this insertion.
    #[must_use]
    pub fn affects_coordinate(self, coordinate: CellCoordinate) -> bool {
        coordinate.column() >= self.start_column && self.contains_row(coordinate.row())
    }

    /// Maps one before-edit coordinate on the edited worksheet.
    #[must_use]
    pub fn transform_coordinate(self, coordinate: CellCoordinate) -> Option<CellCoordinate> {
        if !self.affects_coordinate(coordinate) {
            return Some(coordinate);
        }
        Some(CellCoordinate::new(
            coordinate.row(),
            coordinate.column().checked_add(self.count.get())?,
        ))
    }

    /// Maps one before-edit workbook address.
    #[must_use]
    pub fn transform_address(self, address: CellAddress) -> Option<CellAddress> {
        if address.sheet_id() != self.sheet_id {
            return Some(address);
        }
        Some(CellAddress::new(
            self.sheet_id,
            self.transform_coordinate(address.coordinate())?,
        ))
    }
}

impl CellsUpDeletion {
    /// Constructs a normalized bounded upward cell deletion.
    #[must_use]
    pub const fn new(
        sheet_id: SheetId,
        start_row: u32,
        count: NonZeroU32,
        start_column: u32,
        column_count: NonZeroU32,
    ) -> Self {
        Self {
            sheet_id,
            start_row,
            count,
            start_column,
            column_count,
        }
    }

    /// Returns the worksheet containing the bounded lane.
    #[must_use]
    pub const fn sheet_id(self) -> SheetId {
        self.sheet_id
    }

    /// Returns the first zero-based deleted row within the lane.
    #[must_use]
    pub const fn start_row(self) -> u32 {
        self.start_row
    }

    /// Returns the non-zero number of deleted rows and upward shift count.
    #[must_use]
    pub const fn count(self) -> NonZeroU32 {
        self.count
    }

    /// Returns the first zero-based column in the bounded lane.
    #[must_use]
    pub const fn start_column(self) -> u32 {
        self.start_column
    }

    /// Returns the non-zero number of columns in the bounded lane.
    #[must_use]
    pub const fn column_count(self) -> NonZeroU32 {
        self.column_count
    }

    /// Returns whether a column belongs to the bounded lane.
    #[must_use]
    pub fn contains_column(self, column: u32) -> bool {
        column >= self.start_column
            && u64::from(column) < u64::from(self.start_column) + u64::from(self.column_count.get())
    }

    /// Returns whether a row belongs to the deleted before-state interval.
    #[must_use]
    pub fn removes_row(self, row: u32) -> bool {
        row >= self.start_row
            && u64::from(row) < u64::from(self.start_row) + u64::from(self.count.get())
    }

    /// Maps one before-edit coordinate, returning `None` when it is deleted.
    #[must_use]
    pub fn transform_coordinate(self, coordinate: CellCoordinate) -> Option<CellCoordinate> {
        if !self.contains_column(coordinate.column()) || coordinate.row() < self.start_row {
            return Some(coordinate);
        }
        if self.removes_row(coordinate.row()) {
            return None;
        }
        Some(CellCoordinate::new(
            coordinate.row() - self.count.get(),
            coordinate.column(),
        ))
    }

    /// Maps one before-edit workbook address, returning `None` when deleted.
    #[must_use]
    pub fn transform_address(self, address: CellAddress) -> Option<CellAddress> {
        if address.sheet_id() != self.sheet_id {
            return Some(address);
        }
        Some(CellAddress::new(
            self.sheet_id,
            self.transform_coordinate(address.coordinate())?,
        ))
    }
}

impl CellsLeftDeletion {
    /// Constructs a normalized bounded leftward cell deletion.
    #[must_use]
    pub const fn new(
        sheet_id: SheetId,
        start_row: u32,
        row_count: NonZeroU32,
        start_column: u32,
        count: NonZeroU32,
    ) -> Self {
        Self {
            sheet_id,
            start_row,
            row_count,
            start_column,
            count,
        }
    }

    /// Returns the worksheet containing the bounded lane.
    #[must_use]
    pub const fn sheet_id(self) -> SheetId {
        self.sheet_id
    }

    /// Returns the first zero-based row in the bounded lane.
    #[must_use]
    pub const fn start_row(self) -> u32 {
        self.start_row
    }

    /// Returns the non-zero number of rows in the bounded lane.
    #[must_use]
    pub const fn row_count(self) -> NonZeroU32 {
        self.row_count
    }

    /// Returns the first zero-based deleted column within the lane.
    #[must_use]
    pub const fn start_column(self) -> u32 {
        self.start_column
    }

    /// Returns the non-zero number of deleted columns and leftward shift count.
    #[must_use]
    pub const fn count(self) -> NonZeroU32 {
        self.count
    }

    /// Returns whether a row belongs to the bounded lane.
    #[must_use]
    pub fn contains_row(self, row: u32) -> bool {
        row >= self.start_row
            && u64::from(row) < u64::from(self.start_row) + u64::from(self.row_count.get())
    }

    /// Returns whether a column belongs to the deleted before-state interval.
    #[must_use]
    pub fn removes_column(self, column: u32) -> bool {
        column >= self.start_column
            && u64::from(column) < u64::from(self.start_column) + u64::from(self.count.get())
    }

    /// Maps one before-edit coordinate, returning `None` when it is deleted.
    #[must_use]
    pub fn transform_coordinate(self, coordinate: CellCoordinate) -> Option<CellCoordinate> {
        if !self.contains_row(coordinate.row()) || coordinate.column() < self.start_column {
            return Some(coordinate);
        }
        if self.removes_column(coordinate.column()) {
            return None;
        }
        Some(CellCoordinate::new(
            coordinate.row(),
            coordinate.column() - self.count.get(),
        ))
    }

    /// Maps one before-edit workbook address, returning `None` when deleted.
    #[must_use]
    pub fn transform_address(self, address: CellAddress) -> Option<CellAddress> {
        if address.sheet_id() != self.sheet_id {
            return Some(address);
        }
        Some(CellAddress::new(
            self.sheet_id,
            self.transform_coordinate(address.coordinate())?,
        ))
    }
}

impl ColumnInsertion {
    /// Constructs a normalized whole-column insertion.
    #[must_use]
    pub const fn new(sheet_id: SheetId, start_column: u32, count: NonZeroU32) -> Self {
        Self {
            sheet_id,
            start_column,
            count,
        }
    }

    /// Returns the worksheet whose columns are inserted.
    #[must_use]
    pub const fn sheet_id(self) -> SheetId {
        self.sheet_id
    }

    /// Returns the first inserted zero-based column.
    #[must_use]
    pub const fn start_column(self) -> u32 {
        self.start_column
    }

    /// Returns the non-zero number of inserted columns.
    #[must_use]
    pub const fn count(self) -> NonZeroU32 {
        self.count
    }

    /// Maps one before-edit coordinate on the edited worksheet.
    #[must_use]
    pub fn transform_coordinate(self, coordinate: CellCoordinate) -> Option<CellCoordinate> {
        if coordinate.column() < self.start_column {
            return Some(coordinate);
        }
        Some(CellCoordinate::new(
            coordinate.row(),
            coordinate.column().checked_add(self.count.get())?,
        ))
    }

    /// Maps one before-edit workbook address.
    #[must_use]
    pub fn transform_address(self, address: CellAddress) -> Option<CellAddress> {
        if address.sheet_id() != self.sheet_id {
            return Some(address);
        }
        Some(CellAddress::new(
            self.sheet_id,
            self.transform_coordinate(address.coordinate())?,
        ))
    }
}

impl ColumnDeletion {
    /// Constructs a normalized whole-column deletion.
    #[must_use]
    pub const fn new(sheet_id: SheetId, start_column: u32, count: NonZeroU32) -> Self {
        Self {
            sheet_id,
            start_column,
            count,
        }
    }

    /// Returns the worksheet whose columns are deleted.
    #[must_use]
    pub const fn sheet_id(self) -> SheetId {
        self.sheet_id
    }

    /// Returns the first deleted zero-based column.
    #[must_use]
    pub const fn start_column(self) -> u32 {
        self.start_column
    }

    /// Returns the non-zero number of deleted columns.
    #[must_use]
    pub const fn count(self) -> NonZeroU32 {
        self.count
    }

    /// Returns whether a column belongs to the deleted before-state interval.
    #[must_use]
    pub fn removes_column(self, column: u32) -> bool {
        column >= self.start_column
            && u64::from(column) < u64::from(self.start_column) + u64::from(self.count.get())
    }

    /// Maps one before-edit coordinate, returning `None` when it is deleted.
    #[must_use]
    pub fn transform_coordinate(self, coordinate: CellCoordinate) -> Option<CellCoordinate> {
        let column = coordinate.column();
        if column < self.start_column {
            return Some(coordinate);
        }
        if self.removes_column(column) {
            return None;
        }
        Some(CellCoordinate::new(
            coordinate.row(),
            column - self.count.get(),
        ))
    }

    /// Maps one before-edit workbook address, returning `None` when deleted.
    #[must_use]
    pub fn transform_address(self, address: CellAddress) -> Option<CellAddress> {
        if address.sheet_id() != self.sheet_id {
            return Some(address);
        }
        Some(CellAddress::new(
            self.sheet_id,
            self.transform_coordinate(address.coordinate())?,
        ))
    }
}

impl RowDeletion {
    /// Constructs a normalized whole-row deletion.
    #[must_use]
    pub const fn new(sheet_id: SheetId, start_row: u32, count: NonZeroU32) -> Self {
        Self {
            sheet_id,
            start_row,
            count,
        }
    }

    /// Returns the worksheet whose rows are deleted.
    #[must_use]
    pub const fn sheet_id(self) -> SheetId {
        self.sheet_id
    }

    /// Returns the first deleted zero-based row.
    #[must_use]
    pub const fn start_row(self) -> u32 {
        self.start_row
    }

    /// Returns the non-zero number of deleted rows.
    #[must_use]
    pub const fn count(self) -> NonZeroU32 {
        self.count
    }

    /// Returns whether a row belongs to the deleted before-state interval.
    #[must_use]
    pub fn removes_row(self, row: u32) -> bool {
        row >= self.start_row
            && u64::from(row) < u64::from(self.start_row) + u64::from(self.count.get())
    }

    /// Maps one before-edit coordinate, returning `None` when it is deleted.
    #[must_use]
    pub fn transform_coordinate(self, coordinate: CellCoordinate) -> Option<CellCoordinate> {
        let row = coordinate.row();
        if row < self.start_row {
            return Some(coordinate);
        }
        if self.removes_row(row) {
            return None;
        }
        Some(CellCoordinate::new(
            row - self.count.get(),
            coordinate.column(),
        ))
    }

    /// Maps one before-edit workbook address, returning `None` when deleted.
    #[must_use]
    pub fn transform_address(self, address: CellAddress) -> Option<CellAddress> {
        if address.sheet_id() != self.sheet_id {
            return Some(address);
        }
        Some(CellAddress::new(
            self.sheet_id,
            self.transform_coordinate(address.coordinate())?,
        ))
    }
}

impl RowInsertion {
    /// Constructs a normalized whole-row insertion.
    #[must_use]
    pub const fn new(sheet_id: SheetId, start_row: u32, count: NonZeroU32) -> Self {
        Self {
            sheet_id,
            start_row,
            count,
        }
    }

    /// Returns the worksheet whose rows are inserted.
    #[must_use]
    pub const fn sheet_id(self) -> SheetId {
        self.sheet_id
    }

    /// Returns the first inserted zero-based row.
    #[must_use]
    pub const fn start_row(self) -> u32 {
        self.start_row
    }

    /// Returns the non-zero number of inserted rows.
    #[must_use]
    pub const fn count(self) -> NonZeroU32 {
        self.count
    }

    /// Maps one before-edit coordinate on the edited worksheet.
    #[must_use]
    pub fn transform_coordinate(self, coordinate: CellCoordinate) -> Option<CellCoordinate> {
        if coordinate.row() < self.start_row {
            return Some(coordinate);
        }
        Some(CellCoordinate::new(
            coordinate.row().checked_add(self.count.get())?,
            coordinate.column(),
        ))
    }

    /// Maps one before-edit workbook address.
    #[must_use]
    pub fn transform_address(self, address: CellAddress) -> Option<CellAddress> {
        if address.sheet_id() != self.sheet_id {
            return Some(address);
        }
        Some(CellAddress::new(
            self.sheet_id,
            self.transform_coordinate(address.coordinate())?,
        ))
    }
}

#[cfg(test)]
mod tests {
    use std::num::NonZeroU32;

    use crate::{
        CellAddress, CellCoordinate, CellsDownInsertion, CellsLeftDeletion, CellsRightInsertion,
        CellsUpDeletion, ColumnDeletion, ColumnInsertion, RangeCopy, RangeCopyError, RangeMove,
        RangeMoveError, RowDeletion, RowInsertion, SheetId,
    };

    fn sheet(token: u128) -> SheetId {
        SheetId::new(token).expect("fixture identity is non-zero")
    }

    fn insertion() -> RowInsertion {
        RowInsertion::new(
            sheet(1),
            3,
            NonZeroU32::new(2).expect("fixture count is non-zero"),
        )
    }

    fn deletion() -> RowDeletion {
        RowDeletion::new(
            sheet(1),
            3,
            NonZeroU32::new(2).expect("fixture count is non-zero"),
        )
    }

    fn column_insertion() -> ColumnInsertion {
        ColumnInsertion::new(
            sheet(1),
            3,
            NonZeroU32::new(2).expect("fixture count is non-zero"),
        )
    }

    fn column_deletion() -> ColumnDeletion {
        ColumnDeletion::new(
            sheet(1),
            3,
            NonZeroU32::new(2).expect("fixture count is non-zero"),
        )
    }

    fn cells_down_insertion() -> CellsDownInsertion {
        CellsDownInsertion::new(
            sheet(1),
            3,
            NonZeroU32::new(2).expect("fixture count is non-zero"),
            4,
            NonZeroU32::new(3).expect("fixture width is non-zero"),
        )
    }

    fn cells_right_insertion() -> CellsRightInsertion {
        CellsRightInsertion::new(
            sheet(1),
            4,
            NonZeroU32::new(3).expect("fixture height is non-zero"),
            3,
            NonZeroU32::new(2).expect("fixture count is non-zero"),
        )
    }

    fn cells_up_deletion() -> CellsUpDeletion {
        CellsUpDeletion::new(
            sheet(1),
            3,
            NonZeroU32::new(2).expect("fixture count is non-zero"),
            4,
            NonZeroU32::new(3).expect("fixture width is non-zero"),
        )
    }

    fn cells_left_deletion() -> CellsLeftDeletion {
        CellsLeftDeletion::new(
            sheet(1),
            4,
            NonZeroU32::new(3).expect("fixture height is non-zero"),
            3,
            NonZeroU32::new(2).expect("fixture count is non-zero"),
        )
    }

    fn range_move() -> RangeMove {
        RangeMove::new(
            crate::CellRange::new(
                sheet(1),
                CellCoordinate::new(2, 3),
                CellCoordinate::new(4, 5),
            )
            .expect("fixture source is normalized"),
            CellAddress::new(sheet(2), CellCoordinate::new(7, 11)),
        )
        .expect("fixture target is representable")
    }

    fn range_copy() -> RangeCopy {
        RangeCopy::new(
            crate::CellRange::new(
                sheet(1),
                CellCoordinate::new(2, 3),
                CellCoordinate::new(4, 5),
            )
            .expect("fixture source is normalized"),
            CellAddress::new(sheet(2), CellCoordinate::new(7, 11)),
        )
        .expect("fixture target is representable")
    }

    #[test]
    fn range_copy_maps_only_source_payload_placement() {
        let copying = range_copy();
        let first = CellAddress::new(sheet(1), CellCoordinate::new(2, 3));
        let last = CellAddress::new(sheet(1), CellCoordinate::new(3, 4));
        let outside = CellAddress::new(sheet(1), CellCoordinate::new(4, 4));

        assert_eq!(
            copying.transform_source_address(first),
            CellAddress::new(sheet(2), CellCoordinate::new(7, 11))
        );
        assert_eq!(
            copying.transform_source_address(last),
            CellAddress::new(sheet(2), CellCoordinate::new(8, 12))
        );
        assert_eq!(copying.transform_source_address(outside), outside);
    }

    #[test]
    fn range_copy_normalization_rejects_target_extent_overflow() {
        let source = crate::CellRange::new(
            sheet(1),
            CellCoordinate::new(0, 0),
            CellCoordinate::new(2, 2),
        )
        .expect("fixture source is normalized");
        assert_eq!(
            RangeCopy::new(
                source,
                CellAddress::new(sheet(1), CellCoordinate::new(u32::MAX, u32::MAX)),
            ),
            Err(RangeCopyError::TargetOutOfBounds)
        );
    }

    #[test]
    fn range_move_separates_placement_and_direct_target_projection() {
        let movement = range_move();
        let first = CellAddress::new(sheet(1), CellCoordinate::new(2, 3));
        let last = CellAddress::new(sheet(1), CellCoordinate::new(3, 4));
        let outside = CellAddress::new(sheet(1), CellCoordinate::new(4, 4));
        let destination_only = CellAddress::new(sheet(2), CellCoordinate::new(7, 12));

        assert_eq!(
            movement.transform_address(first),
            CellAddress::new(sheet(2), CellCoordinate::new(7, 11))
        );
        assert_eq!(
            movement.transform_address(last),
            CellAddress::new(sheet(2), CellCoordinate::new(8, 12))
        );
        assert_eq!(movement.transform_address(outside), outside);
        assert_eq!(
            movement.transform_target_address(first),
            Some(movement.transform_address(first))
        );
        assert_eq!(movement.transform_target_address(destination_only), None);
        assert_eq!(movement.transform_target_address(outside), Some(outside));
    }

    #[test]
    fn range_move_normalization_rejects_target_extent_overflow() {
        let source = crate::CellRange::new(
            sheet(1),
            CellCoordinate::new(0, 0),
            CellCoordinate::new(2, 2),
        )
        .expect("fixture source is normalized");

        assert_eq!(
            RangeMove::new(
                source,
                CellAddress::new(sheet(2), CellCoordinate::new(u32::MAX - 1, u32::MAX))
            ),
            Err(RangeMoveError::TargetOutOfBounds)
        );
    }

    #[test]
    fn identical_range_move_is_an_explicit_identity() {
        let source = crate::CellRange::new(
            sheet(1),
            CellCoordinate::new(2, 3),
            CellCoordinate::new(4, 5),
        )
        .expect("fixture source is normalized");
        let movement = RangeMove::new(source, CellAddress::new(source.sheet_id(), source.start()))
            .expect("fixture target is representable");

        assert!(movement.is_identity());
    }

    #[test]
    fn bounded_downward_insertion_only_moves_its_vertical_lane() {
        let insertion = cells_down_insertion();
        let moved = CellAddress::new(sheet(1), CellCoordinate::new(3, 4));
        let later = CellAddress::new(sheet(1), CellCoordinate::new(9, 6));
        let above = CellAddress::new(sheet(1), CellCoordinate::new(2, 4));
        let before_lane = CellAddress::new(sheet(1), CellCoordinate::new(3, 3));
        let after_lane = CellAddress::new(sheet(1), CellCoordinate::new(3, 7));

        assert_eq!(
            insertion.transform_address(moved),
            Some(CellAddress::new(sheet(1), CellCoordinate::new(5, 4)))
        );
        assert_eq!(
            insertion.transform_address(later),
            Some(CellAddress::new(sheet(1), CellCoordinate::new(11, 6)))
        );
        assert_eq!(insertion.transform_address(above), Some(above));
        assert_eq!(insertion.transform_address(before_lane), Some(before_lane));
        assert_eq!(insertion.transform_address(after_lane), Some(after_lane));
    }

    #[test]
    fn bounded_lane_membership_uses_a_widened_non_wrapping_interval() {
        let insertion = CellsDownInsertion::new(
            sheet(1),
            0,
            NonZeroU32::MIN,
            u32::MAX,
            NonZeroU32::new(2).expect("fixture width is non-zero"),
        );
        let last = CellAddress::new(sheet(1), CellCoordinate::new(u32::MAX, u32::MAX));

        assert!(insertion.contains_column(u32::MAX));
        assert!(!insertion.contains_column(0));
        assert_eq!(insertion.transform_address(last), None);
    }

    #[test]
    fn bounded_rightward_insertion_only_moves_its_horizontal_lane() {
        let insertion = cells_right_insertion();
        let moved = CellAddress::new(sheet(1), CellCoordinate::new(4, 3));
        let later = CellAddress::new(sheet(1), CellCoordinate::new(6, 9));
        let before = CellAddress::new(sheet(1), CellCoordinate::new(4, 2));
        let above_lane = CellAddress::new(sheet(1), CellCoordinate::new(3, 3));
        let below_lane = CellAddress::new(sheet(1), CellCoordinate::new(7, 3));

        assert_eq!(
            insertion.transform_address(moved),
            Some(CellAddress::new(sheet(1), CellCoordinate::new(4, 5)))
        );
        assert_eq!(
            insertion.transform_address(later),
            Some(CellAddress::new(sheet(1), CellCoordinate::new(6, 11)))
        );
        assert_eq!(insertion.transform_address(before), Some(before));
        assert_eq!(insertion.transform_address(above_lane), Some(above_lane));
        assert_eq!(insertion.transform_address(below_lane), Some(below_lane));
    }

    #[test]
    fn bounded_row_lane_membership_uses_a_widened_non_wrapping_interval() {
        let insertion = CellsRightInsertion::new(
            sheet(1),
            u32::MAX,
            NonZeroU32::new(2).expect("fixture height is non-zero"),
            0,
            NonZeroU32::MIN,
        );
        let last = CellAddress::new(sheet(1), CellCoordinate::new(u32::MAX, u32::MAX));

        assert!(insertion.contains_row(u32::MAX));
        assert!(!insertion.contains_row(0));
        assert_eq!(insertion.transform_address(last), None);
    }

    #[test]
    fn bounded_upward_deletion_removes_and_shifts_only_its_vertical_lane() {
        let deletion = cells_up_deletion();
        let first_deleted = CellAddress::new(sheet(1), CellCoordinate::new(3, 4));
        let last_deleted = CellAddress::new(sheet(1), CellCoordinate::new(4, 6));
        let later = CellAddress::new(sheet(1), CellCoordinate::new(9, 5));
        let above = CellAddress::new(sheet(1), CellCoordinate::new(2, 4));
        let before_lane = CellAddress::new(sheet(1), CellCoordinate::new(5, 3));
        let after_lane = CellAddress::new(sheet(1), CellCoordinate::new(5, 7));

        assert_eq!(deletion.transform_address(first_deleted), None);
        assert_eq!(deletion.transform_address(last_deleted), None);
        assert_eq!(
            deletion.transform_address(later),
            Some(CellAddress::new(sheet(1), CellCoordinate::new(7, 5)))
        );
        assert_eq!(deletion.transform_address(above), Some(above));
        assert_eq!(deletion.transform_address(before_lane), Some(before_lane));
        assert_eq!(deletion.transform_address(after_lane), Some(after_lane));
    }

    #[test]
    fn bounded_upward_deletion_intervals_use_widened_non_wrapping_arithmetic() {
        let deletion = CellsUpDeletion::new(
            sheet(1),
            u32::MAX,
            NonZeroU32::new(2).expect("fixture count is non-zero"),
            u32::MAX,
            NonZeroU32::new(2).expect("fixture width is non-zero"),
        );
        let last = CellAddress::new(sheet(1), CellCoordinate::new(u32::MAX, u32::MAX));

        assert!(deletion.contains_column(u32::MAX));
        assert!(deletion.removes_row(u32::MAX));
        assert_eq!(deletion.transform_address(last), None);
    }

    #[test]
    fn bounded_leftward_deletion_removes_and_shifts_only_its_horizontal_lane() {
        let deletion = cells_left_deletion();
        let first_deleted = CellAddress::new(sheet(1), CellCoordinate::new(4, 3));
        let last_deleted = CellAddress::new(sheet(1), CellCoordinate::new(6, 4));
        let later = CellAddress::new(sheet(1), CellCoordinate::new(5, 9));
        let before = CellAddress::new(sheet(1), CellCoordinate::new(4, 2));
        let above_lane = CellAddress::new(sheet(1), CellCoordinate::new(3, 5));
        let below_lane = CellAddress::new(sheet(1), CellCoordinate::new(7, 5));

        assert_eq!(deletion.transform_address(first_deleted), None);
        assert_eq!(deletion.transform_address(last_deleted), None);
        assert_eq!(
            deletion.transform_address(later),
            Some(CellAddress::new(sheet(1), CellCoordinate::new(5, 7)))
        );
        assert_eq!(deletion.transform_address(before), Some(before));
        assert_eq!(deletion.transform_address(above_lane), Some(above_lane));
        assert_eq!(deletion.transform_address(below_lane), Some(below_lane));
    }

    #[test]
    fn bounded_leftward_deletion_intervals_use_widened_non_wrapping_arithmetic() {
        let deletion = CellsLeftDeletion::new(
            sheet(1),
            u32::MAX,
            NonZeroU32::new(2).expect("fixture height is non-zero"),
            u32::MAX,
            NonZeroU32::new(2).expect("fixture count is non-zero"),
        );
        let last = CellAddress::new(sheet(1), CellCoordinate::new(u32::MAX, u32::MAX));

        assert!(deletion.contains_row(u32::MAX));
        assert!(deletion.removes_column(u32::MAX));
        assert_eq!(deletion.transform_address(last), None);
    }

    #[test]
    fn rows_before_the_insertion_and_other_sheets_are_unchanged() {
        let before = CellAddress::new(sheet(1), CellCoordinate::new(2, 4));
        let other = CellAddress::new(sheet(2), CellCoordinate::new(9, 4));

        assert_eq!(insertion().transform_address(before), Some(before));
        assert_eq!(insertion().transform_address(other), Some(other));
    }

    #[test]
    fn rows_at_and_after_the_insertion_shift_from_before_coordinates() {
        let at = CellAddress::new(sheet(1), CellCoordinate::new(3, 4));
        let after = CellAddress::new(sheet(1), CellCoordinate::new(8, 1));

        assert_eq!(
            insertion().transform_address(at),
            Some(CellAddress::new(sheet(1), CellCoordinate::new(5, 4)))
        );
        assert_eq!(
            insertion().transform_address(after),
            Some(CellAddress::new(sheet(1), CellCoordinate::new(10, 1)))
        );
    }

    #[test]
    fn coordinate_overflow_is_explicit() {
        let last = CellAddress::new(sheet(1), CellCoordinate::new(u32::MAX, 0));

        assert_eq!(insertion().transform_address(last), None);
    }

    #[test]
    fn columns_at_and_after_the_insertion_shift_from_before_coordinates() {
        let before = CellAddress::new(sheet(1), CellCoordinate::new(4, 2));
        let at = CellAddress::new(sheet(1), CellCoordinate::new(4, 3));
        let after = CellAddress::new(sheet(1), CellCoordinate::new(1, 8));
        let other = CellAddress::new(sheet(2), CellCoordinate::new(4, 3));

        assert_eq!(column_insertion().transform_address(before), Some(before));
        assert_eq!(
            column_insertion().transform_address(at),
            Some(CellAddress::new(sheet(1), CellCoordinate::new(4, 5)))
        );
        assert_eq!(
            column_insertion().transform_address(after),
            Some(CellAddress::new(sheet(1), CellCoordinate::new(1, 10)))
        );
        assert_eq!(column_insertion().transform_address(other), Some(other));
    }

    #[test]
    fn column_coordinate_overflow_is_explicit() {
        let last = CellAddress::new(sheet(1), CellCoordinate::new(0, u32::MAX));

        assert_eq!(column_insertion().transform_address(last), None);
    }

    #[test]
    fn column_deletion_removes_its_interval_and_shifts_later_columns() {
        let before = CellAddress::new(sheet(1), CellCoordinate::new(4, 2));
        let first_deleted = CellAddress::new(sheet(1), CellCoordinate::new(4, 3));
        let last_deleted = CellAddress::new(sheet(1), CellCoordinate::new(4, 4));
        let after = CellAddress::new(sheet(1), CellCoordinate::new(1, 8));
        let other = CellAddress::new(sheet(2), CellCoordinate::new(4, 3));

        assert_eq!(column_deletion().transform_address(before), Some(before));
        assert_eq!(column_deletion().transform_address(first_deleted), None);
        assert_eq!(column_deletion().transform_address(last_deleted), None);
        assert_eq!(
            column_deletion().transform_address(after),
            Some(CellAddress::new(sheet(1), CellCoordinate::new(1, 6)))
        );
        assert_eq!(column_deletion().transform_address(other), Some(other));
    }

    #[test]
    fn column_deletion_interval_near_the_coordinate_limit_is_widened_safely() {
        let deletion = ColumnDeletion::new(
            sheet(1),
            u32::MAX,
            NonZeroU32::new(2).expect("fixture count is non-zero"),
        );
        let last = CellAddress::new(sheet(1), CellCoordinate::new(0, u32::MAX));

        assert_eq!(deletion.transform_address(last), None);
    }

    #[test]
    fn row_deletion_removes_its_interval_and_shifts_later_rows() {
        let before = CellAddress::new(sheet(1), CellCoordinate::new(2, 4));
        let first_deleted = CellAddress::new(sheet(1), CellCoordinate::new(3, 4));
        let last_deleted = CellAddress::new(sheet(1), CellCoordinate::new(4, 4));
        let after = CellAddress::new(sheet(1), CellCoordinate::new(8, 1));
        let other = CellAddress::new(sheet(2), CellCoordinate::new(3, 4));

        assert_eq!(deletion().transform_address(before), Some(before));
        assert_eq!(deletion().transform_address(first_deleted), None);
        assert_eq!(deletion().transform_address(last_deleted), None);
        assert_eq!(
            deletion().transform_address(after),
            Some(CellAddress::new(sheet(1), CellCoordinate::new(6, 1)))
        );
        assert_eq!(deletion().transform_address(other), Some(other));
    }

    #[test]
    fn deletion_interval_near_the_coordinate_limit_is_widened_safely() {
        let deletion = RowDeletion::new(
            sheet(1),
            u32::MAX,
            NonZeroU32::new(2).expect("fixture count is non-zero"),
        );
        let last = CellAddress::new(sheet(1), CellCoordinate::new(u32::MAX, 0));

        assert_eq!(deletion.transform_address(last), None);
    }
}
