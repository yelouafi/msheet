//! Normalized positional algebra for implemented structural edits.

use std::num::NonZeroU32;

use crate::{CellAddress, CellCoordinate, SheetId};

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
        CellAddress, CellCoordinate, ColumnDeletion, ColumnInsertion, RowDeletion, RowInsertion,
        SheetId,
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
