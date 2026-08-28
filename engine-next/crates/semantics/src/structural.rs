//! Normalized positional algebra for implemented structural edits.

use std::num::NonZeroU32;

use crate::{CellAddress, CellCoordinate, SheetId};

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

    use crate::{CellAddress, CellCoordinate, RowInsertion, SheetId};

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
}
