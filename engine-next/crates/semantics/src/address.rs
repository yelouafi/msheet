//! Positional cell addresses and normalized ranges.

use std::fmt;

use crate::SheetId;

/// Zero-based row and column coordinate of a cell.
#[derive(Clone, Copy, Debug, Eq, Hash, Ord, PartialEq, PartialOrd)]
pub struct CellCoordinate {
    row: u32,
    column: u32,
}

impl CellCoordinate {
    /// Constructs a zero-based cell coordinate.
    #[must_use]
    pub const fn new(row: u32, column: u32) -> Self {
        Self { row, column }
    }

    /// Returns the zero-based row index.
    #[must_use]
    pub const fn row(self) -> u32 {
        self.row
    }

    /// Returns the zero-based column index.
    #[must_use]
    pub const fn column(self) -> u32 {
        self.column
    }
}

/// Positional cell address on a stable sheet identity.
#[derive(Clone, Copy, Debug, Eq, Hash, Ord, PartialEq, PartialOrd)]
pub struct CellAddress {
    sheet_id: SheetId,
    coordinate: CellCoordinate,
}

impl CellAddress {
    /// Constructs a cell address.
    #[must_use]
    pub const fn new(sheet_id: SheetId, coordinate: CellCoordinate) -> Self {
        Self {
            sheet_id,
            coordinate,
        }
    }

    /// Returns the stable sheet identity.
    #[must_use]
    pub const fn sheet_id(self) -> SheetId {
        self.sheet_id
    }

    /// Returns the positional coordinate.
    #[must_use]
    pub const fn coordinate(self) -> CellCoordinate {
        self.coordinate
    }
}

/// Failure to construct a non-empty, normalized cell range.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum RangeError {
    /// The exclusive row bound is not greater than the start row.
    EmptyOrReversedRows,
    /// The exclusive column bound is not greater than the start column.
    EmptyOrReversedColumns,
}

impl fmt::Display for RangeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::EmptyOrReversedRows => {
                formatter.write_str("range end row must be greater than start row")
            }
            Self::EmptyOrReversedColumns => {
                formatter.write_str("range end column must be greater than start column")
            }
        }
    }
}

impl std::error::Error for RangeError {}

/// Non-empty rectangular range with exclusive row and column end bounds.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub struct CellRange {
    sheet_id: SheetId,
    start: CellCoordinate,
    end_exclusive: CellCoordinate,
}

impl CellRange {
    /// Constructs a normalized, non-empty half-open range.
    ///
    /// # Errors
    ///
    /// Returns [`RangeError`] when either exclusive end bound does not exceed
    /// its start bound.
    pub fn new(
        sheet_id: SheetId,
        start: CellCoordinate,
        end_exclusive: CellCoordinate,
    ) -> Result<Self, RangeError> {
        if end_exclusive.row() <= start.row() {
            return Err(RangeError::EmptyOrReversedRows);
        }
        if end_exclusive.column() <= start.column() {
            return Err(RangeError::EmptyOrReversedColumns);
        }
        Ok(Self {
            sheet_id,
            start,
            end_exclusive,
        })
    }

    /// Returns the stable sheet identity.
    #[must_use]
    pub const fn sheet_id(self) -> SheetId {
        self.sheet_id
    }

    /// Returns the inclusive start coordinate.
    #[must_use]
    pub const fn start(self) -> CellCoordinate {
        self.start
    }

    /// Returns the exclusive end coordinate.
    #[must_use]
    pub const fn end_exclusive(self) -> CellCoordinate {
        self.end_exclusive
    }

    /// Returns whether this range contains an address.
    #[must_use]
    pub fn contains(self, address: CellAddress) -> bool {
        let coordinate = address.coordinate();
        address.sheet_id() == self.sheet_id
            && coordinate.row() >= self.start.row()
            && coordinate.row() < self.end_exclusive.row()
            && coordinate.column() >= self.start.column()
            && coordinate.column() < self.end_exclusive.column()
    }
}

#[cfg(test)]
mod tests {
    use crate::{CellAddress, CellCoordinate, CellRange, RangeError, SheetId};

    fn sheet() -> SheetId {
        SheetId::new(1).expect("fixture identity is non-zero")
    }

    #[test]
    fn ranges_are_half_open() {
        let range = CellRange::new(
            sheet(),
            CellCoordinate::new(2, 3),
            CellCoordinate::new(4, 5),
        )
        .expect("fixture range is normalized");

        assert!(range.contains(CellAddress::new(sheet(), CellCoordinate::new(2, 3))));
        assert!(range.contains(CellAddress::new(sheet(), CellCoordinate::new(3, 4))));
        assert!(!range.contains(CellAddress::new(sheet(), CellCoordinate::new(4, 4))));
        assert!(!range.contains(CellAddress::new(sheet(), CellCoordinate::new(3, 5))));
    }

    #[test]
    fn empty_and_reversed_ranges_are_rejected() {
        assert_eq!(
            CellRange::new(
                sheet(),
                CellCoordinate::new(2, 3),
                CellCoordinate::new(2, 4),
            ),
            Err(RangeError::EmptyOrReversedRows)
        );
        assert_eq!(
            CellRange::new(
                sheet(),
                CellCoordinate::new(2, 3),
                CellCoordinate::new(3, 3),
            ),
            Err(RangeError::EmptyOrReversedColumns)
        );
    }
}
