//! Fundamental, format-neutral semantic types for the successor engine.
//!
//! This crate owns value, identity, address, reference, workbook-setting, and
//! calculation-epoch algebra. It has no workbook, formula, host, or file-format
//! dependency.

mod address;
mod epoch;
mod identity;
mod reference;
mod settings;
mod structural;
mod value;

pub use address::{CellAddress, CellCoordinate, CellRange, RangeError};
pub use epoch::{CalculationEpoch, DeterministicRandomSeed, TimeZoneId, TimeZoneIdError};
pub use identity::{
    DefinedNameId, EpochId, IdentityError, RuntimeId, SheetId, TableColumnId, TableId,
    WorkbookObjectId, WorkbookVersionId,
};
pub use reference::{ReadIdentity, ReferenceError, ReferenceValue};
pub use settings::{
    CalculationMode, DateOrder, DateSystem, LocaleId, LocaleIdError, SemanticContractVersion,
    WorkbookSemanticSettings,
};
pub use structural::{
    CellsDownInsertion, CellsLeftDeletion, CellsRightInsertion, CellsUpDeletion, ColumnDeletion,
    ColumnInsertion, RangeCopy, RangeCopyError, RangeMove, RangeMoveError, RowDeletion,
    RowInsertion,
};
pub use value::{
    ArrayValue, ArrayValueError, CalculatedValue, ScalarValue, SpreadsheetError, SpreadsheetNumber,
};
