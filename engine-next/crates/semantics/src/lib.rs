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
mod value;

pub use address::{CellAddress, CellCoordinate, CellRange, RangeError};
pub use epoch::{CalculationEpoch, DeterministicRandomSeed, TimeZoneId, TimeZoneIdError};
pub use identity::{
    DefinedNameId, EpochId, IdentityError, NameBindingSymbolId, RuntimeId, SheetId, TableColumnId,
    TableId, UnresolvedSheetSymbolId, WorkbookObjectId, WorkbookVersionId,
};
pub use reference::{ReadIdentity, ReferenceError, ReferenceValue};
pub use settings::{
    CalculationMode, DateOrder, DateSystem, LocaleId, LocaleIdError, SemanticContractVersion,
    WorkbookSemanticSettings,
};
pub use value::{ArrayValue, ArrayValueError, ScalarValue, SpreadsheetError, SpreadsheetNumber};
