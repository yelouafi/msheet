//! Immutable, version-bound reference descriptors.

use std::fmt;

use crate::{CellRange, RuntimeId, WorkbookVersionId};

/// Exact runtime and workbook version that a reference may read.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub struct ReadIdentity {
    runtime_id: RuntimeId,
    version_id: WorkbookVersionId,
}

impl ReadIdentity {
    /// Constructs a read identity.
    #[must_use]
    pub const fn new(runtime_id: RuntimeId, version_id: WorkbookVersionId) -> Self {
        Self {
            runtime_id,
            version_id,
        }
    }

    /// Returns the owning runtime identity.
    #[must_use]
    pub const fn runtime_id(self) -> RuntimeId {
        self.runtime_id
    }

    /// Returns the exact workbook version identity.
    #[must_use]
    pub const fn version_id(self) -> WorkbookVersionId {
        self.version_id
    }
}

/// Failure to construct a reference descriptor.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct ReferenceError;

impl fmt::Display for ReferenceError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("a reference must contain at least one area")
    }
}

impl std::error::Error for ReferenceError {}

/// Immutable lazy reference to one or more workbook areas in one exact version.
///
/// The descriptor does not materialize cells and grants no mutation authority.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ReferenceValue {
    read_identity: ReadIdentity,
    areas: Vec<CellRange>,
}

impl ReferenceValue {
    /// Constructs a non-empty version-bound reference.
    ///
    /// # Errors
    ///
    /// Returns [`ReferenceError`] when `areas` is empty.
    pub fn new(read_identity: ReadIdentity, areas: Vec<CellRange>) -> Result<Self, ReferenceError> {
        if areas.is_empty() {
            return Err(ReferenceError);
        }
        Ok(Self {
            read_identity,
            areas,
        })
    }

    /// Returns the exact runtime and version allowed for dereferencing.
    #[must_use]
    pub const fn read_identity(&self) -> ReadIdentity {
        self.read_identity
    }

    /// Returns the referenced areas without materializing their values.
    #[must_use]
    pub fn areas(&self) -> &[CellRange] {
        &self.areas
    }
}

#[cfg(test)]
mod tests {
    use crate::{
        CellCoordinate, CellRange, ReadIdentity, ReferenceError, ReferenceValue, RuntimeId,
        SheetId, WorkbookVersionId,
    };

    #[test]
    fn a_reference_is_bound_to_one_exact_read_identity() {
        let read_identity = ReadIdentity::new(
            RuntimeId::new(3).expect("fixture identity is non-zero"),
            WorkbookVersionId::new(4).expect("fixture identity is non-zero"),
        );
        let range = CellRange::new(
            SheetId::new(5).expect("fixture identity is non-zero"),
            CellCoordinate::new(0, 0),
            CellCoordinate::new(2, 2),
        )
        .expect("fixture range is normalized");
        let reference = ReferenceValue::new(read_identity, vec![range])
            .expect("fixture reference has one area");

        assert_eq!(reference.read_identity(), read_identity);
        assert_eq!(reference.areas(), &[range]);
    }

    #[test]
    fn a_reference_cannot_mean_missing_host_data() {
        let read_identity = ReadIdentity::new(
            RuntimeId::new(3).expect("fixture identity is non-zero"),
            WorkbookVersionId::new(4).expect("fixture identity is non-zero"),
        );

        assert_eq!(
            ReferenceValue::new(read_identity, Vec::new()),
            Err(ReferenceError)
        );
    }
}
