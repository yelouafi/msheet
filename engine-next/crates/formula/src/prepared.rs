//! Immutable placement- and version-specific formula binding overlay.

use std::fmt;
use std::sync::Arc;

use msheet_next_semantics::{
    CellAddress, CellCoordinate, DefinedNameId, NameBindingSymbolId, ReadIdentity,
    SemanticContractVersion, SheetId, UnresolvedSheetSymbolId,
};

use crate::{
    BindingEnvironment, CanonicalFormula, FormulaFunctionId, FormulaLookupName, FormulaNodeId,
    FormulaPlacement,
};

/// Runtime-owned services required to prepare one canonical formula.
pub trait PreparationEnvironment: BindingEnvironment {
    /// Returns the exact runtime and workbook version being prepared.
    fn read_identity(&self) -> ReadIdentity;

    /// Returns a version- and placement-bound symbol for a missing sheet.
    fn unresolved_sheet_symbol(
        &self,
        node_id: FormulaNodeId,
        placement: FormulaPlacement,
        name: &FormulaLookupName,
    ) -> UnresolvedSheetSymbolId;

    /// Returns a version- and placement-bound symbol for a missing name.
    fn unresolved_name_symbol(
        &self,
        node_id: FormulaNodeId,
        placement: FormulaPlacement,
        name: &FormulaLookupName,
    ) -> NameBindingSymbolId;
}

/// Prepared target of one canonical cell-reference occurrence.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum PreparedCellTarget {
    /// Exact cell in the prepared workbook version.
    Resolved(CellAddress),
    /// Stable sheet identity no longer belongs to the candidate workbook.
    MissingSheet {
        /// Deleted or otherwise absent stable worksheet identity.
        sheet_id: SheetId,
        /// Placement-resolved coordinate retained for diagnostics.
        coordinate: CellCoordinate,
    },
    /// Coordinate retained while the explicit sheet lookup remains missing.
    UnresolvedSheet {
        /// Prepared-runtime symbol for the missing sheet.
        symbol_id: UnresolvedSheetSymbolId,
        /// Resolved row and column coordinate on that future sheet.
        coordinate: CellCoordinate,
    },
    /// Relative reference resolved outside the supported coordinate domain.
    InvalidReference,
}

/// Prepared target of one canonical name-reference occurrence.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum PreparedNameTarget {
    /// Exact defined-name identity in the prepared workbook version.
    Resolved(DefinedNameId),
    /// Prepared-runtime symbol for a currently missing contextual or explicit name.
    Unresolved(NameBindingSymbolId),
}

/// Prepared target corresponding to one canonical reference occurrence.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum PreparedReferenceTarget {
    /// Prepared cell target.
    Cell(PreparedCellTarget),
    /// Prepared defined-name target.
    Name(PreparedNameTarget),
}

/// One occurrence-keyed entry in the prepared binding overlay.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct PreparedBinding {
    node_id: FormulaNodeId,
    target: PreparedReferenceTarget,
}

impl PreparedBinding {
    pub(crate) const fn new(node_id: FormulaNodeId, target: PreparedReferenceTarget) -> Self {
        Self { node_id, target }
    }

    /// Returns the canonical reference occurrence identity.
    #[must_use]
    pub const fn node_id(&self) -> FormulaNodeId {
        self.node_id
    }

    /// Returns the placement-specific prepared target.
    #[must_use]
    pub const fn target(&self) -> &PreparedReferenceTarget {
        &self.target
    }
}

/// Exact semantic dependency descriptor derived during preparation.
///
/// These values answer what a reference denotes. They are not scheduling edges
/// and do not choose conditional-branch invalidation policy.
#[derive(Clone, Debug, Eq, Ord, PartialEq, PartialOrd)]
pub enum FormulaDependency {
    /// Exact referenced cell.
    Cell(CellAddress),
    /// Exact referenced defined name.
    DefinedName(DefinedNameId),
    /// Missing sheet lookup observed by prepared runtime.
    UnresolvedSheet(UnresolvedSheetSymbolId),
    /// Missing contextual or explicit name lookup observed by prepared runtime.
    UnresolvedName(NameBindingSymbolId),
}

/// Immutable prepared binding overlay for one canonical formula occurrence.
#[derive(Clone, Debug)]
pub struct PreparedFormula {
    canonical: Arc<CanonicalFormula>,
    read_identity: ReadIdentity,
    placement: FormulaPlacement,
    bindings: Vec<PreparedBinding>,
    dependencies: Vec<FormulaDependency>,
}

impl PreparedFormula {
    pub(crate) fn new(
        canonical: Arc<CanonicalFormula>,
        read_identity: ReadIdentity,
        placement: FormulaPlacement,
        bindings: Vec<PreparedBinding>,
        dependencies: Vec<FormulaDependency>,
    ) -> Self {
        Self {
            canonical,
            read_identity,
            placement,
            bindings,
            dependencies,
        }
    }

    /// Returns the shared canonical semantic source.
    #[must_use]
    pub fn canonical(&self) -> &CanonicalFormula {
        &self.canonical
    }

    /// Returns the exact runtime and workbook version this overlay may read.
    #[must_use]
    pub const fn read_identity(&self) -> ReadIdentity {
        self.read_identity
    }

    /// Returns the exact formula placement used for contextual binding.
    #[must_use]
    pub const fn placement(&self) -> FormulaPlacement {
        self.placement
    }

    /// Returns bindings ordered by formula occurrence identity.
    #[must_use]
    pub fn bindings(&self) -> &[PreparedBinding] {
        &self.bindings
    }

    /// Returns one prepared binding by canonical occurrence identity.
    #[must_use]
    pub fn binding(&self, node_id: FormulaNodeId) -> Option<&PreparedBinding> {
        self.bindings
            .binary_search_by_key(&node_id, PreparedBinding::node_id)
            .ok()
            .and_then(|index| self.bindings.get(index))
    }

    /// Returns sorted, coalesced exact semantic dependencies.
    #[must_use]
    pub fn dependencies(&self) -> &[FormulaDependency] {
        &self.dependencies
    }
}

/// Failure to prepare a canonical formula for an exact version and placement.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum FormulaPreparationError {
    /// Formula and captured workbook use different semantic contracts.
    SemanticContractMismatch {
        /// Contract declared by the canonical formula.
        formula: SemanticContractVersion,
        /// Contract of the captured workbook version.
        workbook: SemanticContractVersion,
    },
    /// Placement sheet does not belong to the captured workbook version.
    UnknownPlacementSheet(SheetId),
    /// An explicit stable defined-name identity is foreign or stale.
    UnknownDefinedName {
        /// Reference occurrence containing the identity.
        node: FormulaNodeId,
        /// Unknown stable defined-name identity.
        name_id: DefinedNameId,
    },
    /// A stable function identity is absent from the captured registry.
    UnknownFunction {
        /// Function occurrence containing the identity.
        node: FormulaNodeId,
        /// Unknown stable function identity.
        function_id: FormulaFunctionId,
    },
}

impl fmt::Display for FormulaPreparationError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "formula preparation failed: {self:?}")
    }
}

impl std::error::Error for FormulaPreparationError {}
