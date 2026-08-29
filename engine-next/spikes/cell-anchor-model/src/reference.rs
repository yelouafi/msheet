//! Formula-shape descriptors and placement-specific anchor bindings.

use msheet_next_semantics::{CellAddress, SheetId};

use crate::CellSlotAnchorId;

/// Absolute or relative transport behavior for one reference axis.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum AxisMode {
    /// Copy retains the target's absolute coordinate on this axis.
    Absolute,
    /// Copy transports the target by the formula owner's displacement.
    Relative,
}

/// Sheet qualification intent retained by reusable formula shape.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum SheetIntent {
    /// The entered reference used the formula owner's worksheet context.
    Current,
    /// The entered reference explicitly targeted one stable worksheet.
    Explicit(SheetId),
}

/// Reusable direct-cell occurrence descriptor.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct ReferenceDescriptor {
    row: AxisMode,
    column: AxisMode,
    sheet: SheetIntent,
}

impl ReferenceDescriptor {
    /// Constructs one direct-cell occurrence descriptor.
    #[must_use]
    pub const fn new(row: AxisMode, column: AxisMode, sheet: SheetIntent) -> Self {
        Self { row, column, sheet }
    }

    /// Returns the row-axis transport mode.
    #[must_use]
    pub const fn row(self) -> AxisMode {
        self.row
    }

    /// Returns the column-axis transport mode.
    #[must_use]
    pub const fn column(self) -> AxisMode {
        self.column
    }

    /// Returns the authored sheet-qualification intent.
    #[must_use]
    pub const fn sheet(self) -> SheetIntent {
        self.sheet
    }
}

/// Reusable one-reference formula shape.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct FormulaShape {
    occurrence_id: u32,
    reference: ReferenceDescriptor,
}

impl FormulaShape {
    /// Constructs a one-reference formula shape.
    #[must_use]
    pub const fn new(occurrence_id: u32, reference: ReferenceDescriptor) -> Self {
        Self {
            occurrence_id,
            reference,
        }
    }

    /// Returns the formula-local occurrence identity.
    #[must_use]
    pub const fn occurrence_id(self) -> u32 {
        self.occurrence_id
    }

    /// Returns the direct-cell occurrence descriptor.
    #[must_use]
    pub const fn reference(self) -> ReferenceDescriptor {
        self.reference
    }
}

/// Placement-specific target binding for one reference occurrence.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ReferenceBinding {
    /// The occurrence binds to a stable slot lineage, live or tombstoned.
    Anchor(CellSlotAnchorId),
    /// Explicit worksheet resolution failed when the formula entered.
    BrokenSheet,
    /// The retained encoded axes currently resolve outside the coordinate domain.
    InvalidRelative {
        /// Retained row encoding used by later copy transport.
        row: EncodedAxis,
        /// Retained column encoding used by later copy transport.
        column: EncodedAxis,
    },
}

/// Coordinate encoding retained when a relative reference has no live target.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum EncodedAxis {
    /// Zero-based absolute coordinate.
    Absolute(u32),
    /// Signed displacement from the formula owner.
    Relative(i32),
}

/// Effective sheet behavior after any required structural transition.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum EffectiveSheetReference {
    /// The binding remains contextual to the formula owner's worksheet.
    Current,
    /// The binding is explicitly qualified to one stable worksheet.
    Explicit(SheetId),
}

/// One formula shape paired with its placement-specific target binding.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct FormulaInstance {
    shape: FormulaShape,
    binding: ReferenceBinding,
    sheet: EffectiveSheetReference,
}

impl FormulaInstance {
    pub(crate) const fn new(
        shape: FormulaShape,
        binding: ReferenceBinding,
        sheet: EffectiveSheetReference,
    ) -> Self {
        Self {
            shape,
            binding,
            sheet,
        }
    }

    /// Returns the reusable formula shape.
    #[must_use]
    pub const fn shape(self) -> FormulaShape {
        self.shape
    }

    /// Returns the placement-specific target binding.
    #[must_use]
    pub const fn binding(self) -> ReferenceBinding {
        self.binding
    }

    /// Returns the effective sheet behavior.
    #[must_use]
    pub const fn effective_sheet(self) -> EffectiveSheetReference {
        self.sheet
    }

    pub(crate) fn set_effective_sheet(&mut self, sheet: EffectiveSheetReference) {
        self.sheet = sheet;
    }
}

/// Resolved observable state of one formula's direct-cell occurrence.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ResolvedReference {
    /// The target lineage is live at this address.
    Cell(CellAddress),
    /// The formerly live target lineage has been permanently removed.
    Deleted,
    /// Explicit worksheet resolution failed at formula entry.
    BrokenSheet,
    /// A retained relative coordinate remains outside the coordinate domain.
    InvalidRelative,
}
