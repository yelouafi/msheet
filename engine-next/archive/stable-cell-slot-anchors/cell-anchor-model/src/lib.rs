//! Disposable executable model for stable referenceable cell-slot anchors.
//!
//! This crate tests the non-normative design in
//! `archive/stable-cell-slot-anchors/README.md`. Production crates do not depend
//! on it, and its public API exists only to preserve the completed experiment.

mod model;
mod range;
mod reference;

pub use model::{
    AnchorModel, AnchorModelError, AnchorState, CellSlotAnchorId, PrototypeContent, TransformStats,
};
pub use range::{
    EncodedRangeEndpoints, RangeAnchorError, RangeAnchorId, RangeAnchorModel, RangeAnchorState,
    RangeEndpointDescriptor, RangeFormulaInstance, RangeFormulaShape, RangeOrientation,
    RangeReferenceBinding, RangeReferenceDescriptor, RangeTransformStats, ResolvedRangeReference,
};
pub use reference::{
    AxisMode, EffectiveSheetReference, EncodedAxis, FormulaInstance, FormulaShape,
    ReferenceBinding, ReferenceDescriptor, ResolvedReference, SheetIntent,
};
