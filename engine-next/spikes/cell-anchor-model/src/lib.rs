//! Disposable executable model for stable referenceable cell-slot anchors.
//!
//! This crate tests the non-normative design in
//! `docs/spikes/stable-cell-slot-anchors.md`. Production crates do not depend on
//! it, and its public API exists only to support differential experiments.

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
