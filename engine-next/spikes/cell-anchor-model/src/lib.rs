//! Disposable executable model for stable referenceable cell-slot anchors.
//!
//! This crate tests the non-normative design in
//! `docs/spikes/stable-cell-slot-anchors.md`. Production crates do not depend on
//! it, and its public API exists only to support differential experiments.

mod model;
mod reference;

pub use model::{
    AnchorModel, AnchorModelError, AnchorState, CellSlotAnchorId, PrototypeContent, TransformStats,
};
pub use reference::{
    AxisMode, EffectiveSheetReference, FormulaInstance, FormulaShape, ReferenceBinding,
    ReferenceDescriptor, ResolvedReference, SheetIntent,
};
