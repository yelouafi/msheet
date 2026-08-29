//! Constant-size stable anchors for rectangular range-reference targets.

use std::collections::BTreeMap;
use std::fmt;

use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellRange, CellsDownInsertion, CellsLeftDeletion,
    CellsRightInsertion, CellsUpDeletion, ColumnDeletion, ColumnInsertion, RangeCopy, RangeMove,
    RowDeletion, RowInsertion, SheetId,
};

use crate::{AxisMode, EffectiveSheetReference, EncodedAxis, SheetIntent};

/// Stable identity of one normalized rectangular target lineage.
#[derive(Clone, Copy, Debug, Eq, Ord, PartialEq, PartialOrd)]
pub struct RangeAnchorId(u64);

impl RangeAnchorId {
    /// Returns the deterministic prototype-local identity token.
    #[must_use]
    pub const fn token(self) -> u64 {
        self.0
    }
}

/// Version-local state of one rectangular range anchor.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum RangeAnchorState {
    /// The lineage currently denotes this normalized rectangle.
    Live(CellRange),
    /// The complete rectangle was destructively overwritten or deleted.
    Deleted,
}

/// Axis modes authored for one endpoint of a range occurrence.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct RangeEndpointDescriptor {
    row: AxisMode,
    column: AxisMode,
}

impl RangeEndpointDescriptor {
    /// Constructs one endpoint descriptor.
    #[must_use]
    pub const fn new(row: AxisMode, column: AxisMode) -> Self {
        Self { row, column }
    }

    /// Returns the endpoint's row mode.
    #[must_use]
    pub const fn row(self) -> AxisMode {
        self.row
    }

    /// Returns the endpoint's column mode.
    #[must_use]
    pub const fn column(self) -> AxisMode {
        self.column
    }
}

/// Shape-side description of one rectangular range occurrence.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct RangeReferenceDescriptor {
    first: RangeEndpointDescriptor,
    second: RangeEndpointDescriptor,
    sheet: SheetIntent,
}

impl RangeReferenceDescriptor {
    /// Constructs one range-reference descriptor.
    #[must_use]
    pub const fn new(
        first: RangeEndpointDescriptor,
        second: RangeEndpointDescriptor,
        sheet: SheetIntent,
    ) -> Self {
        Self {
            first,
            second,
            sheet,
        }
    }

    /// Returns the first authored endpoint descriptor.
    #[must_use]
    pub const fn first(self) -> RangeEndpointDescriptor {
        self.first
    }

    /// Returns the second authored endpoint descriptor.
    #[must_use]
    pub const fn second(self) -> RangeEndpointDescriptor {
        self.second
    }

    /// Returns the authored worksheet intent.
    #[must_use]
    pub const fn sheet(self) -> SheetIntent {
        self.sheet
    }
}

/// Reusable formula shape for one range occurrence.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct RangeFormulaShape {
    occurrence_id: u32,
    reference: RangeReferenceDescriptor,
}

impl RangeFormulaShape {
    /// Constructs one reusable range formula shape.
    #[must_use]
    pub const fn new(occurrence_id: u32, reference: RangeReferenceDescriptor) -> Self {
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

    /// Returns the range-reference descriptor.
    #[must_use]
    pub const fn reference(self) -> RangeReferenceDescriptor {
        self.reference
    }
}

/// Authored endpoint ordering relative to a normalized rectangle.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct RangeOrientation {
    first_row_is_end: bool,
    first_column_is_end: bool,
}

impl RangeOrientation {
    const fn new(first_row_is_end: bool, first_column_is_end: bool) -> Self {
        Self {
            first_row_is_end,
            first_column_is_end,
        }
    }

    /// Returns whether the first authored row is the rectangle's final row.
    #[must_use]
    pub const fn first_row_is_end(self) -> bool {
        self.first_row_is_end
    }

    /// Returns whether the first authored column is the rectangle's final column.
    #[must_use]
    pub const fn first_column_is_end(self) -> bool {
        self.first_column_is_end
    }
}

/// Four encoded endpoint axes retained when a copied range is currently invalid.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct EncodedRangeEndpoints {
    first_row: EncodedAxis,
    first_column: EncodedAxis,
    second_row: EncodedAxis,
    second_column: EncodedAxis,
}

impl EncodedRangeEndpoints {
    /// Returns the first endpoint's row encoding.
    #[must_use]
    pub const fn first_row(self) -> EncodedAxis {
        self.first_row
    }

    /// Returns the first endpoint's column encoding.
    #[must_use]
    pub const fn first_column(self) -> EncodedAxis {
        self.first_column
    }

    /// Returns the second endpoint's row encoding.
    #[must_use]
    pub const fn second_row(self) -> EncodedAxis {
        self.second_row
    }

    /// Returns the second endpoint's column encoding.
    #[must_use]
    pub const fn second_column(self) -> EncodedAxis {
        self.second_column
    }
}

/// Placement-owned target state for one range occurrence.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum RangeReferenceBinding {
    /// Live normalized range anchor plus authored endpoint orientation.
    Anchor {
        /// Stable rectangle identity.
        anchor: RangeAnchorId,
        /// Mapping from authored endpoint order to normalized bounds.
        orientation: RangeOrientation,
    },
    /// Encoded copied intent that currently leaves the coordinate domain.
    InvalidRelative(EncodedRangeEndpoints),
    /// Explicit worksheet lookup was already broken.
    BrokenSheet,
}

/// Placement-owned instance of one reusable range formula shape.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct RangeFormulaInstance {
    shape: RangeFormulaShape,
    binding: RangeReferenceBinding,
    effective_sheet: EffectiveSheetReference,
}

impl RangeFormulaInstance {
    fn new(
        shape: RangeFormulaShape,
        binding: RangeReferenceBinding,
        effective_sheet: EffectiveSheetReference,
    ) -> Self {
        Self {
            shape,
            binding,
            effective_sheet,
        }
    }

    /// Returns the reusable formula shape.
    #[must_use]
    pub const fn shape(self) -> RangeFormulaShape {
        self.shape
    }

    /// Returns the placement-owned binding.
    #[must_use]
    pub const fn binding(self) -> RangeReferenceBinding {
        self.binding
    }

    /// Returns the effective worksheet-reference state.
    #[must_use]
    pub const fn effective_sheet(self) -> EffectiveSheetReference {
        self.effective_sheet
    }
}

/// Resolved semantic result of one rectangular range occurrence.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ResolvedRangeReference {
    /// Live normalized rectangle and its authored endpoint orientation.
    Range {
        /// Current normalized rectangle.
        range: CellRange,
        /// Authored endpoint order within the rectangle.
        orientation: RangeOrientation,
    },
    /// Once-live rectangle was completely removed or overwritten.
    Deleted,
    /// Retained relative endpoint encoding is currently outside the domain.
    InvalidRelative,
    /// Explicit worksheet intent was already broken.
    BrokenSheet,
}

/// Counts range-anchor changes made by one structural projection.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub struct RangeTransformStats {
    /// Live rectangles whose bounds or worksheet changed.
    pub relocated_anchors: usize,
    /// Live rectangles that became permanent tombstones.
    pub deleted_anchors: usize,
}

/// Failure produced by the disposable rectangular range model.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum RangeAnchorError {
    /// Formula owner and target disagree with current-sheet intent.
    CurrentSheetMismatch,
    /// Formula target disagrees with explicit-sheet intent.
    ExplicitSheetMismatch,
    /// Authored endpoints occupy different worksheets.
    EndpointSheetMismatch,
    /// A normalized rectangle cannot represent an endpoint at the domain limit.
    CoordinateOverflow,
    /// A relative endpoint offset does not fit the durable encoding.
    RelativeReferenceOverflow,
    /// The supplied formula owner is outside the copy source.
    FormulaOwnerOutsideCopySource,
    /// Prototype identity allocation was exhausted.
    IdentityExhausted,
    /// A referenced anchor is missing from the model.
    InvariantViolation,
}

impl fmt::Display for RangeAnchorError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(
            formatter,
            "rectangular range-anchor operation failed: {self:?}"
        )
    }
}

impl std::error::Error for RangeAnchorError {}

/// Sparse constant-size anchor model for rectangular range-reference targets.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct RangeAnchorModel {
    next_anchor_token: u64,
    anchors: BTreeMap<RangeAnchorId, RangeAnchorState>,
}

impl Default for RangeAnchorModel {
    fn default() -> Self {
        Self {
            next_anchor_token: 1,
            anchors: BTreeMap::new(),
        }
    }
}

impl RangeAnchorModel {
    /// Constructs an empty rectangular range-anchor model.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Returns the number of materialized rectangular lineages.
    #[must_use]
    pub fn anchor_count(&self) -> usize {
        self.anchors.len()
    }

    /// Returns one range anchor's current state.
    #[must_use]
    pub fn anchor_state(&self, anchor: RangeAnchorId) -> Option<RangeAnchorState> {
        self.anchors.get(&anchor).copied()
    }

    /// Binds one valid authored rectangular occurrence.
    ///
    /// Identical live rectangles share one sparse anchor; rectangle area does
    /// not affect materialization cost.
    ///
    /// # Errors
    ///
    /// Returns an error for sheet disagreement, coordinate or relative-offset
    /// overflow, or exhausted identity allocation.
    pub fn bind_formula(
        &mut self,
        owner: CellAddress,
        first: CellAddress,
        second: CellAddress,
        shape: RangeFormulaShape,
    ) -> Result<RangeFormulaInstance, RangeAnchorError> {
        validate_entry_sheets(owner, first, second, shape)?;
        let _ = encode_endpoints(owner, first, second, shape)?;
        let (range, orientation) = normalize_endpoints(first, second)?;
        let anchor = self.materialize(range)?;
        let effective_sheet = match shape.reference().sheet() {
            SheetIntent::Current => EffectiveSheetReference::Current,
            SheetIntent::Explicit(sheet) => EffectiveSheetReference::Explicit(sheet),
        };
        Ok(RangeFormulaInstance::new(
            shape,
            RangeReferenceBinding::Anchor {
                anchor,
                orientation,
            },
            effective_sheet,
        ))
    }

    /// Copies one range formula through a normalized range-copy command.
    ///
    /// Relative endpoint axes resolve from the copied owner, absolute axes stay
    /// fixed, and endpoint orientation remains recoverable after normalization.
    ///
    /// # Errors
    ///
    /// Returns an error when the owner is outside the copy source, a live edge
    /// cannot be encoded, or range identity allocation is exhausted.
    pub fn copy_formula(
        &mut self,
        source_owner: CellAddress,
        instance: RangeFormulaInstance,
        copying: RangeCopy,
    ) -> Result<(CellAddress, RangeFormulaInstance), RangeAnchorError> {
        if !copying.source().contains(source_owner) {
            return Err(RangeAnchorError::FormulaOwnerOutsideCopySource);
        }
        let target_owner = copying.transform_source_address(source_owner);
        let encoding = match instance.binding() {
            RangeReferenceBinding::Anchor {
                anchor,
                orientation,
            } => match self.anchor_state(anchor) {
                Some(RangeAnchorState::Live(range)) => {
                    let (first, second) = oriented_endpoints(range, orientation);
                    encode_endpoints(source_owner, first, second, instance.shape())?
                }
                Some(RangeAnchorState::Deleted) => {
                    return Ok((target_owner, instance));
                }
                None => return Err(RangeAnchorError::InvariantViolation),
            },
            RangeReferenceBinding::InvalidRelative(encoding) => encoding,
            RangeReferenceBinding::BrokenSheet => return Ok((target_owner, instance)),
        };
        let sheet_id = match instance.effective_sheet() {
            EffectiveSheetReference::Current => target_owner.sheet_id(),
            EffectiveSheetReference::Explicit(sheet_id) => sheet_id,
        };
        let binding = match resolve_endpoints(target_owner, sheet_id, encoding) {
            Some((first, second)) => {
                let (range, orientation) = normalize_endpoints(first, second)?;
                RangeReferenceBinding::Anchor {
                    anchor: self.materialize(range)?,
                    orientation,
                }
            }
            None => RangeReferenceBinding::InvalidRelative(encoding),
        };
        Ok((
            target_owner,
            RangeFormulaInstance::new(instance.shape(), binding, instance.effective_sheet()),
        ))
    }

    /// Resolves one range occurrence through its stable anchor.
    #[must_use]
    pub fn resolve_formula_range(&self, instance: RangeFormulaInstance) -> ResolvedRangeReference {
        match instance.binding() {
            RangeReferenceBinding::Anchor {
                anchor,
                orientation,
            } => match self.anchor_state(anchor) {
                Some(RangeAnchorState::Live(range)) => {
                    ResolvedRangeReference::Range { range, orientation }
                }
                Some(RangeAnchorState::Deleted) | None => ResolvedRangeReference::Deleted,
            },
            RangeReferenceBinding::InvalidRelative(_) => ResolvedRangeReference::InvalidRelative,
            RangeReferenceBinding::BrokenSheet => ResolvedRangeReference::BrokenSheet,
        }
    }

    /// Derives normalized A1-style text for the experimental range occurrence.
    #[must_use]
    pub fn formula_text(&self, _owner: CellAddress, instance: RangeFormulaInstance) -> String {
        let ResolvedRangeReference::Range { range, orientation } =
            self.resolve_formula_range(instance)
        else {
            return String::from("=#REF!");
        };
        let (first, second) = oriented_endpoints(range, orientation);
        let descriptor = instance.shape().reference();
        let prefix = match instance.effective_sheet() {
            EffectiveSheetReference::Current => String::new(),
            EffectiveSheetReference::Explicit(sheet_id) => {
                format!("S{}!", sheet_id.token())
            }
        };
        format!(
            "={prefix}{}:{}",
            render_endpoint(first, descriptor.first()),
            render_endpoint(second, descriptor.second())
        )
    }

    /// Projects range anchors through a whole-row insertion.
    ///
    /// # Errors
    ///
    /// Returns an error if a transformed boundary leaves the coordinate domain.
    pub fn insert_rows(
        &mut self,
        insertion: RowInsertion,
    ) -> Result<RangeTransformStats, RangeAnchorError> {
        self.transform_ranges(|range| {
            if range.sheet_id() != insertion.sheet_id() {
                return Ok(Some(range));
            }
            insert_range_rows(range, insertion.start_row(), insertion.count().get()).map(Some)
        })
    }

    /// Projects range anchors through a whole-column insertion.
    ///
    /// # Errors
    ///
    /// Returns an error if a transformed boundary leaves the coordinate domain.
    pub fn insert_columns(
        &mut self,
        insertion: ColumnInsertion,
    ) -> Result<RangeTransformStats, RangeAnchorError> {
        self.transform_ranges(|range| {
            if range.sheet_id() != insertion.sheet_id() {
                return Ok(Some(range));
            }
            insert_range_columns(range, insertion.start_column(), insertion.count().get()).map(Some)
        })
    }

    /// Projects range anchors through a whole-row deletion.
    ///
    /// # Errors
    ///
    /// Returns an error only if a normalized transformed rectangle cannot be rebuilt.
    pub fn delete_rows(
        &mut self,
        deletion: RowDeletion,
    ) -> Result<RangeTransformStats, RangeAnchorError> {
        self.transform_ranges(|range| {
            if range.sheet_id() != deletion.sheet_id() {
                return Ok(Some(range));
            }
            delete_range_rows(range, deletion.start_row(), deletion.count().get())
        })
    }

    /// Projects range anchors through a whole-column deletion.
    ///
    /// # Errors
    ///
    /// Returns an error only if a normalized transformed rectangle cannot be rebuilt.
    pub fn delete_columns(
        &mut self,
        deletion: ColumnDeletion,
    ) -> Result<RangeTransformStats, RangeAnchorError> {
        self.transform_ranges(|range| {
            if range.sheet_id() != deletion.sheet_id() {
                return Ok(Some(range));
            }
            delete_range_columns(range, deletion.start_column(), deletion.count().get())
        })
    }

    /// Projects anchors through a bounded downward insertion.
    ///
    /// A partial perpendicular-lane overlap leaves a rectangle unchanged, as
    /// observed in Excel; only a lane covering the complete range width applies
    /// the row transform.
    ///
    /// # Errors
    ///
    /// Returns an error if a transformed boundary leaves the coordinate domain.
    pub fn insert_cells_down(
        &mut self,
        insertion: CellsDownInsertion,
    ) -> Result<RangeTransformStats, RangeAnchorError> {
        self.transform_ranges(|range| {
            if range.sheet_id() != insertion.sheet_id()
                || !covers_interval(
                    insertion.start_column(),
                    insertion.column_count().get(),
                    range.start().column(),
                    range.end_exclusive().column(),
                )
            {
                return Ok(Some(range));
            }
            insert_range_rows(range, insertion.start_row(), insertion.count().get()).map(Some)
        })
    }

    /// Projects anchors through a bounded upward deletion.
    ///
    /// # Errors
    ///
    /// Returns an error only if a normalized transformed rectangle cannot be rebuilt.
    pub fn delete_cells_up(
        &mut self,
        deletion: CellsUpDeletion,
    ) -> Result<RangeTransformStats, RangeAnchorError> {
        self.transform_ranges(|range| {
            if range.sheet_id() != deletion.sheet_id()
                || !covers_interval(
                    deletion.start_column(),
                    deletion.column_count().get(),
                    range.start().column(),
                    range.end_exclusive().column(),
                )
            {
                return Ok(Some(range));
            }
            delete_range_rows(range, deletion.start_row(), deletion.count().get())
        })
    }

    /// Projects anchors through a bounded rightward insertion.
    ///
    /// # Errors
    ///
    /// Returns an error if a transformed boundary leaves the coordinate domain.
    pub fn insert_cells_right(
        &mut self,
        insertion: CellsRightInsertion,
    ) -> Result<RangeTransformStats, RangeAnchorError> {
        self.transform_ranges(|range| {
            if range.sheet_id() != insertion.sheet_id()
                || !covers_interval(
                    insertion.start_row(),
                    insertion.row_count().get(),
                    range.start().row(),
                    range.end_exclusive().row(),
                )
            {
                return Ok(Some(range));
            }
            insert_range_columns(range, insertion.start_column(), insertion.count().get()).map(Some)
        })
    }

    /// Projects anchors through a bounded leftward deletion.
    ///
    /// # Errors
    ///
    /// Returns an error only if a normalized transformed rectangle cannot be rebuilt.
    pub fn delete_cells_left(
        &mut self,
        deletion: CellsLeftDeletion,
    ) -> Result<RangeTransformStats, RangeAnchorError> {
        self.transform_ranges(|range| {
            if range.sheet_id() != deletion.sheet_id()
                || !covers_interval(
                    deletion.start_row(),
                    deletion.row_count().get(),
                    range.start().row(),
                    range.end_exclusive().row(),
                )
            {
                return Ok(Some(range));
            }
            delete_range_columns(range, deletion.start_column(), deletion.count().get())
        })
    }

    /// Projects anchors through Excel-compatible rectangular move rules.
    ///
    /// A source containing the complete referenced rectangle moves it; otherwise
    /// a destination containing it deletes it; every partial overlap is unchanged.
    ///
    /// # Errors
    ///
    /// Returns an error only if a normalized translated rectangle cannot be rebuilt.
    pub fn move_range(
        &mut self,
        movement: RangeMove,
    ) -> Result<RangeTransformStats, RangeAnchorError> {
        self.transform_ranges(|range| {
            if contains_range(movement.source(), range) {
                return translate_contained_range(range, movement).map(Some);
            }
            if contains_range(movement.target(), range) {
                return Ok(None);
            }
            Ok(Some(range))
        })
    }

    fn materialize(&mut self, range: CellRange) -> Result<RangeAnchorId, RangeAnchorError> {
        if let Some((anchor, _)) = self
            .anchors
            .iter()
            .find(|(_, state)| **state == RangeAnchorState::Live(range))
        {
            return Ok(*anchor);
        }
        let token = self.next_anchor_token;
        self.next_anchor_token = token
            .checked_add(1)
            .ok_or(RangeAnchorError::IdentityExhausted)?;
        let anchor = RangeAnchorId(token);
        self.anchors.insert(anchor, RangeAnchorState::Live(range));
        Ok(anchor)
    }

    fn transform_ranges(
        &mut self,
        mut transform: impl FnMut(CellRange) -> Result<Option<CellRange>, RangeAnchorError>,
    ) -> Result<RangeTransformStats, RangeAnchorError> {
        let mut candidate = self.clone();
        let mut stats = RangeTransformStats::default();
        for state in candidate.anchors.values_mut() {
            let RangeAnchorState::Live(before) = *state else {
                continue;
            };
            match transform(before)? {
                Some(after) if after == before => {}
                Some(after) => {
                    *state = RangeAnchorState::Live(after);
                    stats.relocated_anchors += 1;
                }
                None => {
                    *state = RangeAnchorState::Deleted;
                    stats.deleted_anchors += 1;
                }
            }
        }
        *self = candidate;
        Ok(stats)
    }
}

fn validate_entry_sheets(
    owner: CellAddress,
    first: CellAddress,
    second: CellAddress,
    shape: RangeFormulaShape,
) -> Result<(), RangeAnchorError> {
    if first.sheet_id() != second.sheet_id() {
        return Err(RangeAnchorError::EndpointSheetMismatch);
    }
    match shape.reference().sheet() {
        SheetIntent::Current if owner.sheet_id() != first.sheet_id() => {
            Err(RangeAnchorError::CurrentSheetMismatch)
        }
        SheetIntent::Explicit(sheet) if sheet != first.sheet_id() => {
            Err(RangeAnchorError::ExplicitSheetMismatch)
        }
        SheetIntent::Current | SheetIntent::Explicit(_) => Ok(()),
    }
}

fn encode_endpoints(
    owner: CellAddress,
    first: CellAddress,
    second: CellAddress,
    shape: RangeFormulaShape,
) -> Result<EncodedRangeEndpoints, RangeAnchorError> {
    let descriptor = shape.reference();
    Ok(EncodedRangeEndpoints {
        first_row: encode_axis(
            descriptor.first().row(),
            owner.coordinate().row(),
            first.coordinate().row(),
        )?,
        first_column: encode_axis(
            descriptor.first().column(),
            owner.coordinate().column(),
            first.coordinate().column(),
        )?,
        second_row: encode_axis(
            descriptor.second().row(),
            owner.coordinate().row(),
            second.coordinate().row(),
        )?,
        second_column: encode_axis(
            descriptor.second().column(),
            owner.coordinate().column(),
            second.coordinate().column(),
        )?,
    })
}

fn encode_axis(mode: AxisMode, owner: u32, target: u32) -> Result<EncodedAxis, RangeAnchorError> {
    if mode == AxisMode::Absolute {
        return Ok(EncodedAxis::Absolute(target));
    }
    i32::try_from(i64::from(target) - i64::from(owner))
        .map(EncodedAxis::Relative)
        .map_err(|_| RangeAnchorError::RelativeReferenceOverflow)
}

fn resolve_endpoints(
    owner: CellAddress,
    sheet_id: SheetId,
    encoding: EncodedRangeEndpoints,
) -> Option<(CellAddress, CellAddress)> {
    let first = CellCoordinate::new(
        resolve_axis(encoding.first_row, owner.coordinate().row())?,
        resolve_axis(encoding.first_column, owner.coordinate().column())?,
    );
    let second = CellCoordinate::new(
        resolve_axis(encoding.second_row, owner.coordinate().row())?,
        resolve_axis(encoding.second_column, owner.coordinate().column())?,
    );
    Some((
        CellAddress::new(sheet_id, first),
        CellAddress::new(sheet_id, second),
    ))
}

fn resolve_axis(axis: EncodedAxis, owner: u32) -> Option<u32> {
    match axis {
        EncodedAxis::Absolute(coordinate) => Some(coordinate),
        EncodedAxis::Relative(offset) => u32::try_from(i64::from(owner) + i64::from(offset)).ok(),
    }
}

fn normalize_endpoints(
    first: CellAddress,
    second: CellAddress,
) -> Result<(CellRange, RangeOrientation), RangeAnchorError> {
    if first.sheet_id() != second.sheet_id() {
        return Err(RangeAnchorError::EndpointSheetMismatch);
    }
    let first_row_is_end = first.coordinate().row() > second.coordinate().row();
    let first_column_is_end = first.coordinate().column() > second.coordinate().column();
    let start = CellCoordinate::new(
        first.coordinate().row().min(second.coordinate().row()),
        first
            .coordinate()
            .column()
            .min(second.coordinate().column()),
    );
    let end_exclusive = CellCoordinate::new(
        first
            .coordinate()
            .row()
            .max(second.coordinate().row())
            .checked_add(1)
            .ok_or(RangeAnchorError::CoordinateOverflow)?,
        first
            .coordinate()
            .column()
            .max(second.coordinate().column())
            .checked_add(1)
            .ok_or(RangeAnchorError::CoordinateOverflow)?,
    );
    let range = CellRange::new(first.sheet_id(), start, end_exclusive)
        .map_err(|_| RangeAnchorError::CoordinateOverflow)?;
    Ok((
        range,
        RangeOrientation::new(first_row_is_end, first_column_is_end),
    ))
}

fn oriented_endpoints(
    range: CellRange,
    orientation: RangeOrientation,
) -> (CellAddress, CellAddress) {
    let first = CellCoordinate::new(
        if orientation.first_row_is_end {
            range.end_exclusive().row() - 1
        } else {
            range.start().row()
        },
        if orientation.first_column_is_end {
            range.end_exclusive().column() - 1
        } else {
            range.start().column()
        },
    );
    let second = CellCoordinate::new(
        if orientation.first_row_is_end {
            range.start().row()
        } else {
            range.end_exclusive().row() - 1
        },
        if orientation.first_column_is_end {
            range.start().column()
        } else {
            range.end_exclusive().column() - 1
        },
    );
    (
        CellAddress::new(range.sheet_id(), first),
        CellAddress::new(range.sheet_id(), second),
    )
}

fn insert_range_rows(range: CellRange, at: u32, count: u32) -> Result<CellRange, RangeAnchorError> {
    let (start, end) =
        insert_interval(range.start().row(), range.end_exclusive().row(), at, count)?;
    rebuild_range(
        range,
        CellCoordinate::new(start, range.start().column()),
        CellCoordinate::new(end, range.end_exclusive().column()),
    )
}

fn insert_range_columns(
    range: CellRange,
    at: u32,
    count: u32,
) -> Result<CellRange, RangeAnchorError> {
    let (start, end) = insert_interval(
        range.start().column(),
        range.end_exclusive().column(),
        at,
        count,
    )?;
    rebuild_range(
        range,
        CellCoordinate::new(range.start().row(), start),
        CellCoordinate::new(range.end_exclusive().row(), end),
    )
}

fn delete_range_rows(
    range: CellRange,
    at: u32,
    count: u32,
) -> Result<Option<CellRange>, RangeAnchorError> {
    let Some((start, end)) =
        delete_interval(range.start().row(), range.end_exclusive().row(), at, count)?
    else {
        return Ok(None);
    };
    rebuild_range(
        range,
        CellCoordinate::new(start, range.start().column()),
        CellCoordinate::new(end, range.end_exclusive().column()),
    )
    .map(Some)
}

fn delete_range_columns(
    range: CellRange,
    at: u32,
    count: u32,
) -> Result<Option<CellRange>, RangeAnchorError> {
    let Some((start, end)) = delete_interval(
        range.start().column(),
        range.end_exclusive().column(),
        at,
        count,
    )?
    else {
        return Ok(None);
    };
    rebuild_range(
        range,
        CellCoordinate::new(range.start().row(), start),
        CellCoordinate::new(range.end_exclusive().row(), end),
    )
    .map(Some)
}

fn insert_interval(
    start: u32,
    end: u32,
    at: u32,
    count: u32,
) -> Result<(u32, u32), RangeAnchorError> {
    if at <= start {
        return Ok((checked_add(start, count)?, checked_add(end, count)?));
    }
    if at < end {
        return Ok((start, checked_add(end, count)?));
    }
    Ok((start, end))
}

fn delete_interval(
    start: u32,
    end: u32,
    at: u32,
    count: u32,
) -> Result<Option<(u32, u32)>, RangeAnchorError> {
    let deletion_end = u64::from(at) + u64::from(count);
    let transformed_start = transform_start_boundary(start, at, deletion_end)?;
    let transformed_end = transform_end_boundary(end, at, deletion_end)?;
    Ok((transformed_start < transformed_end).then_some((transformed_start, transformed_end)))
}

fn transform_start_boundary(
    boundary: u32,
    at: u32,
    deletion_end: u64,
) -> Result<u32, RangeAnchorError> {
    if boundary < at {
        return Ok(boundary);
    }
    if u64::from(boundary) < deletion_end {
        return Ok(at);
    }
    u32::try_from(u64::from(boundary) - (deletion_end - u64::from(at)))
        .map_err(|_| RangeAnchorError::CoordinateOverflow)
}

fn transform_end_boundary(
    boundary: u32,
    at: u32,
    deletion_end: u64,
) -> Result<u32, RangeAnchorError> {
    if boundary <= at {
        return Ok(boundary);
    }
    if u64::from(boundary) < deletion_end {
        return Ok(at);
    }
    u32::try_from(u64::from(boundary) - (deletion_end - u64::from(at)))
        .map_err(|_| RangeAnchorError::CoordinateOverflow)
}

fn checked_add(coordinate: u32, count: u32) -> Result<u32, RangeAnchorError> {
    coordinate
        .checked_add(count)
        .ok_or(RangeAnchorError::CoordinateOverflow)
}

fn rebuild_range(
    original: CellRange,
    start: CellCoordinate,
    end_exclusive: CellCoordinate,
) -> Result<CellRange, RangeAnchorError> {
    CellRange::new(original.sheet_id(), start, end_exclusive)
        .map_err(|_| RangeAnchorError::CoordinateOverflow)
}

fn covers_interval(lane_start: u32, lane_count: u32, start: u32, end: u32) -> bool {
    lane_start <= start && u64::from(lane_start) + u64::from(lane_count) >= u64::from(end)
}

fn contains_range(outer: CellRange, inner: CellRange) -> bool {
    outer.sheet_id() == inner.sheet_id()
        && outer.start().row() <= inner.start().row()
        && outer.start().column() <= inner.start().column()
        && outer.end_exclusive().row() >= inner.end_exclusive().row()
        && outer.end_exclusive().column() >= inner.end_exclusive().column()
}

fn translate_contained_range(
    range: CellRange,
    movement: RangeMove,
) -> Result<CellRange, RangeAnchorError> {
    let row_offset = range.start().row() - movement.source().start().row();
    let column_offset = range.start().column() - movement.source().start().column();
    let row_count = range.end_exclusive().row() - range.start().row();
    let column_count = range.end_exclusive().column() - range.start().column();
    let start = CellCoordinate::new(
        checked_add(movement.target().start().row(), row_offset)?,
        checked_add(movement.target().start().column(), column_offset)?,
    );
    let end = CellCoordinate::new(
        checked_add(start.row(), row_count)?,
        checked_add(start.column(), column_count)?,
    );
    CellRange::new(movement.target().sheet_id(), start, end)
        .map_err(|_| RangeAnchorError::CoordinateOverflow)
}

fn render_endpoint(target: CellAddress, descriptor: RangeEndpointDescriptor) -> String {
    format!(
        "{}{}{}{}",
        if descriptor.column() == AxisMode::Absolute {
            "$"
        } else {
            ""
        },
        column_label(target.coordinate().column()),
        if descriptor.row() == AxisMode::Absolute {
            "$"
        } else {
            ""
        },
        u64::from(target.coordinate().row()) + 1
    )
}

fn column_label(column: u32) -> String {
    let mut value = u64::from(column) + 1;
    let mut reversed = Vec::new();
    while value > 0 {
        let remainder = u8::try_from((value - 1) % 26).unwrap_or_default();
        reversed.push(char::from(b'A' + remainder));
        value = (value - 1) / 26;
    }
    reversed.into_iter().rev().collect()
}
