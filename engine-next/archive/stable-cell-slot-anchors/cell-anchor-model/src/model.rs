//! Sparse anchor placement, content ownership, and structural projection.

use std::collections::{BTreeMap, BTreeSet};
use std::fmt;
use std::num::NonZeroU64;

use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellsDownInsertion, CellsLeftDeletion, CellsRightInsertion,
    CellsUpDeletion, ColumnDeletion, ColumnInsertion, RangeCopy, RangeMove, RowDeletion,
    RowInsertion,
};

use crate::reference::{
    AxisMode, EffectiveSheetReference, EncodedAxis, FormulaInstance, FormulaShape,
    ReferenceBinding, ResolvedReference, SheetIntent,
};

/// Stable identity of one referenceable cell-slot lineage in the prototype.
#[derive(Clone, Copy, Debug, Eq, Hash, Ord, PartialEq, PartialOrd)]
pub struct CellSlotAnchorId(NonZeroU64);

impl CellSlotAnchorId {
    /// Returns the prototype-local identity token.
    #[must_use]
    pub const fn token(self) -> u64 {
        self.0.get()
    }
}

/// Version-local placement state of one materialized slot lineage.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum AnchorState {
    /// The lineage currently occupies this address.
    Live(CellAddress),
    /// The lineage was permanently removed or destructively overwritten.
    Deleted,
}

/// Minimal canonical payload needed to observe anchor ownership.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum PrototypeContent {
    /// One typed integer literal.
    Literal(i64),
    /// One direct-cell formula occurrence.
    Formula(FormulaInstance),
}

/// Observable work performed by one structural prototype operation.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub struct TransformStats {
    /// Number of live anchors whose addresses changed.
    pub relocated_anchors: usize,
    /// Number of live anchors converted to permanent tombstones.
    pub deleted_anchors: usize,
    /// Number of incident formula edges whose sheet state transitioned.
    pub transitioned_sheet_edges: usize,
    /// Number of formula edges cloned and transported by copy.
    pub copied_formula_edges: usize,
}

/// Failure to construct or transform the experimental anchor model.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum AnchorModelError {
    /// The prototype-local anchor token space is exhausted.
    IdentityExhausted,
    /// A normalized insertion or copied relative edge leaves the coordinate domain.
    CoordinateOverflow(CellAddress),
    /// Copy transport moved one relative reference axis outside the coordinate domain.
    RelativeReferenceOverflow,
    /// Two distinct live lineages projected onto the same address unexpectedly.
    AddressCollision(CellAddress),
    /// Formula entry paired current or explicit sheet intent with the wrong target sheet.
    SheetIntentMismatch,
    /// Internal indexes disagree with authoritative anchor records.
    InvariantViolation(&'static str),
}

impl fmt::Display for AnchorModelError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "cell-anchor prototype failed: {self:?}")
    }
}

impl std::error::Error for AnchorModelError {}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
struct AnchorRecord {
    state: AnchorState,
    content: Option<PrototypeContent>,
}

/// Sparse, mutable candidate used to exercise stable cell-slot anchors.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct AnchorModel {
    next_anchor_token: u64,
    anchors: BTreeMap<CellSlotAnchorId, AnchorRecord>,
    live_by_address: BTreeMap<CellAddress, CellSlotAnchorId>,
    formula_owners: BTreeSet<CellSlotAnchorId>,
    dependents_by_target: BTreeMap<CellSlotAnchorId, BTreeSet<CellSlotAnchorId>>,
}

impl Default for AnchorModel {
    fn default() -> Self {
        Self {
            next_anchor_token: 1,
            anchors: BTreeMap::new(),
            live_by_address: BTreeMap::new(),
            formula_owners: BTreeSet::new(),
            dependents_by_target: BTreeMap::new(),
        }
    }
}

impl AnchorModel {
    /// Constructs an empty sparse anchor model.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Returns the materialized live anchor at an address, if any.
    #[must_use]
    pub fn anchor_at(&self, address: CellAddress) -> Option<CellSlotAnchorId> {
        self.live_by_address.get(&address).copied()
    }

    /// Returns one anchor's state in this model version.
    #[must_use]
    pub fn anchor_state(&self, anchor: CellSlotAnchorId) -> Option<AnchorState> {
        self.anchors.get(&anchor).map(|record| record.state)
    }

    /// Returns canonical content at one live address.
    #[must_use]
    pub fn content_at(&self, address: CellAddress) -> Option<PrototypeContent> {
        let anchor = self.anchor_at(address)?;
        self.anchors.get(&anchor)?.content
    }

    /// Returns the formula instance stored at one live address.
    #[must_use]
    pub fn formula_at(&self, address: CellAddress) -> Option<FormulaInstance> {
        match self.content_at(address)? {
            PrototypeContent::Formula(formula) => Some(formula),
            PrototypeContent::Literal(_) => None,
        }
    }

    /// Installs or replaces one literal without replacing the slot lineage.
    ///
    /// # Errors
    ///
    /// Returns an error only when prototype identity allocation is exhausted or
    /// an internal invariant would be violated.
    pub fn set_literal(
        &mut self,
        address: CellAddress,
        value: i64,
    ) -> Result<(), AnchorModelError> {
        let mut candidate = self.clone();
        let owner = candidate.materialize(address)?;
        candidate.set_anchor_content(owner, Some(PrototypeContent::Literal(value)))?;
        candidate.validate()?;
        *self = candidate;
        Ok(())
    }

    /// Installs one valid direct-cell formula and materializes a blank target.
    ///
    /// # Errors
    ///
    /// Returns an error when sheet intent disagrees with the supplied addresses,
    /// prototype identity allocation is exhausted, or an invariant fails.
    pub fn set_formula(
        &mut self,
        owner_address: CellAddress,
        target_address: CellAddress,
        shape: FormulaShape,
    ) -> Result<(), AnchorModelError> {
        validate_entry_sheet(owner_address, target_address, shape)?;
        let _ = encode_reference(shape, owner_address, target_address)?;
        let mut candidate = self.clone();
        let owner = candidate.materialize(owner_address)?;
        let target = candidate.materialize(target_address)?;
        let sheet = match shape.reference().sheet() {
            SheetIntent::Current => EffectiveSheetReference::Current,
            SheetIntent::Explicit(sheet) => EffectiveSheetReference::Explicit(sheet),
        };
        let formula = FormulaInstance::new(shape, ReferenceBinding::Anchor(target), sheet);
        candidate.set_anchor_content(owner, Some(PrototypeContent::Formula(formula)))?;
        candidate.validate()?;
        *self = candidate;
        Ok(())
    }

    /// Clears canonical content while retaining any materialized slot lineage.
    ///
    /// # Errors
    ///
    /// Returns an error only when an internal invariant fails.
    pub fn clear_content(&mut self, address: CellAddress) -> Result<(), AnchorModelError> {
        let Some(owner) = self.anchor_at(address) else {
            return Ok(());
        };
        let mut candidate = self.clone();
        candidate.set_anchor_content(owner, None)?;
        candidate.validate()?;
        *self = candidate;
        Ok(())
    }

    /// Resolves the direct reference stored by the formula at `owner_address`.
    #[must_use]
    pub fn resolve_formula_reference(
        &self,
        owner_address: CellAddress,
    ) -> Option<ResolvedReference> {
        let formula = self.formula_at(owner_address)?;
        Some(self.resolve_binding(formula.binding()))
    }

    /// Derives normalized formula text for the one-reference prototype formula.
    #[must_use]
    pub fn formula_text(&self, owner_address: CellAddress) -> Option<String> {
        let formula = self.formula_at(owner_address)?;
        let ResolvedReference::Cell(target) = self.resolve_binding(formula.binding()) else {
            return Some(String::from("=#REF!"));
        };
        let descriptor = formula.shape().reference();
        let prefix = match formula.effective_sheet() {
            EffectiveSheetReference::Current if owner_address.sheet_id() == target.sheet_id() => {
                String::new()
            }
            EffectiveSheetReference::Current | EffectiveSheetReference::Explicit(_) => {
                format!("S{}!", target.sheet_id().token())
            }
        };
        Some(format!(
            "={prefix}{}",
            render_coordinate(target.coordinate(), descriptor.row(), descriptor.column())
        ))
    }

    /// Projects anchors through a whole-row insertion without visiting formulas.
    ///
    /// # Errors
    ///
    /// Returns an error on coordinate overflow, unexpected anchor collision, or
    /// an internal invariant violation.
    pub fn insert_rows(
        &mut self,
        insertion: RowInsertion,
    ) -> Result<TransformStats, AnchorModelError> {
        self.apply_insertion(|address| insertion.transform_address(address))
    }

    /// Projects anchors through a whole-column insertion without visiting formulas.
    ///
    /// # Errors
    ///
    /// Returns an error on coordinate overflow, unexpected anchor collision, or
    /// an internal invariant violation.
    pub fn insert_columns(
        &mut self,
        insertion: ColumnInsertion,
    ) -> Result<TransformStats, AnchorModelError> {
        self.apply_insertion(|address| insertion.transform_address(address))
    }

    /// Projects anchors through a bounded downward insertion without visiting formulas.
    ///
    /// # Errors
    ///
    /// Returns an error on coordinate overflow, unexpected anchor collision, or
    /// an internal invariant violation.
    pub fn insert_cells_down(
        &mut self,
        insertion: CellsDownInsertion,
    ) -> Result<TransformStats, AnchorModelError> {
        self.apply_insertion(|address| insertion.transform_address(address))
    }

    /// Projects anchors through a bounded rightward insertion without visiting formulas.
    ///
    /// # Errors
    ///
    /// Returns an error on coordinate overflow, unexpected anchor collision, or
    /// an internal invariant violation.
    pub fn insert_cells_right(
        &mut self,
        insertion: CellsRightInsertion,
    ) -> Result<TransformStats, AnchorModelError> {
        self.apply_insertion(|address| insertion.transform_address(address))
    }

    /// Projects anchors through a whole-row deletion.
    ///
    /// # Errors
    ///
    /// Returns an error on unexpected anchor collision or an internal invariant
    /// violation.
    pub fn delete_rows(
        &mut self,
        deletion: RowDeletion,
    ) -> Result<TransformStats, AnchorModelError> {
        self.apply_deletion(|address| deletion.transform_address(address))
    }

    /// Projects anchors through a whole-column deletion.
    ///
    /// # Errors
    ///
    /// Returns an error on unexpected anchor collision or an internal invariant
    /// violation.
    pub fn delete_columns(
        &mut self,
        deletion: ColumnDeletion,
    ) -> Result<TransformStats, AnchorModelError> {
        self.apply_deletion(|address| deletion.transform_address(address))
    }

    /// Projects anchors through a bounded upward deletion.
    ///
    /// # Errors
    ///
    /// Returns an error on unexpected anchor collision or an internal invariant
    /// violation.
    pub fn delete_cells_up(
        &mut self,
        deletion: CellsUpDeletion,
    ) -> Result<TransformStats, AnchorModelError> {
        self.apply_deletion(|address| deletion.transform_address(address))
    }

    /// Projects anchors through a bounded leftward deletion.
    ///
    /// # Errors
    ///
    /// Returns an error on unexpected anchor collision or an internal invariant
    /// violation.
    pub fn delete_cells_left(
        &mut self,
        deletion: CellsLeftDeletion,
    ) -> Result<TransformStats, AnchorModelError> {
        self.apply_deletion(|address| deletion.transform_address(address))
    }

    /// Applies source-following and destination-invalidating range-move identity.
    ///
    /// # Errors
    ///
    /// Returns an error on unexpected anchor collision or an internal invariant
    /// violation.
    pub fn move_range(&mut self, movement: RangeMove) -> Result<TransformStats, AnchorModelError> {
        if movement.is_identity() {
            return Ok(TransformStats::default());
        }
        let moved = self
            .live_by_address
            .iter()
            .filter_map(|(address, anchor)| movement.source().contains(*address).then_some(*anchor))
            .collect::<BTreeSet<_>>();
        let affected_owners = self.incident_formula_owners(&moved);
        let mut candidate = self.clone();
        let mut stats = candidate.project_live(
            |address| movement.transform_target_address(address),
            ProjectionKind::Deletion,
        )?;
        stats.transitioned_sheet_edges = candidate.reconcile_moved_sheet_edges(&affected_owners)?;
        candidate.validate()?;
        *self = candidate;
        Ok(stats)
    }

    /// Copies canonical payload while retaining destination slot identities.
    ///
    /// # Errors
    ///
    /// Returns an error when a live relative binding cannot be encoded, identity
    /// allocation is exhausted, or an invariant fails. An encoded relative
    /// reference outside the destination coordinate domain is retained as
    /// invalid intent. Failure leaves the model unchanged.
    pub fn copy_range(&mut self, copying: RangeCopy) -> Result<TransformStats, AnchorModelError> {
        if copying.is_identity() {
            return Ok(TransformStats::default());
        }
        let before = self.clone();
        let mut candidate = self.clone();
        let payload = snapshot_copy_payload(&before, copying);
        for (_, target, _) in &payload {
            if let Some(owner) = candidate.anchor_at(*target) {
                candidate.set_anchor_content(owner, None)?;
            }
        }
        let mut stats = TransformStats::default();
        for (source, target, content) in payload {
            let Some(content) = content else {
                continue;
            };
            let (copied, copied_edge) = candidate.copy_content(
                content,
                CopyContext {
                    before: &before,
                    source_owner: source,
                    target_owner: target,
                },
            )?;
            stats.copied_formula_edges += usize::from(copied_edge);
            let owner = candidate.materialize(target)?;
            candidate.set_anchor_content(owner, Some(copied))?;
        }
        candidate.validate()?;
        *self = candidate;
        Ok(stats)
    }

    /// Checks the prototype's bidirectional placement and reverse-edge indexes.
    ///
    /// # Errors
    ///
    /// Returns [`AnchorModelError::InvariantViolation`] for the first detected
    /// disagreement.
    pub fn validate(&self) -> Result<(), AnchorModelError> {
        self.validate_placements()?;
        self.validate_formula_indexes()
    }

    fn apply_insertion(
        &mut self,
        transform: impl FnMut(CellAddress) -> Option<CellAddress>,
    ) -> Result<TransformStats, AnchorModelError> {
        let mut candidate = self.clone();
        let stats = candidate.project_live(transform, ProjectionKind::Insertion)?;
        candidate.validate()?;
        *self = candidate;
        Ok(stats)
    }

    fn apply_deletion(
        &mut self,
        transform: impl FnMut(CellAddress) -> Option<CellAddress>,
    ) -> Result<TransformStats, AnchorModelError> {
        let mut candidate = self.clone();
        let stats = candidate.project_live(transform, ProjectionKind::Deletion)?;
        candidate.validate()?;
        *self = candidate;
        Ok(stats)
    }

    fn project_live(
        &mut self,
        mut transform: impl FnMut(CellAddress) -> Option<CellAddress>,
        kind: ProjectionKind,
    ) -> Result<TransformStats, AnchorModelError> {
        let before = self
            .live_by_address
            .iter()
            .map(|(address, anchor)| (*anchor, *address))
            .collect::<Vec<_>>();
        let mut projected = BTreeMap::new();
        let mut updates = Vec::with_capacity(before.len());
        let mut stats = TransformStats::default();
        for (anchor, old_address) in before {
            let transformed = normalize_projection(kind, old_address, transform(old_address))?;
            let Some(new_address) = transformed else {
                stats.deleted_anchors += 1;
                updates.push((anchor, None));
                continue;
            };
            if projected.insert(new_address, anchor).is_some() {
                return Err(AnchorModelError::AddressCollision(new_address));
            }
            stats.relocated_anchors += usize::from(new_address != old_address);
            updates.push((anchor, Some(new_address)));
        }
        for (anchor, address) in updates {
            match address {
                Some(address) => self.set_anchor_address(anchor, address)?,
                None => self.delete_anchor(anchor)?,
            }
        }
        self.live_by_address = projected;
        Ok(stats)
    }

    fn materialize(&mut self, address: CellAddress) -> Result<CellSlotAnchorId, AnchorModelError> {
        if let Some(anchor) = self.anchor_at(address) {
            return Ok(anchor);
        }
        let token =
            NonZeroU64::new(self.next_anchor_token).ok_or(AnchorModelError::IdentityExhausted)?;
        self.next_anchor_token = self
            .next_anchor_token
            .checked_add(1)
            .ok_or(AnchorModelError::IdentityExhausted)?;
        let anchor = CellSlotAnchorId(token);
        self.anchors.insert(
            anchor,
            AnchorRecord {
                state: AnchorState::Live(address),
                content: None,
            },
        );
        self.live_by_address.insert(address, anchor);
        Ok(anchor)
    }

    fn set_anchor_address(
        &mut self,
        anchor: CellSlotAnchorId,
        address: CellAddress,
    ) -> Result<(), AnchorModelError> {
        let record = self
            .anchors
            .get_mut(&anchor)
            .ok_or(AnchorModelError::InvariantViolation(
                "missing anchor record",
            ))?;
        record.state = AnchorState::Live(address);
        Ok(())
    }

    fn delete_anchor(&mut self, anchor: CellSlotAnchorId) -> Result<(), AnchorModelError> {
        self.detach_formula_owner(anchor)?;
        let record = self
            .anchors
            .get_mut(&anchor)
            .ok_or(AnchorModelError::InvariantViolation(
                "missing deleted anchor",
            ))?;
        record.state = AnchorState::Deleted;
        record.content = None;
        Ok(())
    }

    fn set_anchor_content(
        &mut self,
        owner: CellSlotAnchorId,
        content: Option<PrototypeContent>,
    ) -> Result<(), AnchorModelError> {
        self.detach_formula_owner(owner)?;
        let record = self
            .anchors
            .get_mut(&owner)
            .ok_or(AnchorModelError::InvariantViolation(
                "missing content owner",
            ))?;
        if record.state == AnchorState::Deleted {
            return Err(AnchorModelError::InvariantViolation(
                "deleted anchor cannot own content",
            ));
        }
        record.content = content;
        if let Some(PrototypeContent::Formula(formula)) = content {
            self.formula_owners.insert(owner);
            if let ReferenceBinding::Anchor(target) = formula.binding() {
                self.dependents_by_target
                    .entry(target)
                    .or_default()
                    .insert(owner);
            }
        }
        Ok(())
    }

    fn detach_formula_owner(&mut self, owner: CellSlotAnchorId) -> Result<(), AnchorModelError> {
        let old_content = self
            .anchors
            .get(&owner)
            .ok_or(AnchorModelError::InvariantViolation(
                "missing formula owner",
            ))?
            .content;
        let Some(PrototypeContent::Formula(formula)) = old_content else {
            return Ok(());
        };
        self.formula_owners.remove(&owner);
        if let ReferenceBinding::Anchor(target) = formula.binding() {
            let remove_target = if let Some(dependents) = self.dependents_by_target.get_mut(&target)
            {
                dependents.remove(&owner);
                dependents.is_empty()
            } else {
                false
            };
            if remove_target {
                self.dependents_by_target.remove(&target);
            }
        }
        Ok(())
    }

    fn resolve_binding(&self, binding: ReferenceBinding) -> ResolvedReference {
        match binding {
            ReferenceBinding::Anchor(anchor) => match self.anchor_state(anchor) {
                Some(AnchorState::Live(address)) => ResolvedReference::Cell(address),
                Some(AnchorState::Deleted) | None => ResolvedReference::Deleted,
            },
            ReferenceBinding::BrokenSheet => ResolvedReference::BrokenSheet,
            ReferenceBinding::InvalidRelative { .. } => ResolvedReference::InvalidRelative,
        }
    }

    fn incident_formula_owners(
        &self,
        moved: &BTreeSet<CellSlotAnchorId>,
    ) -> BTreeSet<CellSlotAnchorId> {
        let mut owners = moved
            .intersection(&self.formula_owners)
            .copied()
            .collect::<BTreeSet<_>>();
        for target in moved {
            if let Some(dependents) = self.dependents_by_target.get(target) {
                owners.extend(dependents);
            }
        }
        owners
    }

    fn reconcile_moved_sheet_edges(
        &mut self,
        affected_owners: &BTreeSet<CellSlotAnchorId>,
    ) -> Result<usize, AnchorModelError> {
        let mut transitioned = 0;
        for owner in affected_owners {
            let Some(AnchorState::Live(owner_address)) = self.anchor_state(*owner) else {
                continue;
            };
            let Some(PrototypeContent::Formula(mut formula)) = self
                .anchors
                .get(owner)
                .ok_or(AnchorModelError::InvariantViolation(
                    "missing affected owner",
                ))?
                .content
            else {
                continue;
            };
            let ReferenceBinding::Anchor(target) = formula.binding() else {
                continue;
            };
            let Some(AnchorState::Live(target_address)) = self.anchor_state(target) else {
                continue;
            };
            let replacement = match formula.effective_sheet() {
                EffectiveSheetReference::Current
                    if owner_address.sheet_id() != target_address.sheet_id() =>
                {
                    Some(EffectiveSheetReference::Explicit(target_address.sheet_id()))
                }
                EffectiveSheetReference::Explicit(sheet) if sheet != target_address.sheet_id() => {
                    Some(EffectiveSheetReference::Explicit(target_address.sheet_id()))
                }
                EffectiveSheetReference::Current | EffectiveSheetReference::Explicit(_) => None,
            };
            if let Some(replacement) = replacement {
                formula.set_effective_sheet(replacement);
                let record =
                    self.anchors
                        .get_mut(owner)
                        .ok_or(AnchorModelError::InvariantViolation(
                            "missing transitioned owner",
                        ))?;
                record.content = Some(PrototypeContent::Formula(formula));
                transitioned += 1;
            }
        }
        Ok(transitioned)
    }

    fn copy_content(
        &mut self,
        content: PrototypeContent,
        copy_plan: CopyContext<'_>,
    ) -> Result<(PrototypeContent, bool), AnchorModelError> {
        let PrototypeContent::Formula(formula) = content else {
            return Ok((content, false));
        };
        let encoding = match formula.binding() {
            ReferenceBinding::Anchor(target_anchor) => {
                let Some(AnchorState::Live(old_target)) =
                    copy_plan.before.anchor_state(target_anchor)
                else {
                    return Ok((PrototypeContent::Formula(formula), true));
                };
                encode_reference(formula.shape(), copy_plan.source_owner, old_target)?
            }
            ReferenceBinding::InvalidRelative { row, column } => (row, column),
            ReferenceBinding::BrokenSheet => {
                return Ok((PrototypeContent::Formula(formula), true));
            }
        };
        let sheet = match formula.effective_sheet() {
            EffectiveSheetReference::Current => copy_plan.target_owner.sheet_id(),
            EffectiveSheetReference::Explicit(sheet) => sheet,
        };
        let binding = match (
            resolve_encoded_axis(encoding.0, copy_plan.target_owner.coordinate().row()),
            resolve_encoded_axis(encoding.1, copy_plan.target_owner.coordinate().column()),
        ) {
            (Some(row), Some(column)) => {
                let copied_target = CellAddress::new(sheet, CellCoordinate::new(row, column));
                ReferenceBinding::Anchor(self.materialize(copied_target)?)
            }
            _ => ReferenceBinding::InvalidRelative {
                row: encoding.0,
                column: encoding.1,
            },
        };
        Ok((
            PrototypeContent::Formula(FormulaInstance::new(
                formula.shape(),
                binding,
                formula.effective_sheet(),
            )),
            true,
        ))
    }

    fn validate_placements(&self) -> Result<(), AnchorModelError> {
        for (anchor, record) in &self.anchors {
            self.validate_anchor_record(*anchor, *record)?;
        }
        for (address, anchor) in &self.live_by_address {
            if self.anchor_state(*anchor) != Some(AnchorState::Live(*address)) {
                return Err(AnchorModelError::InvariantViolation(
                    "address index disagrees with anchor record",
                ));
            }
        }
        Ok(())
    }

    fn validate_formula_indexes(&self) -> Result<(), AnchorModelError> {
        let mut expected_owners = BTreeSet::new();
        let mut expected_dependents =
            BTreeMap::<CellSlotAnchorId, BTreeSet<CellSlotAnchorId>>::new();
        for (owner, record) in &self.anchors {
            let Some(PrototypeContent::Formula(formula)) = record.content else {
                continue;
            };
            if record.state == AnchorState::Deleted {
                return Err(AnchorModelError::InvariantViolation(
                    "deleted formula owner remains indexed",
                ));
            }
            record_formula_indexes(
                &self.anchors,
                &mut expected_owners,
                &mut expected_dependents,
                *owner,
                formula,
            )?;
        }
        if expected_owners != self.formula_owners {
            return Err(AnchorModelError::InvariantViolation(
                "formula-owner index disagrees with content",
            ));
        }
        if expected_dependents != self.dependents_by_target {
            return Err(AnchorModelError::InvariantViolation(
                "dependent index disagrees with bindings",
            ));
        }
        Ok(())
    }

    fn validate_anchor_record(
        &self,
        anchor: CellSlotAnchorId,
        record: AnchorRecord,
    ) -> Result<(), AnchorModelError> {
        match record.state {
            AnchorState::Live(address) if self.anchor_at(address) != Some(anchor) => Err(
                AnchorModelError::InvariantViolation("live anchor missing from address index"),
            ),
            AnchorState::Deleted if record.content.is_some() => Err(
                AnchorModelError::InvariantViolation("deleted anchor retains content"),
            ),
            AnchorState::Live(_) | AnchorState::Deleted => Ok(()),
        }
    }
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
enum ProjectionKind {
    Insertion,
    Deletion,
}

#[derive(Clone, Copy)]
struct CopyContext<'a> {
    before: &'a AnchorModel,
    source_owner: CellAddress,
    target_owner: CellAddress,
}

fn normalize_projection(
    kind: ProjectionKind,
    old_address: CellAddress,
    transformed: Option<CellAddress>,
) -> Result<Option<CellAddress>, AnchorModelError> {
    if transformed.is_none() && kind == ProjectionKind::Insertion {
        Err(AnchorModelError::CoordinateOverflow(old_address))
    } else {
        Ok(transformed)
    }
}

fn record_formula_indexes(
    anchors: &BTreeMap<CellSlotAnchorId, AnchorRecord>,
    expected_owners: &mut BTreeSet<CellSlotAnchorId>,
    expected_dependents: &mut BTreeMap<CellSlotAnchorId, BTreeSet<CellSlotAnchorId>>,
    owner: CellSlotAnchorId,
    formula: FormulaInstance,
) -> Result<(), AnchorModelError> {
    expected_owners.insert(owner);
    let ReferenceBinding::Anchor(target) = formula.binding() else {
        return Ok(());
    };
    if !anchors.contains_key(&target) {
        return Err(AnchorModelError::InvariantViolation(
            "formula binding targets an unknown anchor",
        ));
    }
    expected_dependents.entry(target).or_default().insert(owner);
    Ok(())
}

fn validate_entry_sheet(
    owner: CellAddress,
    target: CellAddress,
    shape: FormulaShape,
) -> Result<(), AnchorModelError> {
    let matches = match shape.reference().sheet() {
        SheetIntent::Current => owner.sheet_id() == target.sheet_id(),
        SheetIntent::Explicit(sheet) => sheet == target.sheet_id(),
    };
    if matches {
        Ok(())
    } else {
        Err(AnchorModelError::SheetIntentMismatch)
    }
}

fn snapshot_copy_payload(
    before: &AnchorModel,
    copying: RangeCopy,
) -> Vec<(CellAddress, CellAddress, Option<PrototypeContent>)> {
    let source = copying.source();
    let mut payload = Vec::new();
    for row in source.start().row()..source.end_exclusive().row() {
        for column in source.start().column()..source.end_exclusive().column() {
            let source_address =
                CellAddress::new(source.sheet_id(), CellCoordinate::new(row, column));
            payload.push((
                source_address,
                copying.transform_source_address(source_address),
                before.content_at(source_address),
            ));
        }
    }
    payload
}

fn encode_reference(
    shape: FormulaShape,
    owner: CellAddress,
    target: CellAddress,
) -> Result<(EncodedAxis, EncodedAxis), AnchorModelError> {
    let descriptor = shape.reference();
    Ok((
        encode_axis(
            descriptor.row(),
            owner.coordinate().row(),
            target.coordinate().row(),
        )?,
        encode_axis(
            descriptor.column(),
            owner.coordinate().column(),
            target.coordinate().column(),
        )?,
    ))
}

fn encode_axis(mode: AxisMode, owner: u32, target: u32) -> Result<EncodedAxis, AnchorModelError> {
    if mode == AxisMode::Absolute {
        return Ok(EncodedAxis::Absolute(target));
    }
    let offset = i64::from(target) - i64::from(owner);
    i32::try_from(offset)
        .map(EncodedAxis::Relative)
        .map_err(|_| AnchorModelError::RelativeReferenceOverflow)
}

fn resolve_encoded_axis(axis: EncodedAxis, owner: u32) -> Option<u32> {
    match axis {
        EncodedAxis::Absolute(coordinate) => Some(coordinate),
        EncodedAxis::Relative(offset) => {
            let coordinate = i64::from(owner) + i64::from(offset);
            u32::try_from(coordinate).ok()
        }
    }
}

fn render_coordinate(coordinate: CellCoordinate, row: AxisMode, column: AxisMode) -> String {
    let mut rendered = String::new();
    if column == AxisMode::Absolute {
        rendered.push('$');
    }
    rendered.push_str(&column_name(coordinate.column()));
    if row == AxisMode::Absolute {
        rendered.push('$');
    }
    rendered.push_str(&(u64::from(coordinate.row()) + 1).to_string());
    rendered
}

fn column_name(column: u32) -> String {
    let mut ordinal = u64::from(column) + 1;
    let mut reversed = Vec::new();
    while ordinal > 0 {
        let remainder = u8::try_from((ordinal - 1) % 26).unwrap_or_default();
        reversed.push(char::from(b'A' + remainder));
        ordinal = (ordinal - 1) / 26;
    }
    reversed.into_iter().rev().collect()
}
