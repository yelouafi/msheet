//! Incumbent-first projection of array anchors into immutable spill footprints.

use std::collections::{BTreeMap, BTreeSet};

use msheet_next_semantics::{
    ArrayValue, CalculatedValue, CellAddress, CellCoordinate, CellsDownInsertion,
    CellsLeftDeletion, CellsRightInsertion, CellsUpDeletion, ColumnDeletion, ColumnInsertion,
    RangeCopy, RangeMove, RowDeletion, RowInsertion, ScalarValue, SheetId, SpreadsheetError,
};

use crate::CanonicalWorkbook;

/// Derived rectangular footprint owned by one calculated array anchor.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct SpillFootprint {
    anchor: CellAddress,
    rows: u32,
    columns: u32,
}

impl SpillFootprint {
    fn for_array(anchor: CellAddress, value: &ArrayValue) -> Option<Self> {
        let rows = u32::try_from(value.rows()).ok()?;
        let columns = u32::try_from(value.columns()).ok()?;
        let last_row_offset = rows.checked_sub(1)?;
        let last_column_offset = columns.checked_sub(1)?;
        anchor.coordinate().row().checked_add(last_row_offset)?;
        anchor
            .coordinate()
            .column()
            .checked_add(last_column_offset)?;
        Some(Self {
            anchor,
            rows,
            columns,
        })
    }

    /// Returns the formula cell that owns this derived footprint.
    #[must_use]
    pub const fn anchor(self) -> CellAddress {
        self.anchor
    }

    /// Returns the footprint height in cells.
    #[must_use]
    pub const fn rows(self) -> u32 {
        self.rows
    }

    /// Returns the footprint width in cells.
    #[must_use]
    pub const fn columns(self) -> u32 {
        self.columns
    }

    /// Returns whether an address belongs to this exact derived footprint.
    #[must_use]
    pub fn contains(self, address: CellAddress) -> bool {
        if address.sheet_id() != self.anchor.sheet_id() {
            return false;
        }
        let coordinate = address.coordinate();
        let anchor = self.anchor.coordinate();
        let Some(row_offset) = coordinate.row().checked_sub(anchor.row()) else {
            return false;
        };
        let Some(column_offset) = coordinate.column().checked_sub(anchor.column()) else {
            return false;
        };
        row_offset < self.rows && column_offset < self.columns
    }

    fn addresses(self) -> impl Iterator<Item = CellAddress> {
        let sheet_id = self.anchor.sheet_id();
        let start = self.anchor.coordinate();
        (0..self.rows).flat_map(move |row_offset| {
            (0..self.columns).map(move |column_offset| {
                CellAddress::new(
                    sheet_id,
                    CellCoordinate::new(start.row() + row_offset, start.column() + column_offset),
                )
            })
        })
    }
}

pub(crate) struct ProjectedCalculation {
    pub(crate) anchors: BTreeMap<CellAddress, CalculatedValue>,
    pub(crate) visible: BTreeMap<CellAddress, ScalarValue>,
    pub(crate) footprints: BTreeMap<CellAddress, SpillFootprint>,
    pub(crate) owners: BTreeMap<CellAddress, CellAddress>,
    pub(crate) claim_order: Vec<CellAddress>,
}

struct PlannedArray {
    value: ArrayValue,
    footprint: SpillFootprint,
    canonical_blocked: bool,
}

pub(crate) fn project_calculated_values(
    canonical: &CanonicalWorkbook,
    calculated: BTreeMap<CellAddress, CalculatedValue>,
    claims: &SpillClaims,
) -> ProjectedCalculation {
    let mut projection = ProjectedCalculation {
        anchors: BTreeMap::new(),
        visible: BTreeMap::new(),
        footprints: BTreeMap::new(),
        owners: BTreeMap::new(),
        claim_order: Vec::new(),
    };
    let mut planned = BTreeMap::<CellAddress, PlannedArray>::new();

    for (anchor, value) in calculated {
        match value {
            CalculatedValue::Scalar(value) => insert_scalar(&mut projection, anchor, value),
            CalculatedValue::Array(value) => {
                let footprint = SpillFootprint::for_array(anchor, &value);
                if let Some(footprint) = footprint {
                    planned.insert(
                        anchor,
                        PlannedArray {
                            value,
                            footprint,
                            canonical_blocked: canonical_blocks(canonical, footprint),
                        },
                    );
                } else {
                    insert_spill_error(&mut projection, anchor);
                }
            }
        }
    }

    let mut occupied = BTreeSet::new();
    let mut projection_order = claims
        .priority()
        .iter()
        .copied()
        .filter(|anchor| planned.contains_key(anchor))
        .collect::<Vec<_>>();
    let prioritized = projection_order.iter().copied().collect::<BTreeSet<_>>();
    projection_order.extend(
        planned
            .keys()
            .copied()
            .filter(|anchor| !prioritized.contains(anchor)),
    );

    for anchor in projection_order {
        let Some(plan) = planned.remove(&anchor) else {
            continue;
        };
        let overlaps_incumbent = plan
            .footprint
            .addresses()
            .any(|address| occupied.contains(&address));
        if plan.canonical_blocked || overlaps_incumbent {
            insert_spill_error(&mut projection, anchor);
        } else {
            occupied.extend(plan.footprint.addresses());
            insert_array(&mut projection, anchor, plan);
        }
    }
    projection
}

fn canonical_blocks(canonical: &CanonicalWorkbook, footprint: SpillFootprint) -> bool {
    footprint
        .addresses()
        .any(|address| address != footprint.anchor() && canonical.cell(address).is_some())
}

fn insert_scalar(projection: &mut ProjectedCalculation, anchor: CellAddress, value: ScalarValue) {
    projection.visible.insert(anchor, value.clone());
    projection
        .anchors
        .insert(anchor, CalculatedValue::Scalar(value));
}

fn insert_spill_error(projection: &mut ProjectedCalculation, anchor: CellAddress) {
    insert_scalar(
        projection,
        anchor,
        ScalarValue::Error(SpreadsheetError::Spill),
    );
}

fn insert_array(projection: &mut ProjectedCalculation, anchor: CellAddress, plan: PlannedArray) {
    for (address, value) in plan.footprint.addresses().zip(plan.value.elements()) {
        projection.visible.insert(address, value.clone());
        projection.owners.insert(address, anchor);
    }
    projection.footprints.insert(anchor, plan.footprint);
    projection.claim_order.push(anchor);
    projection
        .anchors
        .insert(anchor, CalculatedValue::Array(plan.value));
}

#[derive(Clone, Debug, Default)]
/// Candidate-time spill precedence plus the previous footprint ownership needed
/// to interpret commands that target derived children.
pub(crate) struct SpillClaims {
    priority: Vec<CellAddress>,
    children: BTreeMap<CellAddress, CellAddress>,
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(crate) enum SpillRowInsertionError {
    AddressOverflow(CellAddress),
    SplitFootprint(CellAddress),
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(crate) enum SpillCellsDownInsertionError {
    AddressOverflow(CellAddress),
    SplitFootprint(CellAddress),
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(crate) enum SpillCellsRightInsertionError {
    AddressOverflow(CellAddress),
    SplitFootprint(CellAddress),
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(crate) enum SpillCellsUpDeletionError {
    SplitFootprint(CellAddress),
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(crate) enum SpillCellsLeftDeletionError {
    SplitFootprint(CellAddress),
}

#[derive(Clone, Copy)]
enum RangeMoveClaimDisposition {
    Stay,
    Move,
    Drop,
}

fn translate_claim_address(
    address: CellAddress,
    old_anchor: CellAddress,
    new_anchor: CellAddress,
) -> Option<CellAddress> {
    let row_offset = address
        .coordinate()
        .row()
        .checked_sub(old_anchor.coordinate().row())?;
    let column_offset = address
        .coordinate()
        .column()
        .checked_sub(old_anchor.coordinate().column())?;
    Some(CellAddress::new(
        new_anchor.sheet_id(),
        CellCoordinate::new(
            new_anchor.coordinate().row().checked_add(row_offset)?,
            new_anchor
                .coordinate()
                .column()
                .checked_add(column_offset)?,
        ),
    ))
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(crate) enum SpillColumnInsertionError {
    AddressOverflow(CellAddress),
    SplitFootprint(CellAddress),
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(crate) enum SpillColumnDeletionError {
    SplitFootprint(CellAddress),
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(crate) enum SpillRowDeletionError {
    SplitFootprint(CellAddress),
}

impl SpillClaims {
    pub(crate) fn from_projection(
        priority: Vec<CellAddress>,
        owners: &BTreeMap<CellAddress, CellAddress>,
    ) -> Self {
        let children = owners
            .iter()
            .filter(|(address, anchor)| address != anchor)
            .map(|(address, anchor)| (*address, *anchor))
            .collect();
        Self { priority, children }
    }

    pub(crate) fn child_owner(&self, address: CellAddress) -> Option<CellAddress> {
        self.children.get(&address).copied()
    }

    pub(crate) fn priority(&self) -> &[CellAddress] {
        &self.priority
    }

    pub(crate) fn invalidate_anchor(&mut self, anchor: CellAddress) {
        self.priority.retain(|candidate| *candidate != anchor);
        self.children.retain(|_, owner| *owner != anchor);
    }

    pub(crate) fn note_formula_write(&mut self, address: CellAddress) {
        if let Some(anchor) = self.child_owner(address) {
            self.invalidate_anchor(anchor);
        }
        self.invalidate_anchor(address);
        self.priority.push(address);
    }

    pub(crate) fn note_literal_write(&mut self, address: CellAddress) {
        if let Some(anchor) = self.child_owner(address) {
            self.invalidate_anchor(anchor);
        }
        self.invalidate_anchor(address);
    }

    pub(crate) fn note_clear(&mut self, address: CellAddress) {
        if self.child_owner(address).is_none() {
            self.invalidate_anchor(address);
        }
    }

    pub(crate) fn remove_sheet(&mut self, sheet_id: SheetId) {
        self.priority
            .retain(|address| address.sheet_id() != sheet_id);
        self.children.retain(|address, anchor| {
            address.sheet_id() != sheet_id && anchor.sheet_id() != sheet_id
        });
    }

    pub(crate) fn insert_rows(
        &self,
        insertion: RowInsertion,
    ) -> Result<Self, SpillRowInsertionError> {
        for (child, anchor) in &self.children {
            if anchor.sheet_id() == insertion.sheet_id()
                && anchor.coordinate().row() < insertion.start_row()
                && child.coordinate().row() >= insertion.start_row()
            {
                return Err(SpillRowInsertionError::SplitFootprint(*anchor));
            }
        }
        let priority = self
            .priority
            .iter()
            .copied()
            .map(|address| {
                if address.sheet_id() != insertion.sheet_id() {
                    return Ok(address);
                }
                insertion
                    .transform_address(address)
                    .ok_or(SpillRowInsertionError::AddressOverflow(address))
            })
            .collect::<Result<Vec<_>, _>>()?;
        let children = self
            .children
            .iter()
            .map(|(child, anchor)| {
                if anchor.sheet_id() != insertion.sheet_id() {
                    return Ok((*child, *anchor));
                }
                let transformed_child = insertion
                    .transform_address(*child)
                    .ok_or(SpillRowInsertionError::AddressOverflow(*child))?;
                let transformed_anchor = insertion
                    .transform_address(*anchor)
                    .ok_or(SpillRowInsertionError::AddressOverflow(*anchor))?;
                Ok((transformed_child, transformed_anchor))
            })
            .collect::<Result<BTreeMap<_, _>, _>>()?;
        Ok(Self { priority, children })
    }

    pub(crate) fn insert_cells_down(
        &self,
        insertion: CellsDownInsertion,
    ) -> Result<Self, SpillCellsDownInsertionError> {
        for (child, anchor) in &self.children {
            if anchor.sheet_id() != insertion.sheet_id() {
                continue;
            }
            let transformed_anchor = insertion
                .transform_address(*anchor)
                .ok_or(SpillCellsDownInsertionError::AddressOverflow(*anchor))?;
            let transformed_child = insertion
                .transform_address(*child)
                .ok_or(SpillCellsDownInsertionError::AddressOverflow(*child))?;
            if (transformed_anchor != *anchor) != (transformed_child != *child) {
                return Err(SpillCellsDownInsertionError::SplitFootprint(*anchor));
            }
        }
        let priority = self
            .priority
            .iter()
            .copied()
            .map(|address| {
                if address.sheet_id() != insertion.sheet_id() {
                    return Ok(address);
                }
                insertion
                    .transform_address(address)
                    .ok_or(SpillCellsDownInsertionError::AddressOverflow(address))
            })
            .collect::<Result<Vec<_>, _>>()?;
        let children = self
            .children
            .iter()
            .map(|(child, anchor)| {
                if anchor.sheet_id() != insertion.sheet_id() {
                    return Ok((*child, *anchor));
                }
                let transformed_child = insertion
                    .transform_address(*child)
                    .ok_or(SpillCellsDownInsertionError::AddressOverflow(*child))?;
                let transformed_anchor = insertion
                    .transform_address(*anchor)
                    .ok_or(SpillCellsDownInsertionError::AddressOverflow(*anchor))?;
                Ok((transformed_child, transformed_anchor))
            })
            .collect::<Result<BTreeMap<_, _>, _>>()?;
        Ok(Self { priority, children })
    }

    pub(crate) fn insert_cells_right(
        &self,
        insertion: CellsRightInsertion,
    ) -> Result<Self, SpillCellsRightInsertionError> {
        for (child, anchor) in &self.children {
            if anchor.sheet_id() != insertion.sheet_id() {
                continue;
            }
            let transformed_anchor = insertion
                .transform_address(*anchor)
                .ok_or(SpillCellsRightInsertionError::AddressOverflow(*anchor))?;
            let transformed_child = insertion
                .transform_address(*child)
                .ok_or(SpillCellsRightInsertionError::AddressOverflow(*child))?;
            if (transformed_anchor != *anchor) != (transformed_child != *child) {
                return Err(SpillCellsRightInsertionError::SplitFootprint(*anchor));
            }
        }
        let priority = self
            .priority
            .iter()
            .copied()
            .map(|address| {
                if address.sheet_id() != insertion.sheet_id() {
                    return Ok(address);
                }
                insertion
                    .transform_address(address)
                    .ok_or(SpillCellsRightInsertionError::AddressOverflow(address))
            })
            .collect::<Result<Vec<_>, _>>()?;
        let children = self
            .children
            .iter()
            .map(|(child, anchor)| {
                if anchor.sheet_id() != insertion.sheet_id() {
                    return Ok((*child, *anchor));
                }
                let transformed_child = insertion
                    .transform_address(*child)
                    .ok_or(SpillCellsRightInsertionError::AddressOverflow(*child))?;
                let transformed_anchor = insertion
                    .transform_address(*anchor)
                    .ok_or(SpillCellsRightInsertionError::AddressOverflow(*anchor))?;
                Ok((transformed_child, transformed_anchor))
            })
            .collect::<Result<BTreeMap<_, _>, _>>()?;
        Ok(Self { priority, children })
    }

    pub(crate) fn delete_cells_up(
        &self,
        deletion: CellsUpDeletion,
    ) -> Result<Self, SpillCellsUpDeletionError> {
        for (child, anchor) in &self.children {
            if anchor.sheet_id() != deletion.sheet_id() {
                continue;
            }
            let Some(transformed_anchor) = deletion.transform_address(*anchor) else {
                continue;
            };
            let Some(transformed_child) = deletion.transform_address(*child) else {
                return Err(SpillCellsUpDeletionError::SplitFootprint(*anchor));
            };
            if (transformed_anchor != *anchor) != (transformed_child != *child) {
                return Err(SpillCellsUpDeletionError::SplitFootprint(*anchor));
            }
        }
        let priority = self
            .priority
            .iter()
            .filter_map(|address| {
                if address.sheet_id() == deletion.sheet_id() {
                    deletion.transform_address(*address)
                } else {
                    Some(*address)
                }
            })
            .collect();
        let children = self
            .children
            .iter()
            .filter_map(|(child, anchor)| {
                if anchor.sheet_id() != deletion.sheet_id() {
                    return Some((*child, *anchor));
                }
                let transformed_anchor = deletion.transform_address(*anchor)?;
                let transformed_child = deletion.transform_address(*child)?;
                Some((transformed_child, transformed_anchor))
            })
            .collect();
        Ok(Self { priority, children })
    }

    pub(crate) fn delete_cells_left(
        &self,
        deletion: CellsLeftDeletion,
    ) -> Result<Self, SpillCellsLeftDeletionError> {
        for (child, anchor) in &self.children {
            if anchor.sheet_id() != deletion.sheet_id() {
                continue;
            }
            let Some(transformed_anchor) = deletion.transform_address(*anchor) else {
                continue;
            };
            let Some(transformed_child) = deletion.transform_address(*child) else {
                return Err(SpillCellsLeftDeletionError::SplitFootprint(*anchor));
            };
            if (transformed_anchor != *anchor) != (transformed_child != *child) {
                return Err(SpillCellsLeftDeletionError::SplitFootprint(*anchor));
            }
        }
        let priority = self
            .priority
            .iter()
            .filter_map(|address| {
                if address.sheet_id() == deletion.sheet_id() {
                    deletion.transform_address(*address)
                } else {
                    Some(*address)
                }
            })
            .collect();
        let children = self
            .children
            .iter()
            .filter_map(|(child, anchor)| {
                if anchor.sheet_id() != deletion.sheet_id() {
                    return Some((*child, *anchor));
                }
                let transformed_anchor = deletion.transform_address(*anchor)?;
                let transformed_child = deletion.transform_address(*child)?;
                Some((transformed_child, transformed_anchor))
            })
            .collect();
        Ok(Self { priority, children })
    }

    pub(crate) fn move_range(
        &self,
        movement: RangeMove,
        moved_canonical_targets: &BTreeSet<CellAddress>,
    ) -> Self {
        if movement.is_identity() {
            return self.clone();
        }
        let mut dispositions = BTreeMap::new();
        for anchor in &self.priority {
            let disposition =
                self.range_move_disposition(*anchor, movement, moved_canonical_targets);
            dispositions.insert(*anchor, disposition);
        }
        let priority = self
            .priority
            .iter()
            .filter_map(|anchor| match dispositions.get(anchor) {
                Some(RangeMoveClaimDisposition::Move) => Some(movement.transform_address(*anchor)),
                Some(RangeMoveClaimDisposition::Drop) => None,
                Some(RangeMoveClaimDisposition::Stay) | None => Some(*anchor),
            })
            .collect();
        let priority_rank = self
            .priority
            .iter()
            .enumerate()
            .map(|(rank, anchor)| (*anchor, rank))
            .collect::<BTreeMap<_, _>>();
        // A moved footprint may overlap a stationary retained footprint before
        // the batch's single rebuild. The child index has one owner, so retain
        // the first owner in claim priority instead of address iteration order.
        let mut transformed_children = self
            .children
            .iter()
            .filter_map(|(child, anchor)| {
                let rank = *priority_rank.get(anchor)?;
                match dispositions.get(anchor) {
                    Some(RangeMoveClaimDisposition::Move) => {
                        let transformed_anchor = movement.transform_address(*anchor);
                        translate_claim_address(*child, *anchor, transformed_anchor)
                            .map(|child| (child, transformed_anchor, rank))
                    }
                    Some(RangeMoveClaimDisposition::Drop) => None,
                    Some(RangeMoveClaimDisposition::Stay) | None => Some((*child, *anchor, rank)),
                }
            })
            .collect::<Vec<_>>();
        transformed_children.sort_by_key(|(child, _, rank)| (*child, *rank));
        transformed_children.dedup_by_key(|(child, _, _)| *child);
        let children = transformed_children
            .into_iter()
            .map(|(child, owner, _)| (child, owner))
            .collect();
        Self { priority, children }
    }

    pub(crate) fn copy_range(
        &self,
        copying: RangeCopy,
        copied_canonical_targets: &BTreeSet<CellAddress>,
        copied_formula_targets: &BTreeSet<CellAddress>,
    ) -> Self {
        if copying.is_identity() {
            return self.clone();
        }
        let dropped_anchors = self
            .priority
            .iter()
            .copied()
            .filter(|anchor| {
                copying.target().contains(*anchor)
                    || self.children.iter().any(|(child, owner)| {
                        owner == anchor && copied_canonical_targets.contains(child)
                    })
            })
            .collect::<BTreeSet<_>>();
        let mut copied = Self {
            priority: self
                .priority
                .iter()
                .copied()
                .filter(|anchor| !dropped_anchors.contains(anchor))
                .collect(),
            children: self
                .children
                .iter()
                .filter(|(_, owner)| !dropped_anchors.contains(owner))
                .map(|(child, owner)| (*child, *owner))
                .collect(),
        };
        for target in copied_formula_targets {
            copied.invalidate_anchor(*target);
            copied.priority.push(*target);
        }
        copied
    }

    fn range_move_disposition(
        &self,
        anchor: CellAddress,
        movement: RangeMove,
        moved_canonical_targets: &BTreeSet<CellAddress>,
    ) -> RangeMoveClaimDisposition {
        if movement.source().contains(anchor) {
            return RangeMoveClaimDisposition::Move;
        }
        if movement.target().contains(anchor)
            || self
                .children
                .iter()
                .any(|(child, owner)| *owner == anchor && moved_canonical_targets.contains(child))
        {
            return RangeMoveClaimDisposition::Drop;
        }
        RangeMoveClaimDisposition::Stay
    }

    pub(crate) fn insert_columns(
        &self,
        insertion: ColumnInsertion,
    ) -> Result<Self, SpillColumnInsertionError> {
        for (child, anchor) in &self.children {
            if anchor.sheet_id() == insertion.sheet_id()
                && anchor.coordinate().column() < insertion.start_column()
                && child.coordinate().column() >= insertion.start_column()
            {
                return Err(SpillColumnInsertionError::SplitFootprint(*anchor));
            }
        }
        let priority = self
            .priority
            .iter()
            .copied()
            .map(|address| {
                if address.sheet_id() != insertion.sheet_id() {
                    return Ok(address);
                }
                insertion
                    .transform_address(address)
                    .ok_or(SpillColumnInsertionError::AddressOverflow(address))
            })
            .collect::<Result<Vec<_>, _>>()?;
        let children = self
            .children
            .iter()
            .map(|(child, anchor)| {
                if anchor.sheet_id() != insertion.sheet_id() {
                    return Ok((*child, *anchor));
                }
                let transformed_child = insertion
                    .transform_address(*child)
                    .ok_or(SpillColumnInsertionError::AddressOverflow(*child))?;
                let transformed_anchor = insertion
                    .transform_address(*anchor)
                    .ok_or(SpillColumnInsertionError::AddressOverflow(*anchor))?;
                Ok((transformed_child, transformed_anchor))
            })
            .collect::<Result<BTreeMap<_, _>, _>>()?;
        Ok(Self { priority, children })
    }

    pub(crate) fn delete_columns(
        &self,
        deletion: ColumnDeletion,
    ) -> Result<Self, SpillColumnDeletionError> {
        for (child, anchor) in &self.children {
            if anchor.sheet_id() != deletion.sheet_id() {
                continue;
            }
            if deletion.transform_address(*anchor).is_some()
                && deletion.transform_address(*child).is_none()
            {
                return Err(SpillColumnDeletionError::SplitFootprint(*anchor));
            }
        }
        let priority = self
            .priority
            .iter()
            .filter_map(|address| {
                if address.sheet_id() == deletion.sheet_id() {
                    deletion.transform_address(*address)
                } else {
                    Some(*address)
                }
            })
            .collect();
        let children = self
            .children
            .iter()
            .filter_map(|(child, anchor)| {
                if anchor.sheet_id() != deletion.sheet_id() {
                    return Some((*child, *anchor));
                }
                let transformed_anchor = deletion.transform_address(*anchor)?;
                let transformed_child = deletion.transform_address(*child)?;
                Some((transformed_child, transformed_anchor))
            })
            .collect();
        Ok(Self { priority, children })
    }

    pub(crate) fn delete_rows(&self, deletion: RowDeletion) -> Result<Self, SpillRowDeletionError> {
        for (child, anchor) in &self.children {
            if anchor.sheet_id() != deletion.sheet_id() {
                continue;
            }
            if deletion.transform_address(*anchor).is_some()
                && deletion.transform_address(*child).is_none()
            {
                return Err(SpillRowDeletionError::SplitFootprint(*anchor));
            }
        }
        let priority = self
            .priority
            .iter()
            .filter_map(|address| {
                if address.sheet_id() == deletion.sheet_id() {
                    deletion.transform_address(*address)
                } else {
                    Some(*address)
                }
            })
            .collect();
        let children = self
            .children
            .iter()
            .filter_map(|(child, anchor)| {
                if anchor.sheet_id() != deletion.sheet_id() {
                    return Some((*child, *anchor));
                }
                let transformed_anchor = deletion.transform_address(*anchor)?;
                let transformed_child = deletion.transform_address(*child)?;
                Some((transformed_child, transformed_anchor))
            })
            .collect();
        Ok(Self { priority, children })
    }
}

#[cfg(test)]
mod tests {
    use std::collections::{BTreeMap, BTreeSet};
    use std::error::Error;
    use std::num::NonZeroU32;

    use msheet_next_formula::{
        FormulaIrVersion, FormulaNode, FormulaNodeId, FormulaNodeKind, ParsedFormula,
    };
    use msheet_next_semantics::{
        ArrayValue, CalculatedValue, CellAddress, CellCoordinate, CellRange, CellsDownInsertion,
        CellsLeftDeletion, CellsRightInsertion, CellsUpDeletion, ColumnDeletion, ColumnInsertion,
        DateOrder, DateSystem, LocaleId, RangeCopy, RangeMove, RowDeletion, RowInsertion,
        ScalarValue, SemanticContractVersion, SheetId, SpreadsheetError, WorkbookSemanticSettings,
    };

    use super::{
        SpillCellsDownInsertionError, SpillCellsLeftDeletionError, SpillCellsRightInsertionError,
        SpillCellsUpDeletionError, SpillClaims, SpillColumnDeletionError,
        SpillColumnInsertionError, SpillRowDeletionError, SpillRowInsertionError,
        project_calculated_values,
    };
    use crate::formula::prepare_formula;
    use crate::{CanonicalWorkbook, SheetName, Worksheet};

    fn workbook() -> Result<CanonicalWorkbook, Box<dyn Error>> {
        let settings = WorkbookSemanticSettings::new(
            SemanticContractVersion::MsheetFormulaV1,
            DateSystem::Excel1900,
            LocaleId::new("en-US")?,
            DateOrder::MonthDayYear,
        );
        Ok(CanonicalWorkbook::new(
            settings,
            Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
        ))
    }

    fn address(row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
        address_on(1, row, column)
    }

    fn address_on(sheet: u128, row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
        Ok(CellAddress::new(
            SheetId::new(sheet)?,
            CellCoordinate::new(row, column),
        ))
    }

    fn array(rows: usize, columns: usize) -> Result<ArrayValue, Box<dyn Error>> {
        let elements = (0..rows * columns)
            .map(|index| ScalarValue::Text(index.to_string()))
            .collect();
        Ok(ArrayValue::new(rows, columns, elements)?)
    }

    fn range(
        sheet: u128,
        start_row: u32,
        start_column: u32,
        end_row: u32,
        end_column: u32,
    ) -> Result<CellRange, Box<dyn Error>> {
        Ok(CellRange::new(
            SheetId::new(sheet)?,
            CellCoordinate::new(start_row, start_column),
            CellCoordinate::new(end_row, end_column),
        )?)
    }

    fn set_formula(
        canonical: &mut CanonicalWorkbook,
        address: CellAddress,
    ) -> Result<(), Box<dyn Error>> {
        let formula = ParsedFormula::new(
            FormulaIrVersion::V1,
            SemanticContractVersion::MsheetFormulaV1,
            FormulaNode::new(
                FormulaNodeId::new(0),
                FormulaNodeKind::Scalar(ScalarValue::Blank),
            ),
        )?;
        let content = prepare_formula(&formula, address, canonical)?;
        canonical
            .sheet_mut(address.sheet_id())
            .ok_or("fixture sheet exists")?
            .set_content(address.coordinate(), content);
        Ok(())
    }

    #[test]
    fn row_insertion_shifts_complete_claims_and_rejects_split_footprints()
    -> Result<(), Box<dyn Error>> {
        let canonical = workbook()?;
        let anchor = address(2, 0)?;
        let mut calculated = BTreeMap::new();
        calculated.insert(anchor, CalculatedValue::Array(array(3, 1)?));
        let projection = project_calculated_values(&canonical, calculated, &SpillClaims::default());
        let claims = SpillClaims::from_projection(projection.claim_order, &projection.owners);

        let split = RowInsertion::new(SheetId::new(1)?, 3, NonZeroU32::MIN);
        assert_eq!(
            claims.insert_rows(split).err(),
            Some(SpillRowInsertionError::SplitFootprint(anchor))
        );

        let before = RowInsertion::new(SheetId::new(1)?, 2, NonZeroU32::MIN);
        let shifted = match claims.insert_rows(before) {
            Ok(shifted) => shifted,
            Err(error) => return Err(format!("claim transformation failed: {error:?}").into()),
        };
        let shifted_anchor = address(3, 0)?;
        assert_eq!(shifted.priority(), &[shifted_anchor]);
        assert_eq!(shifted.child_owner(address(4, 0)?), Some(shifted_anchor));
        assert_eq!(shifted.child_owner(address(5, 0)?), Some(shifted_anchor));
        Ok(())
    }

    #[test]
    fn cells_down_insertion_moves_only_complete_claims_and_rejects_lane_tears()
    -> Result<(), Box<dyn Error>> {
        let canonical = workbook()?;
        let anchor = address(2, 2)?;
        let mut calculated = BTreeMap::new();
        calculated.insert(anchor, CalculatedValue::Array(array(3, 3)?));
        let projection = project_calculated_values(&canonical, calculated, &SpillClaims::default());
        let claims = SpillClaims::from_projection(projection.claim_order, &projection.owners);

        let row_split = CellsDownInsertion::new(
            SheetId::new(1)?,
            3,
            NonZeroU32::MIN,
            2,
            NonZeroU32::new(3).ok_or("fixture width is non-zero")?,
        );
        assert_eq!(
            claims.insert_cells_down(row_split).err(),
            Some(SpillCellsDownInsertionError::SplitFootprint(anchor))
        );

        let column_split =
            CellsDownInsertion::new(SheetId::new(1)?, 2, NonZeroU32::MIN, 3, NonZeroU32::MIN);
        assert_eq!(
            claims.insert_cells_down(column_split).err(),
            Some(SpillCellsDownInsertionError::SplitFootprint(anchor))
        );

        let complete = CellsDownInsertion::new(
            SheetId::new(1)?,
            2,
            NonZeroU32::MIN,
            2,
            NonZeroU32::new(3).ok_or("fixture width is non-zero")?,
        );
        let shifted = claims
            .insert_cells_down(complete)
            .map_err(|error| format!("claim transformation failed: {error:?}"))?;
        let shifted_anchor = address(3, 2)?;
        assert_eq!(shifted.priority(), &[shifted_anchor]);
        assert_eq!(shifted.child_owner(address(5, 4)?), Some(shifted_anchor));
        Ok(())
    }

    #[test]
    fn cells_right_insertion_moves_only_complete_claims_and_rejects_lane_tears()
    -> Result<(), Box<dyn Error>> {
        let canonical = workbook()?;
        let anchor = address(2, 2)?;
        let mut calculated = BTreeMap::new();
        calculated.insert(anchor, CalculatedValue::Array(array(3, 3)?));
        let projection = project_calculated_values(&canonical, calculated, &SpillClaims::default());
        let claims = SpillClaims::from_projection(projection.claim_order, &projection.owners);

        let row_split =
            CellsRightInsertion::new(SheetId::new(1)?, 3, NonZeroU32::MIN, 2, NonZeroU32::MIN);
        assert_eq!(
            claims.insert_cells_right(row_split).err(),
            Some(SpillCellsRightInsertionError::SplitFootprint(anchor))
        );

        let column_split = CellsRightInsertion::new(
            SheetId::new(1)?,
            2,
            NonZeroU32::new(3).ok_or("fixture height is non-zero")?,
            3,
            NonZeroU32::MIN,
        );
        assert_eq!(
            claims.insert_cells_right(column_split).err(),
            Some(SpillCellsRightInsertionError::SplitFootprint(anchor))
        );

        let complete = CellsRightInsertion::new(
            SheetId::new(1)?,
            2,
            NonZeroU32::new(3).ok_or("fixture height is non-zero")?,
            2,
            NonZeroU32::MIN,
        );
        let shifted = claims
            .insert_cells_right(complete)
            .map_err(|error| format!("claim transformation failed: {error:?}"))?;
        let shifted_anchor = address(2, 3)?;
        assert_eq!(shifted.priority(), &[shifted_anchor]);
        assert_eq!(shifted.child_owner(address(4, 5)?), Some(shifted_anchor));
        Ok(())
    }

    #[test]
    fn cells_up_deletion_moves_drops_or_rejects_claims_by_anchor_ownership()
    -> Result<(), Box<dyn Error>> {
        let canonical = workbook()?;
        let anchor = address(2, 2)?;
        let mut calculated = BTreeMap::new();
        calculated.insert(anchor, CalculatedValue::Array(array(3, 3)?));
        let projection = project_calculated_values(&canonical, calculated, &SpillClaims::default());
        let claims = SpillClaims::from_projection(projection.claim_order, &projection.owners);

        let deleted_child = CellsUpDeletion::new(
            SheetId::new(1)?,
            3,
            NonZeroU32::MIN,
            2,
            NonZeroU32::new(3).ok_or("fixture width is non-zero")?,
        );
        assert_eq!(
            claims.delete_cells_up(deleted_child).err(),
            Some(SpillCellsUpDeletionError::SplitFootprint(anchor))
        );

        let lane_split =
            CellsUpDeletion::new(SheetId::new(1)?, 0, NonZeroU32::MIN, 3, NonZeroU32::MIN);
        assert_eq!(
            claims.delete_cells_up(lane_split).err(),
            Some(SpillCellsUpDeletionError::SplitFootprint(anchor))
        );

        let remove_anchor =
            CellsUpDeletion::new(SheetId::new(1)?, 2, NonZeroU32::MIN, 2, NonZeroU32::MIN);
        let dropped = claims
            .delete_cells_up(remove_anchor)
            .map_err(|error| format!("claim transformation failed: {error:?}"))?;
        assert!(dropped.priority().is_empty());
        assert_eq!(dropped.child_owner(address(4, 4)?), None);

        let complete = CellsUpDeletion::new(
            SheetId::new(1)?,
            0,
            NonZeroU32::MIN,
            2,
            NonZeroU32::new(3).ok_or("fixture width is non-zero")?,
        );
        let shifted = claims
            .delete_cells_up(complete)
            .map_err(|error| format!("claim transformation failed: {error:?}"))?;
        let shifted_anchor = address(1, 2)?;
        assert_eq!(shifted.priority(), &[shifted_anchor]);
        assert_eq!(shifted.child_owner(address(3, 4)?), Some(shifted_anchor));
        Ok(())
    }

    #[test]
    fn cells_left_deletion_moves_drops_or_rejects_claims_by_anchor_ownership()
    -> Result<(), Box<dyn Error>> {
        let canonical = workbook()?;
        let anchor = address(2, 2)?;
        let mut calculated = BTreeMap::new();
        calculated.insert(anchor, CalculatedValue::Array(array(3, 3)?));
        let projection = project_calculated_values(&canonical, calculated, &SpillClaims::default());
        let claims = SpillClaims::from_projection(projection.claim_order, &projection.owners);

        let deleted_child = CellsLeftDeletion::new(
            SheetId::new(1)?,
            2,
            NonZeroU32::new(3).ok_or("fixture height is non-zero")?,
            3,
            NonZeroU32::MIN,
        );
        assert_eq!(
            claims.delete_cells_left(deleted_child).err(),
            Some(SpillCellsLeftDeletionError::SplitFootprint(anchor))
        );

        let lane_split =
            CellsLeftDeletion::new(SheetId::new(1)?, 3, NonZeroU32::MIN, 0, NonZeroU32::MIN);
        assert_eq!(
            claims.delete_cells_left(lane_split).err(),
            Some(SpillCellsLeftDeletionError::SplitFootprint(anchor))
        );

        let remove_anchor =
            CellsLeftDeletion::new(SheetId::new(1)?, 2, NonZeroU32::MIN, 2, NonZeroU32::MIN);
        let dropped = claims
            .delete_cells_left(remove_anchor)
            .map_err(|error| format!("claim transformation failed: {error:?}"))?;
        assert!(dropped.priority().is_empty());
        assert_eq!(dropped.child_owner(address(4, 4)?), None);

        let complete = CellsLeftDeletion::new(
            SheetId::new(1)?,
            2,
            NonZeroU32::new(3).ok_or("fixture height is non-zero")?,
            0,
            NonZeroU32::MIN,
        );
        let shifted = claims
            .delete_cells_left(complete)
            .map_err(|error| format!("claim transformation failed: {error:?}"))?;
        let shifted_anchor = address(2, 1)?;
        assert_eq!(shifted.priority(), &[shifted_anchor]);
        assert_eq!(shifted.child_owner(address(4, 3)?), Some(shifted_anchor));
        Ok(())
    }

    #[test]
    fn range_move_follows_anchors_ignores_source_children_and_invalidates_written_destinations()
    -> Result<(), Box<dyn Error>> {
        let source_anchor = address_on(1, 2, 2)?;
        let destination_anchor = address_on(2, 5, 5)?;
        let owners = BTreeMap::from([
            (source_anchor, source_anchor),
            (address_on(1, 2, 3)?, source_anchor),
            (address_on(1, 3, 2)?, source_anchor),
            (address_on(1, 3, 3)?, source_anchor),
            (destination_anchor, destination_anchor),
            (address_on(2, 5, 6)?, destination_anchor),
            (address_on(2, 6, 5)?, destination_anchor),
            (address_on(2, 6, 6)?, destination_anchor),
        ]);
        let claims = SpillClaims::from_projection(vec![source_anchor, destination_anchor], &owners);

        let source_children_only = RangeMove::new(range(1, 2, 3, 4, 4)?, address_on(2, 0, 0)?)?;
        let unchanged = claims.move_range(source_children_only, &BTreeSet::new());
        assert_eq!(unchanged.priority(), claims.priority());
        assert_eq!(
            unchanged.child_owner(address_on(1, 3, 3)?),
            Some(source_anchor)
        );

        let source_anchor_only = RangeMove::new(range(1, 2, 2, 3, 3)?, address_on(2, 0, 0)?)?;
        let moved = claims.move_range(source_anchor_only, &BTreeSet::new());
        let moved_anchor = address_on(2, 0, 0)?;
        assert_eq!(moved.priority(), &[moved_anchor, destination_anchor]);
        assert_eq!(moved.child_owner(address_on(2, 1, 1)?), Some(moved_anchor));

        let destination_child = address_on(2, 5, 6)?;
        let partial_destination = RangeMove::new(range(1, 0, 0, 1, 1)?, destination_child)?;
        let blank_payload = claims.move_range(partial_destination, &BTreeSet::new());
        assert_eq!(blank_payload.priority(), claims.priority());
        assert_eq!(
            blank_payload.child_owner(destination_child),
            Some(destination_anchor)
        );

        let canonical_payload =
            claims.move_range(partial_destination, &BTreeSet::from([destination_child]));
        assert_eq!(canonical_payload.priority(), &[source_anchor]);
        assert_eq!(canonical_payload.child_owner(destination_child), None);

        let destination_anchor_overwrite =
            RangeMove::new(range(1, 0, 0, 1, 1)?, destination_anchor)?;
        let overwritten = claims.move_range(destination_anchor_overwrite, &BTreeSet::new());
        assert_eq!(overwritten.priority(), &[source_anchor]);

        let identity = RangeMove::new(range(1, 2, 2, 4, 4)?, source_anchor)?;
        let unchanged = claims.move_range(identity, &BTreeSet::new());
        assert_eq!(unchanged.priority(), claims.priority());
        assert_eq!(
            unchanged.child_owner(address_on(1, 3, 3)?),
            Some(source_anchor)
        );
        Ok(())
    }

    #[test]
    fn range_copy_retains_source_claims_adds_formula_contenders_and_invalidates_written_destinations()
    -> Result<(), Box<dyn Error>> {
        let source_anchor = address_on(1, 2, 2)?;
        let destination_anchor = address_on(2, 5, 5)?;
        let destination_child = address_on(2, 5, 6)?;
        let owners = BTreeMap::from([
            (source_anchor, source_anchor),
            (address_on(1, 2, 3)?, source_anchor),
            (destination_anchor, destination_anchor),
            (destination_child, destination_anchor),
        ]);
        let claims = SpillClaims::from_projection(vec![source_anchor, destination_anchor], &owners);

        let source_child_only = RangeCopy::new(range(1, 2, 3, 3, 4)?, address_on(2, 0, 0)?)?;
        let unchanged = claims.copy_range(source_child_only, &BTreeSet::new(), &BTreeSet::new());
        assert_eq!(unchanged.priority(), claims.priority());
        assert_eq!(
            unchanged.child_owner(address_on(1, 2, 3)?),
            Some(source_anchor)
        );

        let source_anchor_only = RangeCopy::new(range(1, 2, 2, 3, 3)?, address_on(2, 0, 0)?)?;
        let copied_anchor = address_on(2, 0, 0)?;
        let copied = claims.copy_range(
            source_anchor_only,
            &BTreeSet::from([copied_anchor]),
            &BTreeSet::from([copied_anchor]),
        );
        assert_eq!(
            copied.priority(),
            &[source_anchor, destination_anchor, copied_anchor]
        );
        assert_eq!(
            copied.child_owner(address_on(1, 2, 3)?),
            Some(source_anchor)
        );

        let partial_destination = RangeCopy::new(range(1, 0, 0, 1, 1)?, destination_child)?;
        let blank_payload =
            claims.copy_range(partial_destination, &BTreeSet::new(), &BTreeSet::new());
        assert_eq!(blank_payload.priority(), claims.priority());
        assert_eq!(
            blank_payload.child_owner(destination_child),
            Some(destination_anchor)
        );

        let canonical_payload = claims.copy_range(
            partial_destination,
            &BTreeSet::from([destination_child]),
            &BTreeSet::new(),
        );
        assert_eq!(canonical_payload.priority(), &[source_anchor]);
        assert_eq!(canonical_payload.child_owner(destination_child), None);

        let overwrite_anchor = RangeCopy::new(range(1, 0, 0, 1, 1)?, destination_anchor)?;
        let overwritten = claims.copy_range(overwrite_anchor, &BTreeSet::new(), &BTreeSet::new());
        assert_eq!(overwritten.priority(), &[source_anchor]);

        let identity = RangeCopy::new(range(1, 2, 2, 3, 3)?, source_anchor)?;
        let unchanged = claims.copy_range(
            identity,
            &BTreeSet::from([source_anchor]),
            &BTreeSet::from([source_anchor]),
        );
        assert_eq!(unchanged.priority(), claims.priority());
        assert_eq!(
            unchanged.child_owner(address_on(1, 2, 3)?),
            Some(source_anchor)
        );
        Ok(())
    }

    #[test]
    fn structural_edits_preserve_other_sheet_claims_and_global_priority()
    -> Result<(), Box<dyn Error>> {
        let edited_anchor = address_on(1, 2, 2)?;
        let edited_child = address_on(1, 3, 2)?;
        let other_anchor = address_on(2, 2, 2)?;
        let other_child = address_on(2, 3, 2)?;
        let owners = BTreeMap::from([
            (edited_anchor, edited_anchor),
            (edited_child, edited_anchor),
            (other_anchor, other_anchor),
            (other_child, other_anchor),
        ]);
        let claims = SpillClaims::from_projection(vec![other_anchor, edited_anchor], &owners);
        let sheet_id = SheetId::new(1)?;
        let transformed = [
            claims
                .insert_rows(RowInsertion::new(sheet_id, 2, NonZeroU32::MIN))
                .map_err(|error| format!("claim transformation failed: {error:?}"))?,
            claims
                .insert_cells_down(CellsDownInsertion::new(
                    sheet_id,
                    2,
                    NonZeroU32::MIN,
                    2,
                    NonZeroU32::MIN,
                ))
                .map_err(|error| format!("claim transformation failed: {error:?}"))?,
            claims
                .insert_cells_right(CellsRightInsertion::new(
                    sheet_id,
                    2,
                    NonZeroU32::new(2).ok_or("fixture height is non-zero")?,
                    2,
                    NonZeroU32::MIN,
                ))
                .map_err(|error| format!("claim transformation failed: {error:?}"))?,
            claims
                .delete_cells_up(CellsUpDeletion::new(
                    sheet_id,
                    0,
                    NonZeroU32::MIN,
                    2,
                    NonZeroU32::MIN,
                ))
                .map_err(|error| format!("claim transformation failed: {error:?}"))?,
            claims
                .delete_cells_left(CellsLeftDeletion::new(
                    sheet_id,
                    2,
                    NonZeroU32::new(2).ok_or("fixture height is non-zero")?,
                    0,
                    NonZeroU32::MIN,
                ))
                .map_err(|error| format!("claim transformation failed: {error:?}"))?,
            claims
                .insert_columns(ColumnInsertion::new(sheet_id, 2, NonZeroU32::MIN))
                .map_err(|error| format!("claim transformation failed: {error:?}"))?,
            claims
                .delete_rows(RowDeletion::new(sheet_id, 0, NonZeroU32::MIN))
                .map_err(|error| format!("claim transformation failed: {error:?}"))?,
            claims
                .delete_columns(ColumnDeletion::new(sheet_id, 0, NonZeroU32::MIN))
                .map_err(|error| format!("claim transformation failed: {error:?}"))?,
            claims.move_range(
                RangeMove::new(range(1, 2, 2, 4, 3)?, address_on(1, 4, 2)?)?,
                &BTreeSet::new(),
            ),
        ];

        for projected in transformed {
            assert_eq!(projected.priority()[0], other_anchor);
            assert_eq!(projected.child_owner(other_child), Some(other_anchor));
        }
        Ok(())
    }

    #[test]
    fn row_deletion_shifts_drops_or_rejects_claims_by_anchor_ownership()
    -> Result<(), Box<dyn Error>> {
        let canonical = workbook()?;
        let anchor = address(2, 0)?;
        let mut calculated = BTreeMap::new();
        calculated.insert(anchor, CalculatedValue::Array(array(3, 1)?));
        let projection = project_calculated_values(&canonical, calculated, &SpillClaims::default());
        let claims = SpillClaims::from_projection(projection.claim_order, &projection.owners);

        let split = RowDeletion::new(SheetId::new(1)?, 3, NonZeroU32::MIN);
        assert_eq!(
            claims.delete_rows(split).err(),
            Some(SpillRowDeletionError::SplitFootprint(anchor))
        );

        let remove_anchor = RowDeletion::new(SheetId::new(1)?, 2, NonZeroU32::MIN);
        let dropped = claims
            .delete_rows(remove_anchor)
            .map_err(|error| format!("claim deletion failed: {error:?}"))?;
        assert!(dropped.priority().is_empty());
        assert_eq!(dropped.child_owner(address(2, 0)?), None);

        let before = RowDeletion::new(SheetId::new(1)?, 0, NonZeroU32::MIN);
        let shifted = claims
            .delete_rows(before)
            .map_err(|error| format!("claim deletion failed: {error:?}"))?;
        let shifted_anchor = address(1, 0)?;
        assert_eq!(shifted.priority(), &[shifted_anchor]);
        assert_eq!(shifted.child_owner(address(2, 0)?), Some(shifted_anchor));
        assert_eq!(shifted.child_owner(address(3, 0)?), Some(shifted_anchor));
        Ok(())
    }

    #[test]
    fn column_insertion_shifts_complete_claims_and_rejects_split_footprints()
    -> Result<(), Box<dyn Error>> {
        let canonical = workbook()?;
        let anchor = address(0, 2)?;
        let mut calculated = BTreeMap::new();
        calculated.insert(anchor, CalculatedValue::Array(array(1, 3)?));
        let projection = project_calculated_values(&canonical, calculated, &SpillClaims::default());
        let claims = SpillClaims::from_projection(projection.claim_order, &projection.owners);

        let split = ColumnInsertion::new(SheetId::new(1)?, 3, NonZeroU32::MIN);
        assert_eq!(
            claims.insert_columns(split).err(),
            Some(SpillColumnInsertionError::SplitFootprint(anchor))
        );

        let before = ColumnInsertion::new(SheetId::new(1)?, 2, NonZeroU32::MIN);
        let shifted = claims
            .insert_columns(before)
            .map_err(|error| format!("claim transformation failed: {error:?}"))?;
        let shifted_anchor = address(0, 3)?;
        assert_eq!(shifted.priority(), &[shifted_anchor]);
        assert_eq!(shifted.child_owner(address(0, 4)?), Some(shifted_anchor));
        assert_eq!(shifted.child_owner(address(0, 5)?), Some(shifted_anchor));
        Ok(())
    }

    #[test]
    fn column_deletion_shifts_drops_or_rejects_claims_by_anchor_ownership()
    -> Result<(), Box<dyn Error>> {
        let canonical = workbook()?;
        let anchor = address(0, 2)?;
        let mut calculated = BTreeMap::new();
        calculated.insert(anchor, CalculatedValue::Array(array(1, 3)?));
        let projection = project_calculated_values(&canonical, calculated, &SpillClaims::default());
        let claims = SpillClaims::from_projection(projection.claim_order, &projection.owners);

        let split = ColumnDeletion::new(SheetId::new(1)?, 3, NonZeroU32::MIN);
        assert_eq!(
            claims.delete_columns(split).err(),
            Some(SpillColumnDeletionError::SplitFootprint(anchor))
        );

        let remove_anchor = ColumnDeletion::new(SheetId::new(1)?, 2, NonZeroU32::MIN);
        let dropped = claims
            .delete_columns(remove_anchor)
            .map_err(|error| format!("claim deletion failed: {error:?}"))?;
        assert!(dropped.priority().is_empty());
        assert_eq!(dropped.child_owner(address(0, 2)?), None);

        let before = ColumnDeletion::new(SheetId::new(1)?, 0, NonZeroU32::MIN);
        let shifted = claims
            .delete_columns(before)
            .map_err(|error| format!("claim deletion failed: {error:?}"))?;
        let shifted_anchor = address(0, 1)?;
        assert_eq!(shifted.priority(), &[shifted_anchor]);
        assert_eq!(shifted.child_owner(address(0, 2)?), Some(shifted_anchor));
        assert_eq!(shifted.child_owner(address(0, 3)?), Some(shifted_anchor));
        Ok(())
    }

    #[test]
    fn array_anchor_publishes_one_footprint_and_visible_scalar_cells() -> Result<(), Box<dyn Error>>
    {
        let canonical = workbook()?;
        let anchor = address(2, 3)?;
        let mut calculated = BTreeMap::new();
        calculated.insert(anchor, CalculatedValue::Array(array(2, 2)?));

        let projection = project_calculated_values(&canonical, calculated, &SpillClaims::default());
        let child = address(3, 4)?;
        let footprint = projection
            .footprints
            .get(&anchor)
            .ok_or("expected spill footprint")?;

        assert_eq!(footprint.rows(), 2);
        assert_eq!(footprint.columns(), 2);
        assert!(footprint.contains(anchor));
        assert!(footprint.contains(child));
        assert_eq!(projection.owners.get(&child), Some(&anchor));
        assert_eq!(
            projection.visible.get(&child),
            Some(&ScalarValue::Text("3".to_owned()))
        );
        assert!(matches!(
            projection.anchors.get(&anchor),
            Some(CalculatedValue::Array(value)) if value.rows() == 2 && value.columns() == 2
        ));
        Ok(())
    }

    #[test]
    fn canonical_content_blocks_the_complete_spill() -> Result<(), Box<dyn Error>> {
        let mut canonical = workbook()?;
        let anchor = address(0, 0)?;
        let blocker = address(0, 1)?;
        canonical
            .sheet_mut(SheetId::new(1)?)
            .ok_or("fixture sheet exists")?
            .set_literal(blocker.coordinate(), ScalarValue::Blank);
        let mut calculated = BTreeMap::new();
        calculated.insert(anchor, CalculatedValue::Array(array(1, 2)?));
        calculated.insert(blocker, CalculatedValue::Scalar(ScalarValue::Blank));

        let projection = project_calculated_values(&canonical, calculated, &SpillClaims::default());

        assert_eq!(
            projection.visible.get(&anchor),
            Some(&ScalarValue::Error(SpreadsheetError::Spill))
        );
        assert_eq!(projection.visible.get(&blocker), Some(&ScalarValue::Blank));
        assert!(projection.footprints.is_empty());
        assert!(projection.owners.is_empty());
        Ok(())
    }

    #[test]
    fn projections_past_the_coordinate_domain_publish_spill_error() -> Result<(), Box<dyn Error>> {
        let canonical = workbook()?;
        let anchor = address(u32::MAX, 0)?;
        let mut calculated = BTreeMap::new();
        calculated.insert(anchor, CalculatedValue::Array(array(2, 1)?));

        let projection = project_calculated_values(&canonical, calculated, &SpillClaims::default());

        assert_eq!(
            projection.visible.get(&anchor),
            Some(&ScalarValue::Error(SpreadsheetError::Spill))
        );
        assert!(projection.footprints.is_empty());
        Ok(())
    }

    #[test]
    fn first_projected_array_claim_blocks_later_overlapping_anchors() -> Result<(), Box<dyn Error>>
    {
        let canonical = workbook()?;
        let upper_right = address(0, 2)?;
        let lower_left = address(1, 0)?;
        let mut calculated = BTreeMap::new();
        calculated.insert(upper_right, CalculatedValue::Array(array(3, 2)?));
        calculated.insert(lower_left, CalculatedValue::Array(array(2, 4)?));

        let projection = project_calculated_values(&canonical, calculated, &SpillClaims::default());

        assert!(matches!(
            projection.anchors.get(&upper_right),
            Some(CalculatedValue::Array(_))
        ));
        assert_eq!(
            projection.visible.get(&lower_left),
            Some(&ScalarValue::Error(SpreadsheetError::Spill))
        );
        assert_eq!(projection.claim_order, vec![upper_right]);
        Ok(())
    }

    #[test]
    fn ordered_formula_writes_supply_new_claim_precedence() -> Result<(), Box<dyn Error>> {
        let canonical = workbook()?;
        let upper_right = address(0, 2)?;
        let lower_left = address(1, 0)?;
        let calculated = BTreeMap::from([
            (upper_right, CalculatedValue::Array(array(3, 2)?)),
            (lower_left, CalculatedValue::Array(array(2, 4)?)),
        ]);
        let mut claims = SpillClaims::default();
        claims.note_formula_write(lower_left);
        claims.note_formula_write(upper_right);

        let projection = project_calculated_values(&canonical, calculated, &claims);

        assert!(matches!(
            projection.anchors.get(&lower_left),
            Some(CalculatedValue::Array(_))
        ));
        assert_eq!(
            projection.visible.get(&upper_right),
            Some(&ScalarValue::Error(SpreadsheetError::Spill))
        );
        assert_eq!(projection.claim_order, vec![lower_left]);
        Ok(())
    }

    #[test]
    fn canonical_formula_anchor_is_an_ordinary_spill_obstruction() -> Result<(), Box<dyn Error>> {
        let mut canonical = workbook()?;
        let left = address(0, 0)?;
        let right = address(0, 1)?;
        set_formula(&mut canonical, left)?;
        set_formula(&mut canonical, right)?;

        let calculated = BTreeMap::from([
            (left, CalculatedValue::Array(array(1, 2)?)),
            (right, CalculatedValue::Array(array(1, 2)?)),
        ]);
        let projection = project_calculated_values(&canonical, calculated, &SpillClaims::default());

        assert_eq!(
            projection.visible.get(&left),
            Some(&ScalarValue::Error(SpreadsheetError::Spill))
        );
        assert!(matches!(
            projection.anchors.get(&right),
            Some(CalculatedValue::Array(_))
        ));
        assert_eq!(projection.claim_order, vec![right]);
        Ok(())
    }

    #[test]
    fn incumbent_claim_survives_recalculation_until_its_anchor_is_removed()
    -> Result<(), Box<dyn Error>> {
        let mut canonical = workbook()?;
        let old_anchor = address(0, 2)?;
        let overlap = address(1, 2)?;
        let blocker = address(3, 2)?;
        let new_anchor = address(1, 0)?;
        set_formula(&mut canonical, old_anchor)?;

        let first = project_calculated_values(
            &canonical,
            BTreeMap::from([(old_anchor, CalculatedValue::Array(array(4, 1)?))]),
            &SpillClaims::default(),
        );
        assert_eq!(first.owners.get(&overlap), Some(&old_anchor));
        let mut old_claim = SpillClaims::from_projection(first.claim_order, &first.owners);

        canonical
            .sheet_mut(old_anchor.sheet_id())
            .ok_or("fixture sheet exists")?
            .set_literal(
                blocker.coordinate(),
                ScalarValue::Text("blocker".to_owned()),
            );
        old_claim.note_literal_write(blocker);
        set_formula(&mut canonical, new_anchor)?;
        old_claim.note_formula_write(new_anchor);
        let second = project_calculated_values(
            &canonical,
            BTreeMap::from([
                (old_anchor, CalculatedValue::Array(array(4, 1)?)),
                (new_anchor, CalculatedValue::Array(array(1, 3)?)),
            ]),
            &old_claim,
        );
        assert_eq!(
            second.visible.get(&old_anchor),
            Some(&ScalarValue::Error(SpreadsheetError::Spill))
        );
        assert_eq!(second.owners.get(&overlap), Some(&new_anchor));
        let mut new_claim = SpillClaims::from_projection(second.claim_order, &second.owners);

        canonical
            .sheet_mut(old_anchor.sheet_id())
            .ok_or("fixture sheet exists")?
            .clear_cell(blocker.coordinate());
        new_claim.note_clear(blocker);
        let third = project_calculated_values(
            &canonical,
            BTreeMap::from([
                (old_anchor, CalculatedValue::Array(array(4, 1)?)),
                (new_anchor, CalculatedValue::Array(array(1, 3)?)),
            ]),
            &new_claim,
        );
        assert_eq!(
            third.visible.get(&old_anchor),
            Some(&ScalarValue::Error(SpreadsheetError::Spill))
        );
        assert_eq!(third.owners.get(&overlap), Some(&new_anchor));

        canonical
            .sheet_mut(old_anchor.sheet_id())
            .ok_or("fixture sheet exists")?
            .clear_cell(new_anchor.coordinate());
        let mut restored_claims = SpillClaims::from_projection(third.claim_order, &third.owners);
        restored_claims.note_clear(new_anchor);
        let restored = project_calculated_values(
            &canonical,
            BTreeMap::from([(old_anchor, CalculatedValue::Array(array(4, 1)?))]),
            &restored_claims,
        );
        assert_eq!(restored.owners.get(&overlap), Some(&old_anchor));
        Ok(())
    }

    #[test]
    fn invalidating_an_anchor_removes_its_child_ownership() -> Result<(), Box<dyn Error>> {
        let canonical = workbook()?;
        let anchor = address(0, 0)?;
        let child = address(0, 1)?;
        let mut calculated = BTreeMap::new();
        calculated.insert(anchor, CalculatedValue::Array(array(1, 2)?));
        let projection = project_calculated_values(&canonical, calculated, &SpillClaims::default());
        let mut claims = SpillClaims::from_projection(projection.claim_order, &projection.owners);

        assert_eq!(claims.child_owner(child), Some(anchor));
        assert_eq!(claims.child_owner(anchor), None);
        claims.invalidate_anchor(anchor);
        assert_eq!(claims.child_owner(child), None);
        assert!(claims.priority().is_empty());
        Ok(())
    }
}
