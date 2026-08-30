//! Independent reference resolution used by the eager command oracle.

use std::collections::{BTreeMap, BTreeSet};

use msheet_next_formula::{
    AxisReference, Formula, FormulaArgument, FormulaLookupName, FormulaNameReference,
    FormulaNameScope, FormulaNode, FormulaNodeId, FormulaNodeKind, FormulaReference,
    FormulaSheetReference,
};
use msheet_next_semantics::{CellAddress, CellCoordinate, CellRange, DefinedNameId, SheetId};
use msheet_next_workbook::{DefinedName, DefinedNameScope, DefinedNameTarget, Worksheet};

use crate::oracle_cell::OracleCellContent;

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(crate) enum OracleResolvedTarget {
    Cell(CellAddress),
    Range(CellRange),
    Invalid,
    MissingName,
}

#[derive(Clone, Debug)]
pub(crate) struct OracleResolvedReferences {
    targets: BTreeMap<FormulaNodeId, OracleResolvedTarget>,
}

impl OracleResolvedReferences {
    pub(crate) fn target(&self, node_id: FormulaNodeId) -> Option<OracleResolvedTarget> {
        self.targets.get(&node_id).copied()
    }

    fn resolved_cells(&self) -> impl Iterator<Item = CellAddress> + '_ {
        self.targets.values().filter_map(|target| match target {
            OracleResolvedTarget::Cell(address) => Some(*address),
            OracleResolvedTarget::Range(_)
            | OracleResolvedTarget::Invalid
            | OracleResolvedTarget::MissingName => None,
        })
    }

    fn resolved_ranges(&self) -> impl Iterator<Item = CellRange> + '_ {
        self.targets.values().filter_map(|target| match target {
            OracleResolvedTarget::Range(range) => Some(*range),
            OracleResolvedTarget::Cell(_)
            | OracleResolvedTarget::Invalid
            | OracleResolvedTarget::MissingName => None,
        })
    }
}

pub(crate) fn resolve_all(
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
    cells: &BTreeMap<CellAddress, OracleCellContent>,
) -> BTreeMap<CellAddress, OracleResolvedReferences> {
    cells
        .iter()
        .filter_map(|(address, content)| {
            let formula = content.as_formula()?;
            Some((
                *address,
                resolve_formula(formula, *address, sheets, defined_names),
            ))
        })
        .collect()
}

fn resolve_formula(
    formula: &Formula,
    address: CellAddress,
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
) -> OracleResolvedReferences {
    let mut targets = BTreeMap::new();
    resolve_node(formula.root(), address, sheets, defined_names, &mut targets);
    OracleResolvedReferences { targets }
}

fn resolve_node(
    node: &FormulaNode<FormulaReference>,
    address: CellAddress,
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
    targets: &mut BTreeMap<FormulaNodeId, OracleResolvedTarget>,
) {
    match node.kind() {
        FormulaNodeKind::Scalar(_) => {}
        FormulaNodeKind::Unary { operand, .. } => {
            resolve_node(operand, address, sheets, defined_names, targets);
        }
        FormulaNodeKind::Binary { left, right, .. } => {
            resolve_node(left, address, sheets, defined_names, targets);
            resolve_node(right, address, sheets, defined_names, targets);
        }
        FormulaNodeKind::Function { arguments, .. } => {
            for argument in arguments {
                if let FormulaArgument::Expression(expression) = argument {
                    resolve_node(expression, address, sheets, defined_names, targets);
                }
            }
        }
        FormulaNodeKind::Reference(reference) => {
            targets.insert(
                node.id(),
                resolve_reference(reference, address, sheets, defined_names),
            );
        }
    }
}

fn resolve_reference(
    reference: &FormulaReference,
    address: CellAddress,
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
) -> OracleResolvedTarget {
    match reference {
        FormulaReference::Cell(cell) => {
            let Some(coordinate) =
                resolve_coordinate(address.coordinate(), cell.row(), cell.column())
            else {
                return OracleResolvedTarget::Invalid;
            };
            let sheet_id = match cell.sheet() {
                FormulaSheetReference::Current => Some(address.sheet_id()),
                FormulaSheetReference::Sheet(sheet_id) => {
                    contains_sheet(sheets, *sheet_id).then_some(*sheet_id)
                }
                FormulaSheetReference::Broken => None,
            };
            sheet_id.map_or(OracleResolvedTarget::Invalid, |sheet_id| {
                OracleResolvedTarget::Cell(CellAddress::new(sheet_id, coordinate))
            })
        }
        FormulaReference::Range(range) => {
            let Some(first) = resolve_coordinate(
                address.coordinate(),
                range.first_row(),
                range.first_column(),
            ) else {
                return OracleResolvedTarget::Invalid;
            };
            let Some(second) = resolve_coordinate(
                address.coordinate(),
                range.second_row(),
                range.second_column(),
            ) else {
                return OracleResolvedTarget::Invalid;
            };
            let sheet_id = match range.sheet() {
                FormulaSheetReference::Current => Some(address.sheet_id()),
                FormulaSheetReference::Sheet(sheet_id) => {
                    contains_sheet(sheets, *sheet_id).then_some(*sheet_id)
                }
                FormulaSheetReference::Broken => None,
            };
            let Some(sheet_id) = sheet_id else {
                return OracleResolvedTarget::Invalid;
            };
            let start = CellCoordinate::new(
                first.row().min(second.row()),
                first.column().min(second.column()),
            );
            let Some(end_row) = first.row().max(second.row()).checked_add(1) else {
                return OracleResolvedTarget::Invalid;
            };
            let Some(end_column) = first.column().max(second.column()).checked_add(1) else {
                return OracleResolvedTarget::Invalid;
            };
            CellRange::new(sheet_id, start, CellCoordinate::new(end_row, end_column))
                .map_or(OracleResolvedTarget::Invalid, OracleResolvedTarget::Range)
        }
        FormulaReference::InvalidCell
        | FormulaReference::DeletedCell
        | FormulaReference::InvalidRange
        | FormulaReference::DeletedRange => OracleResolvedTarget::Invalid,
        FormulaReference::Name(name) => resolve_name(name, address, sheets, defined_names),
    }
}

fn resolve_name(
    reference: &FormulaNameReference,
    address: CellAddress,
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
) -> OracleResolvedTarget {
    let target = match reference {
        FormulaNameReference::Contextual(name) => {
            resolve_contextual_name(defined_names, address.sheet_id(), name)
        }
        FormulaNameReference::Explicit(name_id) => resolve_explicit_name(defined_names, *name_id),
        FormulaNameReference::Unresolved { scope, .. } => {
            return unresolved_name_scope(scope, address, sheets);
        }
    };
    match target {
        None => OracleResolvedTarget::MissingName,
        Some(DefinedNameTarget::DeletedCell) => OracleResolvedTarget::Invalid,
        Some(DefinedNameTarget::Cell(target)) => {
            if contains_sheet(sheets, target.sheet_id()) {
                OracleResolvedTarget::Cell(target)
            } else {
                OracleResolvedTarget::Invalid
            }
        }
    }
}

fn unresolved_name_scope(
    scope: &FormulaNameScope,
    address: CellAddress,
    sheets: &[Worksheet],
) -> OracleResolvedTarget {
    match scope {
        FormulaNameScope::Workbook => OracleResolvedTarget::MissingName,
        FormulaNameScope::Worksheet(FormulaSheetReference::Broken) => OracleResolvedTarget::Invalid,
        FormulaNameScope::Worksheet(FormulaSheetReference::Current) => {
            unresolved_worksheet_name(address.sheet_id(), sheets)
        }
        FormulaNameScope::Worksheet(FormulaSheetReference::Sheet(sheet_id)) => {
            unresolved_worksheet_name(*sheet_id, sheets)
        }
    }
}

fn unresolved_worksheet_name(sheet_id: SheetId, sheets: &[Worksheet]) -> OracleResolvedTarget {
    if contains_sheet(sheets, sheet_id) {
        OracleResolvedTarget::MissingName
    } else {
        OracleResolvedTarget::Invalid
    }
}

fn resolve_coordinate(
    anchor: CellCoordinate,
    row: AxisReference,
    column: AxisReference,
) -> Option<CellCoordinate> {
    Some(CellCoordinate::new(
        resolve_axis(anchor.row(), row)?,
        resolve_axis(anchor.column(), column)?,
    ))
}

fn resolve_axis(anchor: u32, reference: AxisReference) -> Option<u32> {
    match reference {
        AxisReference::Absolute(index) => Some(index),
        AxisReference::Relative(offset) => {
            u32::try_from(i64::from(anchor) + i64::from(offset)).ok()
        }
    }
}

fn contains_sheet(sheets: &[Worksheet], sheet_id: SheetId) -> bool {
    sheets.iter().any(|sheet| sheet.id() == sheet_id)
}

fn resolve_explicit_name(
    defined_names: &[DefinedName],
    name_id: DefinedNameId,
) -> Option<DefinedNameTarget> {
    defined_names
        .iter()
        .find(|definition| definition.id() == name_id)
        .map(DefinedName::target)
}

fn resolve_contextual_name(
    defined_names: &[DefinedName],
    sheet_id: SheetId,
    name: &FormulaLookupName,
) -> Option<DefinedNameTarget> {
    defined_names
        .iter()
        .find(|definition| {
            definition.scope() == DefinedNameScope::Worksheet(sheet_id)
                && definition.name().lookup_key() == name
        })
        .or_else(|| {
            defined_names.iter().find(|definition| {
                definition.scope() == DefinedNameScope::Workbook
                    && definition.name().lookup_key() == name
            })
        })
        .map(DefinedName::target)
}

pub(crate) fn semantic_dependencies(
    resolved: &BTreeMap<CellAddress, OracleResolvedReferences>,
) -> BTreeMap<CellAddress, Vec<CellAddress>> {
    resolved
        .iter()
        .map(|(address, references)| {
            let dependencies = references
                .resolved_cells()
                .chain(references.resolved_ranges().flat_map(range_addresses))
                .collect::<BTreeSet<_>>()
                .into_iter()
                .collect();
            (*address, dependencies)
        })
        .collect()
}

fn range_addresses(range: CellRange) -> impl Iterator<Item = CellAddress> {
    let rows = range.start().row()..range.end_exclusive().row();
    let start_column = range.start().column();
    let end_column = range.end_exclusive().column();
    rows.flat_map(move |row| {
        (start_column..end_column)
            .map(move |column| CellAddress::new(range.sheet_id(), CellCoordinate::new(row, column)))
    })
}
