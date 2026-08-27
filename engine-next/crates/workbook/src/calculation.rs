//! Full candidate-time dependency rebuild and recalculation.

use std::collections::{BTreeMap, BTreeSet};

use msheet_next_formula::{
    DeterministicRandomGenerator, ReferenceKernelFormulaEvaluator, ReferenceKernelFormulaResolver,
    ResolvedCellReferences,
};
use msheet_next_semantics::{
    CalculatedValue, CalculationEpoch, CellAddress, ScalarValue, SpreadsheetError,
    SpreadsheetNumber, WorkbookVersionId,
};

use crate::CellContent;
use crate::dependency::DependencyIndex;
use crate::spill::SpillClaims;
use crate::state::{CalculationSnapshot, CanonicalWorkbook};

pub(crate) fn rebuild(
    version_id: WorkbookVersionId,
    epoch: CalculationEpoch,
    canonical: &CanonicalWorkbook,
    spill_claims: &SpillClaims,
) -> (CalculationSnapshot, DependencyIndex) {
    let resolved = resolve_all(canonical);
    let random = DeterministicRandomGenerator::new(epoch.random_seed());
    let dependencies = DependencyIndex::rebuild(&resolved);
    let formulas = resolved.keys().copied().collect::<BTreeSet<_>>();
    let groups = dependencies.evaluation_groups(&formulas);
    let mut values = literal_values(canonical);
    for group in groups {
        if group.cyclic {
            mark_circular(&group.cells, &mut values);
        } else {
            evaluate_group(&group.cells, &resolved, random, canonical, &mut values);
        }
    }
    (
        CalculationSnapshot::new(
            version_id,
            epoch,
            canonical,
            values
                .into_iter()
                .map(|(address, value)| (address, CalculatedValue::from(value)))
                .collect(),
            spill_claims,
        ),
        dependencies,
    )
}

fn resolve_all(canonical: &CanonicalWorkbook) -> BTreeMap<CellAddress, ResolvedCellReferences> {
    canonical
        .sheets()
        .iter()
        .flat_map(|sheet| {
            sheet
                .cells()
                .iter()
                .filter_map(move |(coordinate, content)| {
                    let (formula, _) = content.as_formula()?;
                    let address = CellAddress::new(sheet.id(), *coordinate);
                    Some((
                        address,
                        ReferenceKernelFormulaResolver::resolve(formula, address, canonical),
                    ))
                })
        })
        .collect()
}

fn literal_values(canonical: &CanonicalWorkbook) -> BTreeMap<CellAddress, ScalarValue> {
    canonical
        .sheets()
        .iter()
        .flat_map(|sheet| {
            sheet
                .cells()
                .iter()
                .filter_map(move |(coordinate, content)| {
                    content
                        .as_literal()
                        .map(|value| (CellAddress::new(sheet.id(), *coordinate), value.clone()))
                })
        })
        .collect()
}

fn mark_circular(cells: &[CellAddress], values: &mut BTreeMap<CellAddress, ScalarValue>) {
    for address in cells {
        values.insert(
            *address,
            ScalarValue::Error(SpreadsheetError::CircularReference),
        );
    }
}

fn evaluate_group(
    cells: &[CellAddress],
    resolved: &BTreeMap<CellAddress, ResolvedCellReferences>,
    random: DeterministicRandomGenerator,
    canonical: &CanonicalWorkbook,
    values: &mut BTreeMap<CellAddress, ScalarValue>,
) {
    for address in cells {
        let Some((formula, _)) = canonical.cell(*address).and_then(CellContent::as_formula) else {
            continue;
        };
        let Some(references) = resolved.get(address) else {
            continue;
        };
        let value = ReferenceKernelFormulaEvaluator::evaluate(
            formula,
            references,
            |target| read_cell(target, canonical, values),
            |node_id| {
                let value = random.unit_interval(*address, node_id, 0)?;
                SpreadsheetNumber::new(value).map(ScalarValue::Number)
            },
        );
        values.insert(*address, value);
    }
}

fn read_cell(
    address: CellAddress,
    canonical: &CanonicalWorkbook,
    values: &BTreeMap<CellAddress, ScalarValue>,
) -> Option<ScalarValue> {
    canonical.sheet(address.sheet_id())?;
    if let Some(value) = values.get(&address) {
        return Some(value.clone());
    }
    match canonical.cell(address) {
        None => Some(ScalarValue::Blank),
        Some(CellContent::Literal(value)) => Some(value.clone()),
        Some(CellContent::Formula { .. }) => {
            Some(ScalarValue::Error(SpreadsheetError::Calculation))
        }
    }
}
