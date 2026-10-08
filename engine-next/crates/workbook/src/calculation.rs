//! Full candidate-time dependency rebuild and recalculation.

use std::collections::{BTreeMap, BTreeSet};

use msheet_next_formula::{
    DeterministicRandomGenerator, FormulaDependencySet, FormulaReferenceReader,
    ReferenceKernelFormulaDependencyResolver, ReferenceKernelFormulaEvaluator,
    ReferenceKernelFormulaResolver, ResolvedCellReferences,
};
use msheet_next_semantics::{
    CalculatedValue, CalculationEpoch, CellAddress, CellCoordinate, CellRange, ScalarValue,
    SpreadsheetError, SpreadsheetNumber, WorkbookVersionId,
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
    let static_dependencies = initial_dependencies(canonical, &resolved);
    let mut formula_dependencies = static_dependencies.clone();
    let formulas = resolved.keys().copied().collect::<BTreeSet<_>>();
    let pass_limit = formulas.len().saturating_add(2);
    for _ in 0..pass_limit {
        let dependencies = DependencyIndex::rebuild(&formula_dependencies);
        let (values, observed_dependencies) =
            evaluate_all(&dependencies, &formulas, &resolved, random, canonical);
        let next_dependencies = merge_observed_dependencies(
            &static_dependencies,
            &formula_dependencies,
            &observed_dependencies,
        );
        if next_dependencies == formula_dependencies {
            return (
                calculation_snapshot(version_id, epoch, canonical, spill_claims, values),
                dependencies,
            );
        }
        formula_dependencies = next_dependencies;
    }
    let dependencies = DependencyIndex::rebuild(&formula_dependencies);
    let mut values = literal_values(canonical);
    mark_calculation_failure(&formulas, &mut values);
    (
        calculation_snapshot(version_id, epoch, canonical, spill_claims, values),
        dependencies,
    )
}

fn calculation_snapshot(
    version_id: WorkbookVersionId,
    epoch: CalculationEpoch,
    canonical: &CanonicalWorkbook,
    spill_claims: &SpillClaims,
    values: BTreeMap<CellAddress, ScalarValue>,
) -> CalculationSnapshot {
    CalculationSnapshot::new(
        version_id,
        epoch,
        canonical,
        values
            .into_iter()
            .map(|(address, value)| (address, CalculatedValue::from(value)))
            .collect(),
        spill_claims,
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
                    let formula = content.as_formula()?;
                    let address = CellAddress::new(sheet.id(), *coordinate);
                    Some((
                        address,
                        ReferenceKernelFormulaResolver::resolve(formula, address, canonical),
                    ))
                })
        })
        .collect()
}

fn initial_dependencies(
    canonical: &CanonicalWorkbook,
    resolved: &BTreeMap<CellAddress, ResolvedCellReferences>,
) -> BTreeMap<CellAddress, FormulaDependencySet> {
    resolved
        .iter()
        .filter_map(|(address, references)| {
            let formula = canonical.cell(*address).and_then(CellContent::as_formula)?;
            Some((
                *address,
                ReferenceKernelFormulaDependencyResolver::initial_dependencies(formula, references),
            ))
        })
        .collect()
}

fn merge_observed_dependencies(
    static_dependencies: &BTreeMap<CellAddress, FormulaDependencySet>,
    current_dependencies: &BTreeMap<CellAddress, FormulaDependencySet>,
    observed_dependencies: &BTreeMap<CellAddress, FormulaDependencySet>,
) -> BTreeMap<CellAddress, FormulaDependencySet> {
    static_dependencies
        .iter()
        .map(|(address, dependencies)| {
            let next = observed_dependencies.get(address).map_or_else(
                || {
                    current_dependencies
                        .get(address)
                        .cloned()
                        .unwrap_or_else(|| dependencies.clone())
                },
                |observed| dependencies.merged(observed),
            );
            (*address, next)
        })
        .collect()
}

fn evaluate_all(
    dependencies: &DependencyIndex,
    formulas: &BTreeSet<CellAddress>,
    resolved: &BTreeMap<CellAddress, ResolvedCellReferences>,
    random: DeterministicRandomGenerator,
    canonical: &CanonicalWorkbook,
) -> (
    BTreeMap<CellAddress, ScalarValue>,
    BTreeMap<CellAddress, FormulaDependencySet>,
) {
    let groups = dependencies.evaluation_groups(formulas);
    let mut pass = EvaluationPass {
        resolved,
        random,
        canonical,
        values: literal_values(canonical),
        observed_dependencies: BTreeMap::new(),
    };
    for group in groups {
        if group.cyclic {
            mark_circular(&group.cells, &mut pass.values);
        } else {
            evaluate_group(&group.cells, &mut pass);
        }
    }
    (pass.values, pass.observed_dependencies)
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

fn mark_calculation_failure(
    formulas: &BTreeSet<CellAddress>,
    values: &mut BTreeMap<CellAddress, ScalarValue>,
) {
    for address in formulas {
        values.insert(*address, ScalarValue::Error(SpreadsheetError::Calculation));
    }
}

struct EvaluationPass<'a> {
    resolved: &'a BTreeMap<CellAddress, ResolvedCellReferences>,
    random: DeterministicRandomGenerator,
    canonical: &'a CanonicalWorkbook,
    values: BTreeMap<CellAddress, ScalarValue>,
    observed_dependencies: BTreeMap<CellAddress, FormulaDependencySet>,
}

fn evaluate_group(cells: &[CellAddress], pass: &mut EvaluationPass<'_>) {
    for address in cells {
        let Some(formula) = pass
            .canonical
            .cell(*address)
            .and_then(CellContent::as_formula)
        else {
            continue;
        };
        let Some(references) = pass.resolved.get(address) else {
            continue;
        };
        let evaluation = ReferenceKernelFormulaEvaluator::evaluate_with_dependencies(
            formula,
            references,
            WorkbookReferenceReader {
                canonical: pass.canonical,
                values: &pass.values,
            },
            |node_id| {
                let value = pass.random.unit_interval(*address, node_id, 0)?;
                SpreadsheetNumber::new(value).map(ScalarValue::Number)
            },
        );
        let (value, dependencies) = evaluation.into_parts();
        pass.values.insert(*address, value);
        pass.observed_dependencies.insert(*address, dependencies);
    }
}

struct WorkbookReferenceReader<'a> {
    canonical: &'a CanonicalWorkbook,
    values: &'a BTreeMap<CellAddress, ScalarValue>,
}

impl FormulaReferenceReader for WorkbookReferenceReader<'_> {
    fn read_cell(&mut self, address: CellAddress) -> Option<ScalarValue> {
        read_cell(address, self.canonical, self.values)
    }

    fn visit_range(&mut self, range: CellRange, visitor: &mut dyn FnMut(&ScalarValue) -> bool) {
        let Some(sheet) = self.canonical.sheet(range.sheet_id()) else {
            return;
        };
        for (coordinate, content) in sheet.cells() {
            let address = CellAddress::new(range.sheet_id(), *coordinate);
            if !range.contains(address) {
                continue;
            }
            if !visit_range_cell(address, content, self.values, visitor) {
                break;
            }
        }
    }

    fn visit_range_positions(
        &mut self,
        range: CellRange,
        visitor: &mut dyn FnMut(&ScalarValue) -> bool,
    ) {
        for row in range.start().row()..range.end_exclusive().row() {
            if !visit_range_row(range, row, self.canonical, self.values, visitor) {
                return;
            }
        }
    }
}

fn visit_range_row(
    range: CellRange,
    row: u32,
    canonical: &CanonicalWorkbook,
    values: &BTreeMap<CellAddress, ScalarValue>,
    visitor: &mut dyn FnMut(&ScalarValue) -> bool,
) -> bool {
    for column in range.start().column()..range.end_exclusive().column() {
        let address = CellAddress::new(range.sheet_id(), CellCoordinate::new(row, column));
        let value = read_cell(address, canonical, values)
            .unwrap_or(ScalarValue::Error(SpreadsheetError::Reference));
        if !visitor(&value) {
            return false;
        }
    }
    true
}

fn visit_range_cell(
    address: CellAddress,
    content: &CellContent,
    values: &BTreeMap<CellAddress, ScalarValue>,
    visitor: &mut dyn FnMut(&ScalarValue) -> bool,
) -> bool {
    if let Some(value) = values.get(&address) {
        return visitor(value);
    }
    if matches!(content, CellContent::Formula { .. }) {
        let value = ScalarValue::Error(SpreadsheetError::Calculation);
        visitor(&value);
        return false;
    }
    true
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
