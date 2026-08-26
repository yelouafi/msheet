//! Independent eager full-rebuild calculation used by the command oracle.

use std::collections::{BTreeMap, BTreeSet};

use msheet_next_formula::{
    FormulaLookupName, FormulaNodeId, ReferenceKernelEnvironment, ReferenceKernelFormulaEvaluator,
    ReferenceKernelFormulaResolver, ResolvedCellReferences,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, DefinedNameId, DeterministicRandomSeed, ScalarValue, SheetId,
    SpreadsheetError, SpreadsheetNumber,
};
use msheet_next_workbook::{CellContent, DefinedName, DefinedNameScope, Worksheet};

pub(crate) fn recalculate(
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
    cells: &BTreeMap<CellAddress, CellContent>,
    epoch: &CalculationEpoch,
) -> BTreeMap<CellAddress, ScalarValue> {
    let resolved = resolve_all(sheets, defined_names, cells);
    let dependencies = formula_dependencies(&resolved);
    let mut dependents = reverse_dependencies(&dependencies);
    let mut pending = dependencies
        .iter()
        .map(|(address, values)| (*address, values.len()))
        .collect::<BTreeMap<_, _>>();
    let mut ready = pending
        .iter()
        .filter_map(|(address, count)| (*count == 0).then_some(*address))
        .collect::<BTreeSet<_>>();
    let mut values = literal_values(cells);
    let workbook = OracleWorkbookView { sheets, cells };
    while let Some(address) = ready.pop_first() {
        evaluate(
            address,
            &resolved,
            epoch.random_seed(),
            workbook,
            &mut values,
        );
        release_dependents(address, &mut dependents, &mut pending, &mut ready);
        pending.remove(&address);
    }
    for address in pending.keys() {
        values.insert(
            *address,
            ScalarValue::Error(SpreadsheetError::CircularReference),
        );
    }
    values
}

#[derive(Clone, Copy)]
struct OracleWorkbookView<'workbook> {
    sheets: &'workbook [Worksheet],
    cells: &'workbook BTreeMap<CellAddress, CellContent>,
}

fn random_unit_interval(
    seed: DeterministicRandomSeed,
    address: CellAddress,
    node_id: FormulaNodeId,
    draw_index: u64,
) -> Option<f64> {
    let mut state = 0x6a09_e667_f3bc_c909_u64;
    let mut word = 0_u64;
    let mut shift = 0_u32;
    for byte in seed.bytes() {
        word |= u64::from(byte) << shift;
        shift += 8;
        if shift == u64::BITS {
            state = oracle_mix(state ^ word);
            word = 0;
            shift = 0;
        }
    }
    state = oracle_mix(state ^ 0x5241_4e44_2d76_3100);
    let sheet_token = address.sheet_id().token();
    let sheet_low = u64::try_from(sheet_token & u128::from(u64::MAX)).ok()?;
    let sheet_high = u64::try_from(sheet_token >> u64::BITS).ok()?;
    state = oracle_mix(state ^ sheet_low);
    state = oracle_mix(state ^ sheet_high);
    let coordinate = address.coordinate();
    let packed_coordinate =
        (u64::from(coordinate.row()) << u32::BITS) | u64::from(coordinate.column());
    state = oracle_mix(state ^ packed_coordinate);
    state = oracle_mix(state ^ u64::try_from(node_id.index()).ok()?);
    state = oracle_mix(state ^ draw_index);
    let significand = state >> 11;
    #[allow(
        clippy::cast_precision_loss,
        reason = "the shifted integer has at most 53 bits and is exactly representable as f64"
    )]
    Some(significand as f64 / 9_007_199_254_740_992.0)
}

const fn oracle_mix(mut value: u64) -> u64 {
    value = (value ^ (value >> 30)).wrapping_mul(0xbf58_476d_1ce4_e5b9);
    value = (value ^ (value >> 27)).wrapping_mul(0x94d0_49bb_1331_11eb);
    value ^ (value >> 31)
}

fn resolve_all(
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
    cells: &BTreeMap<CellAddress, CellContent>,
) -> BTreeMap<CellAddress, ResolvedCellReferences> {
    let environment = OracleReferenceEnvironment {
        sheets,
        defined_names,
    };
    cells
        .iter()
        .filter_map(|(address, content)| {
            let (formula, _) = content.as_formula()?;
            Some((
                *address,
                ReferenceKernelFormulaResolver::resolve(formula, *address, &environment),
            ))
        })
        .collect()
}

struct OracleReferenceEnvironment<'candidate> {
    sheets: &'candidate [Worksheet],
    defined_names: &'candidate [DefinedName],
}

impl ReferenceKernelEnvironment for OracleReferenceEnvironment<'_> {
    fn contains_sheet(&self, sheet_id: SheetId) -> bool {
        self.sheets.iter().any(|sheet| sheet.id() == sheet_id)
    }

    fn resolve_explicit_name(&self, name_id: DefinedNameId) -> Option<CellAddress> {
        self.defined_names
            .iter()
            .find(|definition| definition.id() == name_id)
            .map(DefinedName::target)
    }

    fn resolve_contextual_name(
        &self,
        sheet_id: SheetId,
        name: &FormulaLookupName,
    ) -> Option<CellAddress> {
        self.defined_names
            .iter()
            .find(|definition| {
                definition.scope() == DefinedNameScope::Worksheet(sheet_id)
                    && definition.name().lookup_key() == name
            })
            .or_else(|| {
                self.defined_names.iter().find(|definition| {
                    definition.scope() == DefinedNameScope::Workbook
                        && definition.name().lookup_key() == name
                })
            })
            .map(DefinedName::target)
    }
}

fn formula_dependencies(
    resolved: &BTreeMap<CellAddress, ResolvedCellReferences>,
) -> BTreeMap<CellAddress, Vec<CellAddress>> {
    resolved
        .iter()
        .map(|(address, references)| {
            let dependencies = references
                .resolved_cells()
                .filter(|target| resolved.contains_key(target))
                .collect();
            (*address, dependencies)
        })
        .collect()
}

fn reverse_dependencies(
    dependencies: &BTreeMap<CellAddress, Vec<CellAddress>>,
) -> BTreeMap<CellAddress, Vec<CellAddress>> {
    let mut reverse = BTreeMap::<CellAddress, Vec<CellAddress>>::new();
    for (dependent, precedents) in dependencies {
        for precedent in precedents {
            reverse.entry(*precedent).or_default().push(*dependent);
        }
    }
    reverse
}

fn release_dependents(
    address: CellAddress,
    dependents: &mut BTreeMap<CellAddress, Vec<CellAddress>>,
    pending: &mut BTreeMap<CellAddress, usize>,
    ready: &mut BTreeSet<CellAddress>,
) {
    for dependent in dependents.remove(&address).unwrap_or_default() {
        let Some(count) = pending.get_mut(&dependent) else {
            continue;
        };
        *count = count.saturating_sub(1);
        if *count == 0 {
            ready.insert(dependent);
        }
    }
}

fn literal_values(
    cells: &BTreeMap<CellAddress, CellContent>,
) -> BTreeMap<CellAddress, ScalarValue> {
    cells
        .iter()
        .filter_map(|(address, content)| {
            content.as_literal().map(|value| (*address, value.clone()))
        })
        .collect()
}

fn evaluate(
    address: CellAddress,
    resolved: &BTreeMap<CellAddress, ResolvedCellReferences>,
    random_seed: DeterministicRandomSeed,
    workbook: OracleWorkbookView<'_>,
    values: &mut BTreeMap<CellAddress, ScalarValue>,
) {
    let Some((formula, _)) = workbook
        .cells
        .get(&address)
        .and_then(CellContent::as_formula)
    else {
        return;
    };
    let Some(references) = resolved.get(&address) else {
        return;
    };
    let value = ReferenceKernelFormulaEvaluator::evaluate(
        formula,
        references,
        |target| read_cell(target, workbook.sheets, workbook.cells, values),
        |node_id| {
            let value = random_unit_interval(random_seed, address, node_id, 0)?;
            SpreadsheetNumber::new(value).map(ScalarValue::Number)
        },
    );
    values.insert(address, value);
}

fn read_cell(
    address: CellAddress,
    sheets: &[Worksheet],
    cells: &BTreeMap<CellAddress, CellContent>,
    values: &BTreeMap<CellAddress, ScalarValue>,
) -> Option<ScalarValue> {
    sheets
        .iter()
        .any(|sheet| sheet.id() == address.sheet_id())
        .then_some(())?;
    if let Some(value) = values.get(&address) {
        return Some(value.clone());
    }
    match cells.get(&address) {
        None => Some(ScalarValue::Blank),
        Some(CellContent::Literal(value)) => Some(value.clone()),
        Some(CellContent::Formula { .. }) => {
            Some(ScalarValue::Error(SpreadsheetError::Calculation))
        }
    }
}
