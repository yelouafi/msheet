//! Independent eager full-rebuild calculation used by the command oracle.

use std::collections::{BTreeMap, BTreeSet};

use msheet_next_formula::{
    DirectCellFormulaEvaluator, DirectCellFormulaResolver, DirectReferenceEnvironment,
    FormulaLookupName, ResolvedCellReferences,
};
use msheet_next_semantics::{CellAddress, DefinedNameId, ScalarValue, SheetId, SpreadsheetError};
use msheet_next_workbook::{CellContent, DefinedName, DefinedNameScope, Worksheet};

pub(crate) fn recalculate(
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
    cells: &BTreeMap<CellAddress, CellContent>,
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
    while let Some(address) = ready.pop_first() {
        evaluate(address, &resolved, sheets, cells, &mut values);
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
                DirectCellFormulaResolver::resolve_with_names(formula, *address, &environment),
            ))
        })
        .collect()
}

struct OracleReferenceEnvironment<'candidate> {
    sheets: &'candidate [Worksheet],
    defined_names: &'candidate [DefinedName],
}

impl DirectReferenceEnvironment for OracleReferenceEnvironment<'_> {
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
    sheets: &[Worksheet],
    cells: &BTreeMap<CellAddress, CellContent>,
    values: &mut BTreeMap<CellAddress, ScalarValue>,
) {
    let Some((formula, _)) = cells.get(&address).and_then(CellContent::as_formula) else {
        return;
    };
    let Some(references) = resolved.get(&address) else {
        return;
    };
    let value = DirectCellFormulaEvaluator::evaluate(formula, references, |target| {
        read_cell(target, sheets, cells, values)
    });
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
