//! Independent eager full-rebuild calculation used by the command oracle.

use std::collections::{BTreeMap, BTreeSet};

use msheet_next_formula::{
    BindingEnvironment, DirectCellFormulaEvaluator, DirectCellFormulaResolver, FormulaFunctionId,
    FormulaLookupName, ResolvedCellReferences,
};
use msheet_next_semantics::{CellAddress, DefinedNameId, ScalarValue, SheetId, SpreadsheetError};
use msheet_next_workbook::{CellContent, Worksheet};

pub(crate) fn recalculate(
    sheets: &[Worksheet],
    cells: &BTreeMap<CellAddress, CellContent>,
) -> BTreeMap<CellAddress, ScalarValue> {
    let environment = OracleEnvironment { sheets };
    let bindings = resolve_all(cells, &environment);
    let dependencies = formula_dependencies(&bindings);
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
        evaluate(address, &bindings, sheets, cells, &mut values);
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
    cells: &BTreeMap<CellAddress, CellContent>,
    environment: &OracleEnvironment<'_>,
) -> BTreeMap<CellAddress, ResolvedCellReferences> {
    cells
        .iter()
        .filter_map(|(address, content)| {
            let (formula, _) = content.as_formula()?;
            Some((
                *address,
                DirectCellFormulaResolver::resolve(formula, *address, environment),
            ))
        })
        .collect()
}

fn formula_dependencies(
    bindings: &BTreeMap<CellAddress, ResolvedCellReferences>,
) -> BTreeMap<CellAddress, Vec<CellAddress>> {
    bindings
        .iter()
        .map(|(address, references)| {
            let dependencies = references
                .resolved_cells()
                .filter(|target| bindings.contains_key(target))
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
    bindings: &BTreeMap<CellAddress, ResolvedCellReferences>,
    sheets: &[Worksheet],
    cells: &BTreeMap<CellAddress, CellContent>,
    values: &mut BTreeMap<CellAddress, ScalarValue>,
) {
    let Some((formula, _)) = cells.get(&address).and_then(CellContent::as_formula) else {
        return;
    };
    let Some(references) = bindings.get(&address) else {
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

struct OracleEnvironment<'sheets> {
    sheets: &'sheets [Worksheet],
}

impl BindingEnvironment for OracleEnvironment<'_> {
    fn semantic_contract(&self) -> msheet_next_semantics::SemanticContractVersion {
        msheet_next_semantics::SemanticContractVersion::MsheetFormulaV1
    }

    fn contains_sheet(&self, sheet_id: SheetId) -> bool {
        self.sheets.iter().any(|sheet| sheet.id() == sheet_id)
    }

    fn resolve_sheet(&self, name: &FormulaLookupName) -> Option<SheetId> {
        self.sheets
            .iter()
            .find(|sheet| sheet.name().lookup_key() == name)
            .map(Worksheet::id)
    }

    fn contains_defined_name(&self, _name_id: DefinedNameId) -> bool {
        false
    }

    fn resolve_workbook_name(&self, _name: &FormulaLookupName) -> Option<DefinedNameId> {
        None
    }

    fn resolve_worksheet_name(
        &self,
        _sheet_id: SheetId,
        _name: &FormulaLookupName,
    ) -> Option<DefinedNameId> {
        None
    }

    fn contains_function(&self, _function_id: FormulaFunctionId) -> bool {
        false
    }
}
