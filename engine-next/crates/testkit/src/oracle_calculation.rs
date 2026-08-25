//! Independent eager full-rebuild calculation used by the command oracle.

use std::collections::{BTreeMap, BTreeSet};
use std::num::NonZeroU128;
use std::sync::Arc;

use msheet_next_formula::{
    BindingEnvironment, FormulaDependency, FormulaFunctionId, FormulaLookupName, FormulaNodeId,
    FormulaPlacement, FormulaPreparationError, FormulaPreparer, PreparationEnvironment,
    PreparedFormula, PreparedFormulaEvaluator,
};
use msheet_next_semantics::{
    CellAddress, DefinedNameId, NameBindingSymbolId, ReadIdentity, RuntimeId, ScalarValue, SheetId,
    SpreadsheetError, UnresolvedSheetSymbolId, WorkbookVersionId,
};
use msheet_next_workbook::{CellContent, Worksheet};

pub(crate) fn recalculate(
    sheets: &[Worksheet],
    cells: &BTreeMap<CellAddress, CellContent>,
) -> Result<BTreeMap<CellAddress, ScalarValue>, FormulaPreparationError> {
    let programs = prepare_all(sheets, cells)?;
    let dependencies = formula_dependencies(&programs);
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
        evaluate(address, &programs, sheets, cells, &mut values);
        for dependent in dependents.remove(&address).unwrap_or_default() {
            let Some(count) = pending.get_mut(&dependent) else {
                continue;
            };
            *count = count.saturating_sub(1);
            if *count == 0 {
                ready.insert(dependent);
            }
        }
        pending.remove(&address);
    }
    for address in pending.keys() {
        values.insert(
            *address,
            ScalarValue::Error(SpreadsheetError::CircularReference),
        );
    }
    Ok(values)
}

fn prepare_all(
    sheets: &[Worksheet],
    cells: &BTreeMap<CellAddress, CellContent>,
) -> Result<BTreeMap<CellAddress, PreparedFormula>, FormulaPreparationError> {
    let environment = OracleEnvironment { sheets };
    let mut programs = BTreeMap::new();
    for (address, content) in cells {
        let Some((canonical, _)) = content.as_formula() else {
            continue;
        };
        let placement = FormulaPlacement::new(address.sheet_id(), address.coordinate());
        let prepared =
            FormulaPreparer::prepare(Arc::new(canonical.clone()), placement, &environment)?;
        programs.insert(*address, prepared);
    }
    Ok(programs)
}

fn formula_dependencies(
    programs: &BTreeMap<CellAddress, PreparedFormula>,
) -> BTreeMap<CellAddress, Vec<CellAddress>> {
    programs
        .iter()
        .map(|(address, program)| {
            let dependencies = program
                .dependencies()
                .iter()
                .filter_map(|dependency| match dependency {
                    FormulaDependency::Cell(target) if programs.contains_key(target) => {
                        Some(*target)
                    }
                    FormulaDependency::Cell(_)
                    | FormulaDependency::DefinedName(_)
                    | FormulaDependency::UnresolvedSheet(_)
                    | FormulaDependency::UnresolvedName(_) => None,
                })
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
    programs: &BTreeMap<CellAddress, PreparedFormula>,
    sheets: &[Worksheet],
    cells: &BTreeMap<CellAddress, CellContent>,
    values: &mut BTreeMap<CellAddress, ScalarValue>,
) {
    let Some(program) = programs.get(&address) else {
        return;
    };
    let value = PreparedFormulaEvaluator::evaluate(program, |target| {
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

impl PreparationEnvironment for OracleEnvironment<'_> {
    fn read_identity(&self) -> ReadIdentity {
        ReadIdentity::new(
            RuntimeId::from_non_zero(NonZeroU128::MIN),
            WorkbookVersionId::from_non_zero(NonZeroU128::MIN),
        )
    }

    fn unresolved_sheet_symbol(
        &self,
        node_id: FormulaNodeId,
        _placement: FormulaPlacement,
        _name: &FormulaLookupName,
    ) -> UnresolvedSheetSymbolId {
        UnresolvedSheetSymbolId::from_non_zero(node_token(node_id))
    }

    fn unresolved_name_symbol(
        &self,
        node_id: FormulaNodeId,
        _placement: FormulaPlacement,
        _name: &FormulaLookupName,
    ) -> NameBindingSymbolId {
        NameBindingSymbolId::from_non_zero(node_token(node_id))
    }
}

fn node_token(node_id: FormulaNodeId) -> NonZeroU128 {
    let token = u128::try_from(node_id.index())
        .unwrap_or(u128::MAX)
        .saturating_add(1);
    NonZeroU128::new(token).unwrap_or(NonZeroU128::MIN)
}
