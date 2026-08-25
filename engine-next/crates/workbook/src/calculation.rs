//! Full candidate-time preparation, dependency rebuild, and recalculation.

use std::collections::BTreeMap;
use std::num::NonZeroU128;
use std::sync::Arc;

use msheet_next_formula::{
    BindingEnvironment, FormulaFunctionId, FormulaLookupName, FormulaNodeId, FormulaPlacement,
    FormulaPreparationError, FormulaPreparer, PreparationEnvironment, PreparedFormula,
    PreparedFormulaEvaluator,
};
use msheet_next_semantics::{
    CellAddress, DefinedNameId, NameBindingSymbolId, ReadIdentity, RuntimeId, ScalarValue, SheetId,
    SpreadsheetError, UnresolvedSheetSymbolId, WorkbookVersionId,
};

use crate::CellContent;
use crate::dependency::DependencyIndex;
use crate::state::{CalculationSnapshot, CanonicalWorkbook, PreparedRuntime};

pub(crate) fn rebuild(
    runtime_id: RuntimeId,
    version_id: WorkbookVersionId,
    epoch: msheet_next_semantics::CalculationEpoch,
    canonical: &CanonicalWorkbook,
) -> Result<(CalculationSnapshot, PreparedRuntime), FormulaPreparationError> {
    let programs = prepare_all(runtime_id, version_id, canonical)?;
    let dependencies = DependencyIndex::rebuild(&programs);
    let groups = dependencies.evaluation_groups(&programs);
    let mut values = literal_values(canonical);
    for group in groups {
        if group.cyclic {
            for address in group.cells {
                values.insert(
                    address,
                    ScalarValue::Error(SpreadsheetError::CircularReference),
                );
            }
        } else {
            evaluate_group(&group.cells, &programs, canonical, &mut values);
        }
    }
    let snapshot = CalculationSnapshot::new(version_id, epoch, values);
    let runtime = PreparedRuntime::new(runtime_id, version_id, programs, dependencies);
    Ok((snapshot, runtime))
}

fn prepare_all(
    runtime_id: RuntimeId,
    version_id: WorkbookVersionId,
    canonical: &CanonicalWorkbook,
) -> Result<BTreeMap<CellAddress, PreparedFormula>, FormulaPreparationError> {
    let read_identity = ReadIdentity::new(runtime_id, version_id);
    let formulas = canonical.sheets().iter().flat_map(|sheet| {
        sheet
            .cells()
            .iter()
            .filter_map(move |(coordinate, content)| {
                content
                    .as_formula()
                    .map(|(formula, _)| (CellAddress::new(sheet.id(), *coordinate), formula))
            })
    });
    let mut programs = BTreeMap::new();
    for (ordinal, (address, formula)) in formulas.enumerate() {
        let environment = RebuildEnvironment {
            canonical,
            read_identity,
            formula_ordinal: ordinal,
        };
        let placement = FormulaPlacement::new(address.sheet_id(), address.coordinate());
        let prepared =
            FormulaPreparer::prepare(Arc::new(formula.clone()), placement, &environment)?;
        programs.insert(address, prepared);
    }
    Ok(programs)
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

fn evaluate_group(
    cells: &[CellAddress],
    programs: &BTreeMap<CellAddress, PreparedFormula>,
    canonical: &CanonicalWorkbook,
    values: &mut BTreeMap<CellAddress, ScalarValue>,
) {
    for address in cells {
        let Some(program) = programs.get(address) else {
            continue;
        };
        let value = PreparedFormulaEvaluator::evaluate(program, |target| {
            read_cell(target, canonical, values)
        });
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

struct RebuildEnvironment<'workbook> {
    canonical: &'workbook CanonicalWorkbook,
    read_identity: ReadIdentity,
    formula_ordinal: usize,
}

impl BindingEnvironment for RebuildEnvironment<'_> {
    fn semantic_contract(&self) -> msheet_next_semantics::SemanticContractVersion {
        self.canonical.settings().contract()
    }

    fn contains_sheet(&self, sheet_id: SheetId) -> bool {
        self.canonical.sheet(sheet_id).is_some()
    }

    fn resolve_sheet(&self, name: &FormulaLookupName) -> Option<SheetId> {
        self.canonical
            .sheets()
            .iter()
            .find(|sheet| sheet.name().lookup_key() == name)
            .map(crate::Worksheet::id)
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

impl PreparationEnvironment for RebuildEnvironment<'_> {
    fn read_identity(&self) -> ReadIdentity {
        self.read_identity
    }

    fn unresolved_sheet_symbol(
        &self,
        node_id: FormulaNodeId,
        _placement: FormulaPlacement,
        _name: &FormulaLookupName,
    ) -> UnresolvedSheetSymbolId {
        UnresolvedSheetSymbolId::from_non_zero(symbol_token(self.formula_ordinal, node_id))
    }

    fn unresolved_name_symbol(
        &self,
        node_id: FormulaNodeId,
        _placement: FormulaPlacement,
        _name: &FormulaLookupName,
    ) -> NameBindingSymbolId {
        NameBindingSymbolId::from_non_zero(symbol_token(self.formula_ordinal, node_id))
    }
}

fn symbol_token(formula_ordinal: usize, node_id: FormulaNodeId) -> NonZeroU128 {
    let ordinal = u128::try_from(formula_ordinal).unwrap_or(u128::MAX >> 64);
    let node = u128::try_from(node_id.index()).unwrap_or(u128::from(u64::MAX));
    let token = ((ordinal.saturating_add(1)) << 64) | node.saturating_add(1);
    NonZeroU128::new(token).unwrap_or(NonZeroU128::MIN)
}
