//! Immutable canonical, calculated, and published state.

use std::collections::BTreeMap;
use std::sync::Arc;

use msheet_next_formula::FormulaLookupName;
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, DefinedNameId, RuntimeId, ScalarValue, SheetId,
    WorkbookSemanticSettings, WorkbookVersionId,
};

use crate::dependency::DependencyIndex;
use crate::revision::RuntimeBinding;
use crate::{CellContent, DefinedName, DefinedNameScope, Worksheet};

/// Authored and durable workbook meaning implemented by this milestone.
#[derive(Clone, Debug, PartialEq)]
pub struct CanonicalWorkbook {
    settings: WorkbookSemanticSettings,
    sheet_order: Arc<Vec<SheetId>>,
    sheets: Vec<Worksheet>,
    defined_names: Arc<Vec<DefinedName>>,
}

impl CanonicalWorkbook {
    /// Constructs a canonical workbook with its required initial worksheet.
    #[must_use]
    pub fn new(settings: WorkbookSemanticSettings, initial_sheet: Worksheet) -> Self {
        Self {
            settings,
            sheet_order: Arc::new(vec![initial_sheet.id()]),
            sheets: vec![initial_sheet],
            defined_names: Arc::new(Vec::new()),
        }
    }

    /// Returns the concrete workbook semantic settings.
    #[must_use]
    pub const fn settings(&self) -> &WorkbookSemanticSettings {
        &self.settings
    }

    /// Returns worksheets in canonical workbook order.
    #[must_use]
    pub fn sheets(&self) -> &[Worksheet] {
        &self.sheets
    }

    /// Returns stable worksheet identities in canonical workbook order.
    #[must_use]
    pub fn sheet_order(&self) -> &[SheetId] {
        &self.sheet_order
    }

    /// Returns defined names in stable creation order.
    #[must_use]
    pub fn defined_names(&self) -> &[DefinedName] {
        &self.defined_names
    }

    /// Returns one defined name by stable identity.
    #[must_use]
    pub fn defined_name(&self, name_id: DefinedNameId) -> Option<&DefinedName> {
        self.defined_names.iter().find(|name| name.id() == name_id)
    }

    /// Returns a worksheet by stable identity.
    #[must_use]
    pub fn sheet(&self, sheet_id: msheet_next_semantics::SheetId) -> Option<&Worksheet> {
        self.sheets.iter().find(|sheet| sheet.id() == sheet_id)
    }

    pub(crate) fn sheet_mut(
        &mut self,
        sheet_id: msheet_next_semantics::SheetId,
    ) -> Option<&mut Worksheet> {
        self.sheets.iter_mut().find(|sheet| sheet.id() == sheet_id)
    }

    /// Returns canonical content at an address, or `None` when either the
    /// worksheet or sparse content entry is absent.
    #[must_use]
    pub fn cell(&self, address: CellAddress) -> Option<&CellContent> {
        self.sheet(address.sheet_id())?.cell(address.coordinate())
    }

    pub(crate) fn push_sheet(&mut self, sheet: Worksheet) {
        Arc::make_mut(&mut self.sheet_order).push(sheet.id());
        self.sheets.push(sheet);
        debug_assert_eq!(self.sheet_order.len(), self.sheets.len());
    }

    pub(crate) fn remove_sheet(
        &mut self,
        sheet_id: msheet_next_semantics::SheetId,
    ) -> Option<Worksheet> {
        let index = self
            .sheets
            .iter()
            .position(|sheet| sheet.id() == sheet_id)?;
        let removed = self.sheets.remove(index);
        Arc::make_mut(&mut self.sheet_order).remove(index);
        debug_assert_eq!(self.sheet_order.len(), self.sheets.len());
        Some(removed)
    }

    pub(crate) fn push_defined_name(&mut self, name: DefinedName) {
        Arc::make_mut(&mut self.defined_names).push(name);
    }

    pub(crate) fn defined_name_mut(&mut self, name_id: DefinedNameId) -> Option<&mut DefinedName> {
        Arc::make_mut(&mut self.defined_names)
            .iter_mut()
            .find(|name| name.id() == name_id)
    }

    pub(crate) fn remove_defined_name(&mut self, name_id: DefinedNameId) -> Option<DefinedName> {
        let index = self
            .defined_names
            .iter()
            .position(|name| name.id() == name_id)?;
        Some(Arc::make_mut(&mut self.defined_names).remove(index))
    }

    pub(crate) fn remove_worksheet_names(&mut self, sheet_id: SheetId) -> Vec<DefinedNameId> {
        let removed = self
            .defined_names
            .iter()
            .filter(|name| name.scope() == DefinedNameScope::Worksheet(sheet_id))
            .map(DefinedName::id)
            .collect::<Vec<_>>();
        Arc::make_mut(&mut self.defined_names)
            .retain(|name| name.scope() != DefinedNameScope::Worksheet(sheet_id));
        removed
    }

    pub(crate) fn resolve_workbook_name(&self, lookup: &FormulaLookupName) -> Option<&DefinedName> {
        self.defined_names.iter().find(|name| {
            name.scope() == DefinedNameScope::Workbook && name.name().lookup_key() == lookup
        })
    }

    pub(crate) fn resolve_worksheet_name(
        &self,
        sheet_id: SheetId,
        lookup: &FormulaLookupName,
    ) -> Option<&DefinedName> {
        self.defined_names.iter().find(|name| {
            name.scope() == DefinedNameScope::Worksheet(sheet_id)
                && name.name().lookup_key() == lookup
        })
    }

    #[cfg(test)]
    pub(crate) fn shares_sheet_order_with(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.sheet_order, &other.sheet_order)
    }
}

/// Immutable calculated results and epoch for one exact canonical version.
#[derive(Clone, Debug, PartialEq)]
pub struct CalculationSnapshot {
    version_id: WorkbookVersionId,
    epoch: CalculationEpoch,
    values: BTreeMap<CellAddress, ScalarValue>,
}

impl CalculationSnapshot {
    pub(crate) fn new(
        version_id: WorkbookVersionId,
        epoch: CalculationEpoch,
        values: BTreeMap<CellAddress, ScalarValue>,
    ) -> Self {
        Self {
            version_id,
            epoch,
            values,
        }
    }

    /// Returns the exact workbook version matched by this snapshot.
    #[must_use]
    pub const fn version_id(&self) -> WorkbookVersionId {
        self.version_id
    }

    /// Returns the calculation epoch restored with this snapshot.
    #[must_use]
    pub const fn epoch(&self) -> &CalculationEpoch {
        &self.epoch
    }

    /// Returns the calculated scalar at an address. An absent entry means the
    /// canonical cell has no content.
    #[must_use]
    pub fn cell_value(&self, address: CellAddress) -> Option<&ScalarValue> {
        self.values.get(&address)
    }

    pub(crate) fn addresses(&self) -> impl Iterator<Item = CellAddress> + '_ {
        self.values.keys().copied()
    }
}

#[derive(Debug)]
pub(crate) struct PublishedVersionData {
    pub(crate) runtime: RuntimeBinding,
    pub(crate) id: WorkbookVersionId,
    pub(crate) canonical: Arc<CanonicalWorkbook>,
    pub(crate) calculation: Arc<CalculationSnapshot>,
    pub(crate) dependencies: DependencyIndex,
}

/// Shared immutable handle to one exact published workbook version.
#[derive(Clone, Debug)]
pub struct WorkbookVersion {
    pub(crate) data: Arc<PublishedVersionData>,
}

impl WorkbookVersion {
    pub(crate) fn new(
        runtime: RuntimeBinding,
        id: WorkbookVersionId,
        canonical: Arc<CanonicalWorkbook>,
        calculation: Arc<CalculationSnapshot>,
        dependencies: DependencyIndex,
    ) -> Self {
        Self {
            data: Arc::new(PublishedVersionData {
                runtime,
                id,
                canonical,
                calculation,
                dependencies,
            }),
        }
    }

    /// Returns this immutable version's identity.
    #[must_use]
    pub fn id(&self) -> WorkbookVersionId {
        self.data.id
    }

    /// Returns the diagnostic and transport identity supplied for the runtime
    /// that issued this retained version handle.
    ///
    /// Equal IDs do not make handles from separately constructed engines
    /// interchangeable.
    #[must_use]
    pub fn runtime_id(&self) -> RuntimeId {
        self.data.runtime.runtime_id()
    }

    /// Returns the canonical workbook paired with this version.
    #[must_use]
    pub fn canonical(&self) -> &CanonicalWorkbook {
        &self.data.canonical
    }

    /// Returns the calculated snapshot paired with this version.
    #[must_use]
    pub fn calculation(&self) -> &CalculationSnapshot {
        &self.data.calculation
    }

    /// Returns exact direct-cell precedents rebuilt for this version.
    #[must_use]
    pub fn precedents(&self, address: CellAddress) -> &[CellAddress] {
        self.data.dependencies.precedents(address)
    }

    /// Returns exact direct-cell dependents rebuilt for this version.
    #[must_use]
    pub fn dependents(&self, address: CellAddress) -> &[CellAddress] {
        self.data.dependencies.dependents(address)
    }

    /// Returns the number of formula cells rebuilt for this version.
    #[must_use]
    pub fn formula_count(&self) -> usize {
        self.data.dependencies.formula_count()
    }

    pub(crate) fn canonical_arc(&self) -> Arc<CanonicalWorkbook> {
        Arc::clone(&self.data.canonical)
    }

    pub(crate) fn belongs_to(&self, runtime: &RuntimeBinding) -> bool {
        self.data.runtime.is_same_instance(runtime)
    }
}

#[cfg(test)]
mod tests {
    use msheet_next_semantics::{
        CellCoordinate, DateOrder, DateSystem, LocaleId, ScalarValue, SemanticContractVersion,
        SheetId, WorkbookSemanticSettings,
    };

    use crate::{CanonicalWorkbook, SheetName, Worksheet};

    fn settings() -> WorkbookSemanticSettings {
        WorkbookSemanticSettings::new(
            SemanticContractVersion::MsheetFormulaV1,
            DateSystem::Excel1900,
            LocaleId::new("en-US").expect("fixture locale is valid"),
            DateOrder::MonthDayYear,
        )
    }

    fn sheet(token: u128, name: &str) -> Worksheet {
        Worksheet::new(
            SheetId::new(token).expect("fixture identity is non-zero"),
            SheetName::from_normalized(name).expect("fixture name is valid"),
        )
    }

    #[test]
    fn one_cell_edit_shares_order_and_unaffected_worksheets() {
        let mut base = CanonicalWorkbook::new(settings(), sheet(1, "sheet1"));
        base.push_sheet(sheet(2, "sheet2"));
        let mut candidate = base.clone();
        candidate
            .sheet_mut(SheetId::new(1).expect("fixture identity is non-zero"))
            .expect("fixture sheet exists")
            .set_literal(CellCoordinate::new(3, 4), ScalarValue::Blank);

        assert!(base.shares_sheet_order_with(&candidate));
        assert_eq!(base.sheet_order(), candidate.sheet_order());
        assert!(
            !base.sheets()[0].shares_storage_with(&candidate.sheets()[0]),
            "the edited worksheet must become private"
        );
        assert!(
            base.sheets()[1].shares_storage_with(&candidate.sheets()[1]),
            "the unaffected worksheet must remain shared"
        );
    }
}
