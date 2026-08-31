//! Immutable canonical, calculated, and published state.

use std::collections::BTreeMap;
use std::sync::Arc;

use msheet_next_formula::FormulaLookupName;
use msheet_next_semantics::{
    CalculatedValue, CalculationEpoch, CellAddress, CellRange, DefinedNameId, RuntimeId,
    ScalarValue, SheetId, TableId, WorkbookSemanticSettings, WorkbookVersionId,
};

use crate::dependency::DependencyIndex;
use crate::revision::RuntimeBinding;
use crate::spill::{SpillClaims, SpillFootprint, project_calculated_values};
use crate::{CellContent, DefinedName, DefinedNameScope, Table, Worksheet};

/// Authored and durable workbook meaning implemented by this milestone.
#[derive(Clone, Debug, PartialEq)]
pub struct CanonicalWorkbook {
    settings: WorkbookSemanticSettings,
    sheet_order: Arc<Vec<SheetId>>,
    sheets: Vec<Worksheet>,
    defined_names: Arc<Vec<DefinedName>>,
    tables: Arc<Vec<Table>>,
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
            tables: Arc::new(Vec::new()),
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

    pub(crate) fn sheets_mut(&mut self) -> &mut [Worksheet] {
        self.sheets.as_mut_slice()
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

    /// Returns tables in stable creation order.
    #[must_use]
    pub fn tables(&self) -> &[Table] {
        &self.tables
    }

    /// Returns one table by stable identity.
    #[must_use]
    pub fn table(&self, table_id: TableId) -> Option<&Table> {
        self.tables.iter().find(|table| table.id() == table_id)
    }

    pub(crate) fn defined_names_mut(&mut self) -> &mut [DefinedName] {
        Arc::make_mut(&mut self.defined_names).as_mut_slice()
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

    pub(crate) fn push_table(&mut self, table: Table) {
        Arc::make_mut(&mut self.tables).push(table);
    }

    pub(crate) fn table_mut(&mut self, table_id: TableId) -> Option<&mut Table> {
        Arc::make_mut(&mut self.tables)
            .iter_mut()
            .find(|table| table.id() == table_id)
    }

    pub(crate) fn remove_table(&mut self, table_id: TableId) -> Option<Table> {
        let index = self
            .tables
            .iter()
            .position(|table| table.id() == table_id)?;
        Some(Arc::make_mut(&mut self.tables).remove(index))
    }

    pub(crate) fn remove_sheet_tables(&mut self, sheet_id: SheetId) {
        Arc::make_mut(&mut self.tables).retain(|table| table.range().sheet_id() != sheet_id);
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

    pub(crate) fn remove_worksheet_names(&mut self, sheet_id: SheetId) {
        Arc::make_mut(&mut self.defined_names)
            .retain(|name| name.scope() != DefinedNameScope::Worksheet(sheet_id));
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
}

/// Immutable calculated results and epoch for one exact canonical version.
#[derive(Clone, Debug, PartialEq)]
pub struct CalculationSnapshot {
    version_id: WorkbookVersionId,
    epoch: CalculationEpoch,
    anchor_values: BTreeMap<CellAddress, CalculatedValue>,
    visible_values: BTreeMap<CellAddress, ScalarValue>,
    spill_footprints: BTreeMap<CellAddress, SpillFootprint>,
    spill_owners: BTreeMap<CellAddress, CellAddress>,
    spill_claim_order: Vec<CellAddress>,
}

impl CalculationSnapshot {
    pub(crate) fn new(
        version_id: WorkbookVersionId,
        epoch: CalculationEpoch,
        canonical: &CanonicalWorkbook,
        values: BTreeMap<CellAddress, CalculatedValue>,
        claims: &SpillClaims,
    ) -> Self {
        let projection = project_calculated_values(canonical, values, claims);
        Self {
            version_id,
            epoch,
            anchor_values: projection.anchors,
            visible_values: projection.visible,
            spill_footprints: projection.footprints,
            spill_owners: projection.owners,
            spill_claim_order: projection.claim_order,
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

    /// Returns the visible calculated scalar at an address.
    ///
    /// For a successful array result this returns the corresponding projected
    /// element at both its anchor and spill children. An absent entry means
    /// there is neither a canonical result nor a derived spill result.
    #[must_use]
    pub fn cell_value(&self, address: CellAddress) -> Option<&ScalarValue> {
        self.visible_values.get(&address)
    }

    /// Returns the scalar or array result owned by one canonical result
    /// address. Spill children do not own anchor values.
    #[must_use]
    pub fn anchor_value(&self, address: CellAddress) -> Option<&CalculatedValue> {
        self.anchor_values.get(&address)
    }

    /// Returns the successful derived spill footprint owned by an array
    /// anchor. Blocked arrays publish `#SPILL!` and have no footprint.
    #[must_use]
    pub fn spill_footprint(&self, anchor: CellAddress) -> Option<&SpillFootprint> {
        self.spill_footprints.get(&anchor)
    }

    /// Returns the array anchor owning a visible spill address, including when
    /// the supplied address is the anchor itself.
    #[must_use]
    pub fn spill_anchor(&self, address: CellAddress) -> Option<CellAddress> {
        self.spill_owners.get(&address).copied()
    }

    /// Returns whether an address is a derived child of an array anchor.
    #[must_use]
    pub fn is_spill_child(&self, address: CellAddress) -> bool {
        self.spill_anchor(address)
            .is_some_and(|anchor| anchor != address)
    }

    /// Returns successful array anchors in their retained arbitration order.
    ///
    /// This order is a calculation input for the next rebuild: currently
    /// successful incumbents are attempted before new contenders. It may
    /// therefore differ between snapshots whose current values and footprints
    /// are otherwise equal.
    #[must_use]
    pub fn spill_claim_order(&self) -> &[CellAddress] {
        &self.spill_claim_order
    }

    pub(crate) fn addresses(&self) -> impl Iterator<Item = CellAddress> + '_ {
        self.visible_values.keys().copied()
    }

    pub(crate) fn spill_anchors(&self) -> impl Iterator<Item = CellAddress> + '_ {
        self.spill_footprints.keys().copied()
    }

    pub(crate) fn spill_claims(&self) -> SpillClaims {
        SpillClaims::from_projection(self.spill_claim_order.clone(), &self.spill_owners)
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

    /// Returns bounded range precedents retained as descriptors for this formula.
    #[must_use]
    pub fn range_precedents(&self, address: CellAddress) -> &[CellRange] {
        self.data.dependencies.range_precedents(address)
    }

    /// Returns formulas whose retained range descriptors contain this address.
    #[must_use]
    pub fn range_dependents(&self, address: CellAddress) -> Vec<CellAddress> {
        self.data.dependencies.range_dependents(address)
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
mod tests;
