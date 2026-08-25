//! Immutable canonical, calculated, and published state.

use std::collections::BTreeMap;
use std::sync::Arc;

use msheet_next_formula::ReferenceFreeFormulaEvaluator;
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, RuntimeId, ScalarValue, SheetId, SpreadsheetError,
    WorkbookSemanticSettings, WorkbookVersionId,
};

use crate::{CellContent, SheetName, Worksheet};

/// Authored and durable workbook meaning implemented by this milestone.
#[derive(Clone, Debug, PartialEq)]
pub struct CanonicalWorkbook {
    settings: WorkbookSemanticSettings,
    sheet_order: Arc<Vec<SheetId>>,
    sheets: Vec<Worksheet>,
}

impl CanonicalWorkbook {
    /// Constructs a canonical workbook with its required initial worksheet.
    #[must_use]
    pub fn new(settings: WorkbookSemanticSettings, initial_sheet: Worksheet) -> Self {
        Self {
            settings,
            sheet_order: Arc::new(vec![initial_sheet.id()]),
            sheets: vec![initial_sheet],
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

    /// Returns a worksheet by stable identity.
    #[must_use]
    pub fn sheet(&self, sheet_id: msheet_next_semantics::SheetId) -> Option<&Worksheet> {
        self.sheets.iter().find(|sheet| sheet.id() == sheet_id)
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

    pub(crate) fn rename_sheet(
        &mut self,
        sheet_id: msheet_next_semantics::SheetId,
        name: SheetName,
    ) {
        if let Some(sheet) = self.sheets.iter_mut().find(|sheet| sheet.id() == sheet_id) {
            sheet.rename(name);
        }
    }

    pub(crate) fn remove_sheet(&mut self, sheet_id: msheet_next_semantics::SheetId) {
        if let Some(index) = self.sheets.iter().position(|sheet| sheet.id() == sheet_id) {
            self.sheets.remove(index);
            Arc::make_mut(&mut self.sheet_order).remove(index);
            debug_assert_eq!(self.sheet_order.len(), self.sheets.len());
        }
    }

    pub(crate) fn set_cell_literal(&mut self, address: CellAddress, value: ScalarValue) {
        if let Some(sheet) = self
            .sheets
            .iter_mut()
            .find(|sheet| sheet.id() == address.sheet_id())
        {
            sheet.set_literal(address.coordinate(), value);
        }
    }

    pub(crate) fn set_cell_content(&mut self, address: CellAddress, content: CellContent) {
        if let Some(sheet) = self
            .sheets
            .iter_mut()
            .find(|sheet| sheet.id() == address.sheet_id())
        {
            sheet.set_content(address.coordinate(), content);
        }
    }

    pub(crate) fn clear_cell(&mut self, address: CellAddress) {
        if let Some(sheet) = self
            .sheets
            .iter_mut()
            .find(|sheet| sheet.id() == address.sheet_id())
        {
            sheet.clear_cell(address.coordinate());
        }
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
    pub(crate) fn calculate(
        version_id: WorkbookVersionId,
        epoch: CalculationEpoch,
        canonical: &CanonicalWorkbook,
    ) -> Self {
        let values = canonical
            .sheets()
            .iter()
            .flat_map(|sheet| {
                sheet.cells().iter().map(move |(coordinate, content)| {
                    (
                        CellAddress::new(sheet.id(), *coordinate),
                        calculate_cell(content),
                    )
                })
            })
            .collect();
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
}

fn calculate_cell(content: &CellContent) -> ScalarValue {
    match content {
        CellContent::Literal(value) => value.clone(),
        CellContent::Formula { canonical, .. } => {
            match ReferenceFreeFormulaEvaluator::evaluate(canonical) {
                Ok(value) => value,
                Err(_) => ScalarValue::Error(SpreadsheetError::Calculation),
            }
        }
    }
}

#[derive(Debug)]
pub(crate) struct PublishedVersionData {
    pub(crate) id: WorkbookVersionId,
    pub(crate) canonical: Arc<CanonicalWorkbook>,
    pub(crate) calculation: Arc<CalculationSnapshot>,
}

/// Shared immutable handle to one exact published workbook version.
#[derive(Clone, Debug)]
pub struct WorkbookVersion {
    pub(crate) data: Arc<PublishedVersionData>,
}

impl WorkbookVersion {
    pub(crate) fn new(
        id: WorkbookVersionId,
        canonical: Arc<CanonicalWorkbook>,
        calculation: Arc<CalculationSnapshot>,
    ) -> Self {
        Self {
            data: Arc::new(PublishedVersionData {
                id,
                canonical,
                calculation,
            }),
        }
    }

    /// Returns this immutable version's identity.
    #[must_use]
    pub fn id(&self) -> WorkbookVersionId {
        self.data.id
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

    pub(crate) fn canonical_arc(&self) -> Arc<CanonicalWorkbook> {
        Arc::clone(&self.data.canonical)
    }
}

#[derive(Debug)]
pub(crate) struct PreparedRuntime {
    runtime_id: RuntimeId,
    version_id: WorkbookVersionId,
}

impl PreparedRuntime {
    pub(crate) const fn new(runtime_id: RuntimeId, version_id: WorkbookVersionId) -> Self {
        Self {
            runtime_id,
            version_id,
        }
    }

    pub(crate) const fn runtime_id(&self) -> RuntimeId {
        self.runtime_id
    }

    pub(crate) const fn version_id(&self) -> WorkbookVersionId {
        self.version_id
    }
}

#[cfg(test)]
mod tests {
    use msheet_next_semantics::{
        CellAddress, CellCoordinate, DateOrder, DateSystem, LocaleId, ScalarValue,
        SemanticContractVersion, SheetId, WorkbookSemanticSettings,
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
        candidate.set_cell_literal(
            CellAddress::new(
                SheetId::new(1).expect("fixture identity is non-zero"),
                CellCoordinate::new(3, 4),
            ),
            ScalarValue::Blank,
        );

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
