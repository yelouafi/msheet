//! Contracts for rebuild-local direct cell-reference resolution.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, BindingEnvironment, CanonicalCellReference, CanonicalFormula,
    CanonicalReference, CanonicalSheetReference, DirectCellFormulaResolver, FormulaFunctionId,
    FormulaIrVersion, FormulaLookupName, FormulaNode, FormulaNodeId, FormulaNodeKind,
    ResolvedCellTarget,
};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, DefinedNameId, SemanticContractVersion, SheetId,
};

struct TestEnvironment;

impl BindingEnvironment for TestEnvironment {
    fn semantic_contract(&self) -> SemanticContractVersion {
        SemanticContractVersion::MsheetFormulaV1
    }

    fn contains_sheet(&self, sheet_id: SheetId) -> bool {
        matches!(sheet_id.token(), 1 | 2)
    }

    fn resolve_sheet(&self, name: &FormulaLookupName) -> Option<SheetId> {
        (name.as_str() == "revenue")
            .then(|| SheetId::new(2).ok())
            .flatten()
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

fn address(sheet: u128, row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(sheet)?,
        CellCoordinate::new(row, column),
    ))
}

fn formula(
    sheet: CanonicalSheetReference,
    row: AxisReference,
    column: AxisReference,
) -> Result<CanonicalFormula, Box<dyn Error>> {
    Ok(CanonicalFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(CanonicalReference::Cell(CanonicalCellReference::new(
                sheet, row, column,
            ))),
        ),
    )?)
}

#[test]
fn current_sheet_and_relative_axes_resolve_from_the_cell_address() -> Result<(), Box<dyn Error>> {
    let canonical = formula(
        CanonicalSheetReference::Current,
        AxisReference::Relative(-1),
        AxisReference::Absolute(3),
    )?;
    let first = DirectCellFormulaResolver::resolve(&canonical, address(1, 5, 6)?, &TestEnvironment);
    let second =
        DirectCellFormulaResolver::resolve(&canonical, address(2, 8, 9)?, &TestEnvironment);

    assert_eq!(
        first.target(FormulaNodeId::new(0)),
        Some(ResolvedCellTarget::Cell(address(1, 4, 3)?))
    );
    assert_eq!(
        second.target(FormulaNodeId::new(0)),
        Some(ResolvedCellTarget::Cell(address(2, 7, 3)?))
    );
    Ok(())
}

#[test]
fn explicit_and_unresolved_sheets_resolve_without_runtime_symbols() -> Result<(), Box<dyn Error>> {
    let explicit = formula(
        CanonicalSheetReference::Explicit(SheetId::new(2)?),
        AxisReference::Absolute(2),
        AxisReference::Absolute(4),
    )?;
    let unresolved = formula(
        CanonicalSheetReference::Unresolved(FormulaLookupName::from_normalized("revenue")?),
        AxisReference::Absolute(2),
        AxisReference::Absolute(4),
    )?;

    for canonical in [&explicit, &unresolved] {
        let resolved =
            DirectCellFormulaResolver::resolve(canonical, address(1, 0, 0)?, &TestEnvironment);
        assert_eq!(
            resolved.target(FormulaNodeId::new(0)),
            Some(ResolvedCellTarget::Cell(address(2, 2, 4)?))
        );
    }
    Ok(())
}

#[test]
fn missing_sheets_and_invalid_relative_axes_are_invalid_targets() -> Result<(), Box<dyn Error>> {
    let missing = formula(
        CanonicalSheetReference::Explicit(SheetId::new(99)?),
        AxisReference::Absolute(0),
        AxisReference::Absolute(0),
    )?;
    let invalid = formula(
        CanonicalSheetReference::Current,
        AxisReference::Relative(-1),
        AxisReference::Absolute(0),
    )?;

    for canonical in [&missing, &invalid] {
        let resolved =
            DirectCellFormulaResolver::resolve(canonical, address(1, 0, 0)?, &TestEnvironment);
        assert_eq!(
            resolved.target(FormulaNodeId::new(0)),
            Some(ResolvedCellTarget::Invalid)
        );
        assert_eq!(resolved.resolved_cells().count(), 0);
    }
    Ok(())
}
