//! Contracts for rebuild-local direct cell-reference resolution.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, Formula, FormulaCellReference, FormulaIrVersion, FormulaLookupName,
    FormulaNameReference, FormulaNameScope, FormulaNode, FormulaNodeId, FormulaNodeKind,
    FormulaReference, FormulaSheetReference, ReferenceKernelEnvironment,
    ReferenceKernelFormulaEvaluator, ReferenceKernelFormulaResolver, ResolvedCellTarget,
};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, DefinedNameId, ScalarValue, SemanticContractVersion, SheetId,
    SpreadsheetError,
};

#[derive(Clone, Copy)]
struct TestEnvironment;

impl ReferenceKernelEnvironment for TestEnvironment {
    fn contains_sheet(&self, sheet_id: SheetId) -> bool {
        matches!(sheet_id.token(), 1 | 2)
    }

    fn resolve_explicit_name(&self, _name_id: DefinedNameId) -> Option<CellAddress> {
        None
    }

    fn resolve_contextual_name(
        &self,
        _sheet_id: SheetId,
        _name: &FormulaLookupName,
    ) -> Option<CellAddress> {
        None
    }
}

fn address(sheet: u128, row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(sheet)?,
        CellCoordinate::new(row, column),
    ))
}

fn formula(
    sheet: FormulaSheetReference,
    row: AxisReference,
    column: AxisReference,
) -> Result<Formula, Box<dyn Error>> {
    Ok(Formula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(FormulaReference::Cell(FormulaCellReference::new(
                sheet, row, column,
            ))),
        ),
    )?)
}

fn unresolved_name_formula(sheet: FormulaSheetReference) -> Result<Formula, Box<dyn Error>> {
    Ok(Formula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(FormulaReference::Name(FormulaNameReference::Unresolved {
                scope: FormulaNameScope::Worksheet(sheet),
                name: FormulaLookupName::from_normalized("budget")?,
            })),
        ),
    )?)
}

#[test]
fn current_sheet_and_relative_axes_resolve_from_the_cell_address() -> Result<(), Box<dyn Error>> {
    let stored = formula(
        FormulaSheetReference::Current,
        AxisReference::Relative(-1),
        AxisReference::Absolute(3),
    )?;
    let first =
        ReferenceKernelFormulaResolver::resolve(&stored, address(1, 5, 6)?, &TestEnvironment);
    let second =
        ReferenceKernelFormulaResolver::resolve(&stored, address(2, 8, 9)?, &TestEnvironment);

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
fn stable_sheet_resolves_and_broken_reference_does_not() -> Result<(), Box<dyn Error>> {
    let stable = formula(
        FormulaSheetReference::Sheet(SheetId::new(2)?),
        AxisReference::Absolute(2),
        AxisReference::Absolute(4),
    )?;
    let broken = formula(
        FormulaSheetReference::Broken,
        AxisReference::Absolute(2),
        AxisReference::Absolute(4),
    )?;

    let resolved =
        ReferenceKernelFormulaResolver::resolve(&stable, address(1, 0, 0)?, &TestEnvironment);
    assert_eq!(
        resolved.target(FormulaNodeId::new(0)),
        Some(ResolvedCellTarget::Cell(address(2, 2, 4)?))
    );
    let unresolved =
        ReferenceKernelFormulaResolver::resolve(&broken, address(1, 0, 0)?, &TestEnvironment);
    assert_eq!(
        unresolved.target(FormulaNodeId::new(0)),
        Some(ResolvedCellTarget::Invalid)
    );
    Ok(())
}

#[test]
fn missing_sheets_and_invalid_relative_axes_are_invalid_targets() -> Result<(), Box<dyn Error>> {
    let missing = formula(
        FormulaSheetReference::Sheet(SheetId::new(99)?),
        AxisReference::Absolute(0),
        AxisReference::Absolute(0),
    )?;
    let invalid = formula(
        FormulaSheetReference::Current,
        AxisReference::Relative(-1),
        AxisReference::Absolute(0),
    )?;

    for stored in [&missing, &invalid] {
        let resolved =
            ReferenceKernelFormulaResolver::resolve(stored, address(1, 0, 0)?, &TestEnvironment);
        assert_eq!(
            resolved.target(FormulaNodeId::new(0)),
            Some(ResolvedCellTarget::Invalid)
        );
        assert_eq!(resolved.resolved_cells().count(), 0);
    }
    Ok(())
}

#[test]
fn unresolved_worksheet_names_distinguish_missing_names_from_missing_sheets()
-> Result<(), Box<dyn Error>> {
    let existing = unresolved_name_formula(FormulaSheetReference::Sheet(SheetId::new(2)?))?;
    let deleted = unresolved_name_formula(FormulaSheetReference::Sheet(SheetId::new(99)?))?;
    let broken = unresolved_name_formula(FormulaSheetReference::Broken)?;

    for (stored, expected_target, expected_error) in [
        (
            &existing,
            ResolvedCellTarget::MissingName,
            SpreadsheetError::Name,
        ),
        (
            &deleted,
            ResolvedCellTarget::Invalid,
            SpreadsheetError::Reference,
        ),
        (
            &broken,
            ResolvedCellTarget::Invalid,
            SpreadsheetError::Reference,
        ),
    ] {
        let references =
            ReferenceKernelFormulaResolver::resolve(stored, address(1, 0, 0)?, &TestEnvironment);
        assert_eq!(
            references.target(FormulaNodeId::new(0)),
            Some(expected_target)
        );
        assert_eq!(
            ReferenceKernelFormulaEvaluator::evaluate(stored, &references, |_| None, |_| None),
            ScalarValue::Error(expected_error)
        );
    }

    assert!(existing.references_sheet(SheetId::new(2)?));
    assert!(!existing.references_sheet(SheetId::new(1)?));
    Ok(())
}
