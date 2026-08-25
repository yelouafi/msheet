//! Black-box contracts for placement- and version-specific formula preparation.

use std::error::Error;
use std::sync::Arc;

use msheet_next_formula::{
    AxisReference, BinaryOperator, BindingEnvironment, CanonicalCellReference, CanonicalFormula,
    CanonicalNameReference, CanonicalReference, CanonicalSheetReference, FormulaDependency,
    FormulaFunctionId, FormulaIrVersion, FormulaLookupName, FormulaNode, FormulaNodeId,
    FormulaNodeKind, FormulaPlacement, FormulaPreparer, PreparationEnvironment, PreparedCellTarget,
    PreparedNameTarget, PreparedReferenceTarget,
};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, DefinedNameId, NameBindingSymbolId, ReadIdentity, RuntimeId,
    SemanticContractVersion, SheetId, UnresolvedSheetSymbolId, WorkbookVersionId,
};

#[derive(Clone, Debug)]
struct TestEnvironment {
    read_identity: ReadIdentity,
    unresolved_sheet: UnresolvedSheetSymbolId,
    unresolved_name: NameBindingSymbolId,
}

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

    fn contains_defined_name(&self, name_id: DefinedNameId) -> bool {
        matches!(name_id.token(), 10 | 11)
    }

    fn resolve_workbook_name(&self, name: &FormulaLookupName) -> Option<DefinedNameId> {
        (name.as_str() == "tax")
            .then(|| DefinedNameId::new(10).ok())
            .flatten()
    }

    fn resolve_worksheet_name(
        &self,
        sheet_id: SheetId,
        name: &FormulaLookupName,
    ) -> Option<DefinedNameId> {
        (sheet_id.token() == 1 && name.as_str() == "tax")
            .then(|| DefinedNameId::new(11).ok())
            .flatten()
    }

    fn contains_function(&self, function_id: FormulaFunctionId) -> bool {
        function_id.token() == 1
    }
}

impl PreparationEnvironment for TestEnvironment {
    fn read_identity(&self) -> ReadIdentity {
        self.read_identity
    }

    fn unresolved_sheet_symbol(
        &self,
        _node_id: FormulaNodeId,
        _placement: FormulaPlacement,
        _name: &FormulaLookupName,
    ) -> UnresolvedSheetSymbolId {
        self.unresolved_sheet
    }

    fn unresolved_name_symbol(
        &self,
        _node_id: FormulaNodeId,
        _placement: FormulaPlacement,
        _name: &FormulaLookupName,
    ) -> NameBindingSymbolId {
        self.unresolved_name
    }
}

fn environment() -> Result<TestEnvironment, Box<dyn Error>> {
    Ok(TestEnvironment {
        read_identity: ReadIdentity::new(RuntimeId::new(20)?, WorkbookVersionId::new(30)?),
        unresolved_sheet: UnresolvedSheetSymbolId::new(40)?,
        unresolved_name: NameBindingSymbolId::new(50)?,
    })
}

fn placement(sheet: u128, row: u32, column: u32) -> Result<FormulaPlacement, Box<dyn Error>> {
    Ok(FormulaPlacement::new(
        SheetId::new(sheet)?,
        CellCoordinate::new(row, column),
    ))
}

fn formula(reference: CanonicalReference) -> Result<CanonicalFormula, Box<dyn Error>> {
    Ok(CanonicalFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(FormulaNodeId::new(0), FormulaNodeKind::Reference(reference)),
    )?)
}

fn cell_reference(
    sheet: CanonicalSheetReference,
    row: AxisReference,
    column: AxisReference,
) -> CanonicalReference {
    CanonicalReference::Cell(CanonicalCellReference::new(sheet, row, column))
}

fn prepared_target(
    prepared: &msheet_next_formula::PreparedFormula,
    node: usize,
) -> Option<&PreparedReferenceTarget> {
    prepared
        .binding(FormulaNodeId::new(node))
        .map(msheet_next_formula::PreparedBinding::target)
}

#[test]
fn one_canonical_ast_is_shared_across_placement_overlays() -> Result<(), Box<dyn Error>> {
    let canonical = Arc::new(formula(cell_reference(
        CanonicalSheetReference::Current,
        AxisReference::Relative(-1),
        AxisReference::Absolute(3),
    ))?);
    let environment = environment()?;

    let first = FormulaPreparer::prepare(canonical.clone(), placement(1, 5, 6)?, &environment)?;
    let second = FormulaPreparer::prepare(canonical.clone(), placement(2, 8, 9)?, &environment)?;
    let first_address = CellAddress::new(SheetId::new(1)?, CellCoordinate::new(4, 3));
    let second_address = CellAddress::new(SheetId::new(2)?, CellCoordinate::new(7, 3));

    assert!(std::ptr::eq(canonical.as_ref(), first.canonical()));
    assert!(std::ptr::eq(canonical.as_ref(), second.canonical()));
    assert_eq!(first.read_identity(), environment.read_identity());
    assert_eq!(first.placement(), placement(1, 5, 6)?);
    assert_eq!(
        prepared_target(&first, 0),
        Some(&PreparedReferenceTarget::Cell(
            PreparedCellTarget::Resolved(first_address)
        ))
    );
    assert_eq!(
        first.dependencies(),
        &[FormulaDependency::Cell(first_address)]
    );
    assert_eq!(
        second.dependencies(),
        &[FormulaDependency::Cell(second_address)]
    );
    Ok(())
}

#[test]
fn contextual_names_resolve_worksheet_first_then_workbook() -> Result<(), Box<dyn Error>> {
    let tax = FormulaLookupName::from_normalized("tax")?;
    let canonical = Arc::new(formula(CanonicalReference::Name(
        CanonicalNameReference::Contextual(tax),
    ))?);
    let environment = environment()?;

    let worksheet = FormulaPreparer::prepare(canonical.clone(), placement(1, 0, 0)?, &environment)?;
    let workbook = FormulaPreparer::prepare(canonical, placement(2, 0, 0)?, &environment)?;

    assert_eq!(
        prepared_target(&worksheet, 0),
        Some(&PreparedReferenceTarget::Name(
            PreparedNameTarget::Resolved(DefinedNameId::new(11)?)
        ))
    );
    assert_eq!(
        prepared_target(&workbook, 0),
        Some(&PreparedReferenceTarget::Name(
            PreparedNameTarget::Resolved(DefinedNameId::new(10)?)
        ))
    );
    Ok(())
}

#[test]
fn unresolved_lookup_intent_stays_canonical_and_gets_runtime_symbols() -> Result<(), Box<dyn Error>>
{
    let missing = FormulaLookupName::from_normalized("missing")?;
    let reference = cell_reference(
        CanonicalSheetReference::Unresolved(missing.clone()),
        AxisReference::Absolute(2),
        AxisReference::Absolute(4),
    );
    let canonical = Arc::new(formula(reference.clone())?);
    let environment = environment()?;

    let prepared = FormulaPreparer::prepare(canonical.clone(), placement(1, 0, 0)?, &environment)?;

    assert_eq!(
        canonical.root().kind(),
        &FormulaNodeKind::Reference(reference)
    );
    assert_eq!(
        prepared_target(&prepared, 0),
        Some(&PreparedReferenceTarget::Cell(
            PreparedCellTarget::UnresolvedSheet {
                symbol_id: environment.unresolved_sheet,
                coordinate: CellCoordinate::new(2, 4),
            }
        ))
    );
    assert_eq!(
        prepared.dependencies(),
        &[FormulaDependency::UnresolvedSheet(
            environment.unresolved_sheet
        )]
    );
    Ok(())
}

#[test]
fn missing_contextual_name_gets_a_prepared_name_symbol() -> Result<(), Box<dyn Error>> {
    let missing = FormulaLookupName::from_normalized("missing")?;
    let canonical = Arc::new(formula(CanonicalReference::Name(
        CanonicalNameReference::Contextual(missing),
    ))?);
    let environment = environment()?;

    let prepared = FormulaPreparer::prepare(canonical, placement(1, 0, 0)?, &environment)?;

    assert_eq!(
        prepared_target(&prepared, 0),
        Some(&PreparedReferenceTarget::Name(
            PreparedNameTarget::Unresolved(environment.unresolved_name)
        ))
    );
    assert_eq!(
        prepared.dependencies(),
        &[FormulaDependency::UnresolvedName(
            environment.unresolved_name
        )]
    );
    Ok(())
}

#[test]
fn repeated_targets_keep_occurrences_but_coalesce_dependencies() -> Result<(), Box<dyn Error>> {
    let reference = cell_reference(
        CanonicalSheetReference::Current,
        AxisReference::Absolute(2),
        AxisReference::Absolute(3),
    );
    let root = FormulaNode::new(
        FormulaNodeId::new(2),
        FormulaNodeKind::Binary {
            operator: BinaryOperator::Add,
            left: Box::new(FormulaNode::new(
                FormulaNodeId::new(0),
                FormulaNodeKind::Reference(reference.clone()),
            )),
            right: Box::new(FormulaNode::new(
                FormulaNodeId::new(1),
                FormulaNodeKind::Reference(reference),
            )),
        },
    );
    let canonical = Arc::new(CanonicalFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        root,
    )?);
    let environment = environment()?;

    let prepared = FormulaPreparer::prepare(canonical, placement(1, 0, 0)?, &environment)?;
    let address = CellAddress::new(SheetId::new(1)?, CellCoordinate::new(2, 3));

    assert_eq!(prepared.bindings().len(), 2);
    assert_eq!(prepared.dependencies(), &[FormulaDependency::Cell(address)]);
    Ok(())
}

#[test]
fn invalid_relative_target_is_not_a_dependency() -> Result<(), Box<dyn Error>> {
    let canonical = Arc::new(formula(cell_reference(
        CanonicalSheetReference::Current,
        AxisReference::Relative(-1),
        AxisReference::Absolute(0),
    ))?);
    let environment = environment()?;

    let prepared = FormulaPreparer::prepare(canonical, placement(1, 0, 0)?, &environment)?;

    assert_eq!(
        prepared_target(&prepared, 0),
        Some(&PreparedReferenceTarget::Cell(
            PreparedCellTarget::InvalidReference
        ))
    );
    assert!(prepared.dependencies().is_empty());
    Ok(())
}

#[test]
fn missing_stable_target_prepares_as_a_broken_reference() -> Result<(), Box<dyn Error>> {
    let foreign = SheetId::new(99)?;
    let canonical = Arc::new(formula(cell_reference(
        CanonicalSheetReference::Explicit(foreign),
        AxisReference::Absolute(0),
        AxisReference::Absolute(0),
    ))?);
    let environment = environment()?;

    let prepared = FormulaPreparer::prepare(canonical, placement(1, 0, 0)?, &environment)?;

    assert_eq!(
        prepared_target(&prepared, 0),
        Some(&PreparedReferenceTarget::Cell(
            PreparedCellTarget::MissingSheet {
                sheet_id: foreign,
                coordinate: CellCoordinate::new(0, 0),
            }
        ))
    );
    assert!(prepared.dependencies().is_empty());
    Ok(())
}
