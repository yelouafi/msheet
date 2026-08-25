//! Black-box contracts for formula trees, binding, and presentation.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, BinaryOperator, BindingEnvironment, CanonicalCellReference, CanonicalFormula,
    CanonicalNameReference, CanonicalReference, CanonicalSheetReference, CanonicalValidationError,
    DeterministicFormulaPrinter, FormulaArgument, FormulaBinder, FormulaDisplayNames,
    FormulaFunctionId, FormulaIrVersion, FormulaLookupName, FormulaNode, FormulaNodeId,
    FormulaNodeKind, FormulaTreeError, LosslessFormulaSyntax, PresentationOrigin, SyntaxToken,
    SyntaxTokenRole, UnboundCellReference, UnboundFormula, UnboundNameReference, UnboundReference,
    UnboundSheetReference,
};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, DefinedNameId, ScalarValue, SemanticContractVersion, SheetId,
    SpreadsheetNumber,
};

#[derive(Clone, Debug)]
struct TestEnvironment {
    resolve_revenue_sheet: bool,
    resolve_budget_name: bool,
}

impl BindingEnvironment for TestEnvironment {
    fn semantic_contract(&self) -> SemanticContractVersion {
        SemanticContractVersion::MsheetFormulaV1
    }

    fn contains_sheet(&self, sheet_id: SheetId) -> bool {
        matches!(sheet_id.token(), 1 | 2)
    }

    fn resolve_sheet(&self, name: &FormulaLookupName) -> Option<SheetId> {
        if self.resolve_revenue_sheet && name.as_str() == "revenue" {
            SheetId::new(2).ok()
        } else {
            None
        }
    }

    fn contains_defined_name(&self, name_id: DefinedNameId) -> bool {
        name_id.token() == 10
    }

    fn resolve_workbook_name(&self, name: &FormulaLookupName) -> Option<DefinedNameId> {
        if self.resolve_budget_name && name.as_str() == "budget" {
            DefinedNameId::new(10).ok()
        } else {
            None
        }
    }

    fn resolve_worksheet_name(
        &self,
        _sheet_id: SheetId,
        _name: &FormulaLookupName,
    ) -> Option<DefinedNameId> {
        None
    }

    fn contains_function(&self, function_id: FormulaFunctionId) -> bool {
        function_id.token() == 1
    }
}

impl FormulaDisplayNames for TestEnvironment {
    fn sheet_name(&self, sheet_id: SheetId) -> Option<String> {
        (sheet_id.token() == 2).then(|| String::from("Revenue 2026"))
    }

    fn defined_name(&self, name_id: DefinedNameId) -> Option<String> {
        (name_id.token() == 10).then(|| String::from("Budget"))
    }

    fn function_name(&self, function_id: FormulaFunctionId) -> Option<String> {
        (function_id.token() == 1).then(|| String::from("SUM"))
    }
}

fn environment() -> TestEnvironment {
    TestEnvironment {
        resolve_revenue_sheet: true,
        resolve_budget_name: true,
    }
}

fn formula_address(sheet_token: u128) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(sheet_token)?,
        CellCoordinate::new(4, 5),
    ))
}

fn unbound_reference_formula(
    sheet: UnboundSheetReference,
) -> Result<UnboundFormula, Box<dyn Error>> {
    let reference = UnboundReference::Cell(UnboundCellReference::new(
        sheet,
        AxisReference::Relative(-1),
        AxisReference::Absolute(2),
    ));
    Ok(UnboundFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(FormulaNodeId::new(0), FormulaNodeKind::Reference(reference)),
    )?)
}

fn scalar_node<Target>(id: usize, number: f64) -> Result<FormulaNode<Target>, Box<dyn Error>> {
    let number = SpreadsheetNumber::new(number).ok_or("fixture number must be finite")?;
    Ok(FormulaNode::new(
        FormulaNodeId::new(id),
        FormulaNodeKind::Scalar(ScalarValue::Number(number)),
    ))
}

fn binary_root<Target>() -> Result<FormulaNode<Target>, Box<dyn Error>> {
    Ok(FormulaNode::new(
        FormulaNodeId::new(2),
        FormulaNodeKind::Binary {
            operator: BinaryOperator::Add,
            left: Box::new(scalar_node(0, 1.0)?),
            right: Box::new(scalar_node(1, 2.0)?),
        },
    ))
}

fn canonical_binary_formula() -> Result<CanonicalFormula, Box<dyn Error>> {
    Ok(CanonicalFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        binary_root()?,
    )?)
}

fn unbound_binary_formula() -> Result<UnboundFormula, Box<dyn Error>> {
    Ok(UnboundFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        binary_root()?,
    )?)
}

fn retained_binary_syntax(spaced: bool) -> Result<LosslessFormulaSyntax, Box<dyn Error>> {
    let mut tokens = vec![SyntaxToken::new(SyntaxTokenRole::Punctuation, "=", None)?];
    tokens.push(SyntaxToken::new(
        SyntaxTokenRole::Literal,
        "1",
        Some(FormulaNodeId::new(0)),
    )?);
    if spaced {
        tokens.push(SyntaxToken::new(SyntaxTokenRole::Trivia, " ", None)?);
    }
    tokens.push(SyntaxToken::new(
        SyntaxTokenRole::Operator,
        "+",
        Some(FormulaNodeId::new(2)),
    )?);
    if spaced {
        tokens.push(SyntaxToken::new(SyntaxTokenRole::Trivia, " ", None)?);
    }
    tokens.push(SyntaxToken::new(
        SyntaxTokenRole::Literal,
        "2",
        Some(FormulaNodeId::new(1)),
    )?);
    Ok(LosslessFormulaSyntax::new(tokens)?)
}

#[test]
fn tree_rejects_reused_and_non_contiguous_occurrence_ids() -> Result<(), Box<dyn Error>> {
    let duplicate_root = FormulaNode::new(
        FormulaNodeId::new(1),
        FormulaNodeKind::<CanonicalReference>::Binary {
            operator: BinaryOperator::Add,
            left: Box::new(scalar_node(0, 1.0)?),
            right: Box::new(scalar_node(0, 1.0)?),
        },
    );
    let duplicate = CanonicalFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        duplicate_root,
    );
    assert_eq!(
        duplicate.err(),
        Some(FormulaTreeError::DuplicateNodeId(FormulaNodeId::new(0)))
    );

    let gap = CanonicalFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        scalar_node(2, 1.0)?,
    );
    assert_eq!(
        gap.err(),
        Some(FormulaTreeError::NonContiguousNodeId {
            expected: FormulaNodeId::new(0),
            actual: FormulaNodeId::new(2),
        })
    );
    Ok(())
}

#[test]
fn current_sheet_references_remain_contextual_across_addresses() -> Result<(), Box<dyn Error>> {
    let formula = unbound_reference_formula(UnboundSheetReference::Current)?;
    let first = FormulaBinder::bind(&formula, formula_address(1)?, &environment())?;
    let second = FormulaBinder::bind(&formula, formula_address(2)?, &environment())?;

    assert_eq!(first, second);
    assert!(matches!(
        first.root().kind(),
        FormulaNodeKind::Reference(CanonicalReference::Cell(cell))
            if cell.sheet() == &CanonicalSheetReference::Current
    ));
    Ok(())
}

#[test]
fn explicit_sheet_lookup_binds_to_stable_identity() -> Result<(), Box<dyn Error>> {
    let formula = unbound_reference_formula(UnboundSheetReference::Named(
        FormulaLookupName::from_normalized("revenue")?,
    ))?;
    let canonical = FormulaBinder::bind(&formula, formula_address(1)?, &environment())?;
    let renamed_environment = TestEnvironment {
        resolve_revenue_sheet: false,
        resolve_budget_name: true,
    };
    let validated =
        FormulaBinder::validate_canonical(&canonical, formula_address(1)?, &renamed_environment)?;

    assert_eq!(canonical, validated);
    assert!(matches!(
        canonical.root().kind(),
        FormulaNodeKind::Reference(CanonicalReference::Cell(cell))
            if cell.sheet() == &CanonicalSheetReference::Explicit(SheetId::new(2)?)
    ));
    Ok(())
}

#[test]
fn unresolved_lookup_rebinds_without_runtime_symbol() -> Result<(), Box<dyn Error>> {
    let formula = unbound_reference_formula(UnboundSheetReference::Named(
        FormulaLookupName::from_normalized("revenue")?,
    ))?;
    let missing_environment = TestEnvironment {
        resolve_revenue_sheet: false,
        resolve_budget_name: false,
    };
    let unresolved = FormulaBinder::bind(&formula, formula_address(1)?, &missing_environment)?;
    let rebound =
        FormulaBinder::validate_canonical(&unresolved, formula_address(1)?, &environment())?;

    assert!(matches!(
        unresolved.root().kind(),
        FormulaNodeKind::Reference(CanonicalReference::Cell(cell))
            if matches!(cell.sheet(), CanonicalSheetReference::Unresolved(name) if name.as_str() == "revenue")
    ));
    assert!(matches!(
        rebound.root().kind(),
        FormulaNodeKind::Reference(CanonicalReference::Cell(cell))
            if cell.sheet() == &CanonicalSheetReference::Explicit(SheetId::new(2)?)
    ));
    Ok(())
}

#[test]
fn unqualified_names_remain_contextual() -> Result<(), Box<dyn Error>> {
    let reference = UnboundReference::Name(UnboundNameReference::Contextual(
        FormulaLookupName::from_normalized("budget")?,
    ));
    let formula = UnboundFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(FormulaNodeId::new(0), FormulaNodeKind::Reference(reference)),
    )?;
    let canonical = FormulaBinder::bind(&formula, formula_address(1)?, &environment())?;

    assert!(matches!(
        canonical.root().kind(),
        FormulaNodeKind::Reference(CanonicalReference::Name(
            CanonicalNameReference::Contextual(name)
        )) if name.as_str() == "budget"
    ));
    Ok(())
}

#[test]
fn foreign_stable_ids_fail_direct_validation() -> Result<(), Box<dyn Error>> {
    let foreign_sheet = SheetId::new(99)?;
    let reference = CanonicalReference::Cell(CanonicalCellReference::new(
        CanonicalSheetReference::Explicit(foreign_sheet),
        AxisReference::Absolute(0),
        AxisReference::Absolute(0),
    ));
    let formula = CanonicalFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(FormulaNodeId::new(0), FormulaNodeKind::Reference(reference)),
    )?;
    let result = FormulaBinder::validate_canonical(&formula, formula_address(1)?, &environment());

    assert_eq!(
        result.err(),
        Some(CanonicalValidationError::UnknownSheet {
            node: FormulaNodeId::new(0),
            sheet_id: foreign_sheet,
        })
    );
    Ok(())
}

#[test]
fn presentation_layout_is_separate_from_formula_identity() -> Result<(), Box<dyn Error>> {
    let formula = canonical_binary_formula()?;
    let compact = DeterministicFormulaPrinter::reconcile(
        &formula,
        Some(retained_binary_syntax(false)?),
        &environment(),
    );
    let spaced = DeterministicFormulaPrinter::reconcile(
        &formula,
        Some(retained_binary_syntax(true)?),
        &environment(),
    );

    assert_eq!(compact.origin(), PresentationOrigin::Preserved);
    assert_eq!(spaced.origin(), PresentationOrigin::Preserved);
    assert_eq!(compact.syntax().source(), "=1+2");
    assert_eq!(spaced.syntax().source(), "=1 + 2");
    Ok(())
}

#[test]
fn no_op_binding_preserves_tree_and_token_occurrences() -> Result<(), Box<dyn Error>> {
    let unbound = unbound_binary_formula()?;
    let canonical = FormulaBinder::bind(&unbound, formula_address(1)?, &environment())?;
    let authored = retained_binary_syntax(true)?;
    let presentation =
        DeterministicFormulaPrinter::reconcile(&canonical, Some(authored.clone()), &environment());

    assert_eq!(canonical.node_count(), unbound.node_count());
    assert_eq!(canonical.root().id(), unbound.root().id());
    assert_eq!(presentation.origin(), PresentationOrigin::Preserved);
    assert_eq!(presentation.syntax(), &authored);
    Ok(())
}

#[test]
fn unknown_function_identity_fails_during_binding() -> Result<(), Box<dyn Error>> {
    let function_id = FormulaFunctionId::new(99)?;
    let formula = UnboundFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Function {
                function_id,
                arguments: vec![FormulaArgument::Omitted],
            },
        ),
    )?;
    let result = FormulaBinder::bind(&formula, formula_address(1)?, &environment());

    assert!(matches!(
        result,
        Err(msheet_next_formula::FormulaBindingError::UnknownFunction {
            node,
            function_id: missing,
        }) if node == FormulaNodeId::new(0) && missing == function_id
    ));
    Ok(())
}

#[test]
fn invalid_correspondence_uses_deterministic_full_printer() -> Result<(), Box<dyn Error>> {
    let formula = canonical_binary_formula()?;
    let incomplete = LosslessFormulaSyntax::new(vec![SyntaxToken::new(
        SyntaxTokenRole::Literal,
        "wrong",
        Some(FormulaNodeId::new(0)),
    )?])?;
    let presentation =
        DeterministicFormulaPrinter::reconcile(&formula, Some(incomplete), &environment());
    let repeated = DeterministicFormulaPrinter::print(&formula, &environment());

    assert_eq!(presentation.origin(), PresentationOrigin::Generated);
    assert_eq!(presentation.syntax(), &repeated);
    assert_eq!(presentation.syntax().source(), "=(1+2)");
    Ok(())
}
