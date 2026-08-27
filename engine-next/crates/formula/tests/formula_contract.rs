//! Black-box contracts for formula trees, entry resolution, and presentation.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, BinaryOperator, DeterministicFormulaPrinter, Formula, FormulaArgument,
    FormulaDefinedNameDisplay, FormulaDefinedNameScope, FormulaDisplayNames, FormulaEnvironment,
    FormulaFunctionEnvironment, FormulaFunctionId, FormulaIrVersion, FormulaLookupName,
    FormulaNameEnvironment, FormulaNameReference, FormulaNode, FormulaNodeId, FormulaNodeKind,
    FormulaReference, FormulaResolver, FormulaSheetReference, FormulaTreeError,
    LosslessFormulaSyntax, ParsedCellReference, ParsedFormula, ParsedNameReference,
    ParsedReference, ParsedSheetReference, PresentationOrigin, SyntaxToken, SyntaxTokenRole,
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

impl FormulaEnvironment for TestEnvironment {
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
}

impl FormulaNameEnvironment for TestEnvironment {
    fn resolve_workbook_name(&self, name: &FormulaLookupName) -> Option<DefinedNameId> {
        if self.resolve_budget_name && name.as_str() == "budget" {
            DefinedNameId::new(10).ok()
        } else {
            None
        }
    }

    fn resolve_worksheet_name(
        &self,
        sheet_id: SheetId,
        name: &FormulaLookupName,
    ) -> Option<DefinedNameId> {
        (self.resolve_budget_name && sheet_id.token() == 2 && name.as_str() == "budget")
            .then(|| DefinedNameId::new(11).ok())
            .flatten()
    }
}

impl FormulaFunctionEnvironment for TestEnvironment {
    fn contains_function(&self, function_id: FormulaFunctionId) -> bool {
        function_id.token() == 1
    }
}

impl FormulaDisplayNames for TestEnvironment {
    fn sheet_name(&self, sheet_id: SheetId) -> Option<String> {
        (sheet_id.token() == 2).then(|| String::from("Revenue 2026"))
    }

    fn defined_name(&self, name_id: DefinedNameId) -> Option<FormulaDefinedNameDisplay> {
        match name_id.token() {
            10 => Some(FormulaDefinedNameDisplay::new(
                "Budget",
                FormulaDefinedNameScope::Workbook,
            )),
            11 => Some(FormulaDefinedNameDisplay::new(
                "Budget",
                FormulaDefinedNameScope::Worksheet(SheetId::new(2).ok()?),
            )),
            _ => None,
        }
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

fn parsed_reference_formula(sheet: ParsedSheetReference) -> Result<ParsedFormula, Box<dyn Error>> {
    let reference = ParsedReference::Cell(ParsedCellReference::new(
        sheet,
        AxisReference::Relative(-1),
        AxisReference::Absolute(2),
    ));
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(FormulaNodeId::new(0), FormulaNodeKind::Reference(reference)),
    )?)
}

fn parsed_name_formula(reference: ParsedNameReference) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(ParsedReference::Name(reference)),
        ),
    )?)
}

fn explicit_name_formula(name_id: DefinedNameId) -> Result<Formula, Box<dyn Error>> {
    Ok(Formula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(FormulaReference::Name(FormulaNameReference::Explicit(
                name_id,
            ))),
        ),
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

fn stored_binary_formula() -> Result<Formula, Box<dyn Error>> {
    Ok(Formula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        binary_root()?,
    )?)
}

fn parsed_binary_formula() -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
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
        FormulaNodeKind::<FormulaReference>::Binary {
            operator: BinaryOperator::Add,
            left: Box::new(scalar_node(0, 1.0)?),
            right: Box::new(scalar_node(0, 1.0)?),
        },
    );
    let duplicate = Formula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        duplicate_root,
    );
    assert_eq!(
        duplicate.err(),
        Some(FormulaTreeError::DuplicateNodeId(FormulaNodeId::new(0)))
    );

    let gap = Formula::new(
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
    let formula = parsed_reference_formula(ParsedSheetReference::Current)?;
    let first = FormulaResolver::resolve(&formula, formula_address(1)?, &environment())?;
    let second = FormulaResolver::resolve(&formula, formula_address(2)?, &environment())?;

    assert_eq!(first, second);
    assert!(matches!(
        first.root().kind(),
        FormulaNodeKind::Reference(FormulaReference::Cell(cell))
            if cell.sheet() == &FormulaSheetReference::Current
    ));
    Ok(())
}

#[test]
fn explicit_sheet_lookup_resolves_once_to_stable_identity() -> Result<(), Box<dyn Error>> {
    let formula = parsed_reference_formula(ParsedSheetReference::Named(
        FormulaLookupName::from_normalized("revenue")?,
    ))?;
    let stored = FormulaResolver::resolve(&formula, formula_address(1)?, &environment())?;
    assert!(matches!(
        stored.root().kind(),
        FormulaNodeKind::Reference(FormulaReference::Cell(cell))
            if cell.sheet() == &FormulaSheetReference::Sheet(SheetId::new(2)?)
    ));
    Ok(())
}

#[test]
fn missing_sheet_lookup_becomes_permanently_broken() -> Result<(), Box<dyn Error>> {
    let formula = parsed_reference_formula(ParsedSheetReference::Named(
        FormulaLookupName::from_normalized("revenue")?,
    ))?;
    let missing_environment = TestEnvironment {
        resolve_revenue_sheet: false,
        resolve_budget_name: false,
    };
    let broken = FormulaResolver::resolve(&formula, formula_address(1)?, &missing_environment)?;

    assert!(matches!(
        broken.root().kind(),
        FormulaNodeKind::Reference(FormulaReference::Cell(cell))
            if cell.sheet() == &FormulaSheetReference::Broken
    ));
    Ok(())
}

#[test]
fn unqualified_names_remain_contextual() -> Result<(), Box<dyn Error>> {
    let reference = ParsedReference::Name(ParsedNameReference::Contextual(
        FormulaLookupName::from_normalized("budget")?,
    ));
    let formula = ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(FormulaNodeId::new(0), FormulaNodeKind::Reference(reference)),
    )?;
    let stored = FormulaResolver::resolve(&formula, formula_address(1)?, &environment())?;

    assert!(matches!(
        stored.root().kind(),
        FormulaNodeKind::Reference(FormulaReference::Name(
            FormulaNameReference::Contextual(name)
        )) if name.as_str() == "budget"
    ));
    assert_eq!(
        DeterministicFormulaPrinter::print(&stored, &environment()).source(),
        "=budget"
    );
    Ok(())
}

#[test]
fn full_printed_explicit_names_reenter_with_the_same_scope() -> Result<(), Box<dyn Error>> {
    let environment = environment();
    let cases = [
        (
            DefinedNameId::new(10)?,
            ParsedNameReference::WorkbookQualified(FormulaLookupName::from_normalized("budget")?),
            "=WORKBOOK!Budget",
        ),
        (
            DefinedNameId::new(11)?,
            ParsedNameReference::WorksheetQualified {
                sheet: FormulaLookupName::from_normalized("revenue")?,
                name: FormulaLookupName::from_normalized("budget")?,
            },
            "='Revenue 2026'!Budget",
        ),
    ];

    for (name_id, parsed_reference, expected_source) in cases {
        let stored = explicit_name_formula(name_id)?;
        let printed = DeterministicFormulaPrinter::print(&stored, &environment);
        assert_eq!(printed.source(), expected_source);

        let reentered = FormulaResolver::resolve(
            &parsed_name_formula(parsed_reference)?,
            formula_address(1)?,
            &environment,
        )?;
        assert_eq!(reentered, stored);
    }
    Ok(())
}

#[test]
fn presentation_layout_is_separate_from_formula_identity() -> Result<(), Box<dyn Error>> {
    let formula = stored_binary_formula()?;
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
fn no_op_resolution_preserves_tree_and_token_occurrences() -> Result<(), Box<dyn Error>> {
    let parsed = parsed_binary_formula()?;
    let stored = FormulaResolver::resolve(&parsed, formula_address(1)?, &environment())?;
    let authored = retained_binary_syntax(true)?;
    let presentation =
        DeterministicFormulaPrinter::reconcile(&stored, Some(authored.clone()), &environment());

    assert_eq!(stored.node_count(), parsed.node_count());
    assert_eq!(stored.root().id(), parsed.root().id());
    assert_eq!(presentation.origin(), PresentationOrigin::Preserved);
    assert_eq!(presentation.syntax(), &authored);
    Ok(())
}

#[test]
fn unknown_function_identity_fails_during_resolution() -> Result<(), Box<dyn Error>> {
    let function_id = FormulaFunctionId::new(99)?;
    let formula = ParsedFormula::new(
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
    let result = FormulaResolver::resolve(&formula, formula_address(1)?, &environment());

    assert!(matches!(
        result,
        Err(msheet_next_formula::FormulaResolutionError::UnknownFunction {
            node,
            function_id: missing,
        }) if node == FormulaNodeId::new(0) && missing == function_id
    ));
    Ok(())
}

#[test]
fn invalid_correspondence_uses_deterministic_full_printer() -> Result<(), Box<dyn Error>> {
    let formula = stored_binary_formula()?;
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
