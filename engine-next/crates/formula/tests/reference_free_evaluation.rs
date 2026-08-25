//! Contracts for the initial direct reference-free evaluator.

use std::error::Error;

use msheet_next_formula::{
    BinaryOperator, FormulaAst, FormulaIrVersion, FormulaNode, FormulaNodeId, FormulaNodeKind,
    ReferenceFreeFormulaError, ReferenceFreeFormulaEvaluator, UnaryOperator,
};
use msheet_next_semantics::{
    ScalarValue, SemanticContractVersion, SpreadsheetError, SpreadsheetNumber,
};

fn number(value: f64) -> Result<ScalarValue, Box<dyn Error>> {
    SpreadsheetNumber::new(value)
        .map(ScalarValue::Number)
        .ok_or_else(|| "fixture number must be finite".into())
}

fn scalar(id: usize, value: ScalarValue) -> FormulaNode<()> {
    FormulaNode::new(FormulaNodeId::new(id), FormulaNodeKind::Scalar(value))
}

fn formula(root: FormulaNode<()>) -> Result<FormulaAst<()>, Box<dyn Error>> {
    Ok(FormulaAst::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        root,
    )?)
}

#[test]
fn scalar_unary_and_nested_arithmetic_evaluate_eagerly() -> Result<(), Box<dyn Error>> {
    let sum = FormulaNode::new(
        FormulaNodeId::new(2),
        FormulaNodeKind::Binary {
            operator: BinaryOperator::Add,
            left: Box::new(scalar(0, number(4.0)?)),
            right: Box::new(scalar(1, number(2.0)?)),
        },
    );
    let percent = FormulaNode::new(
        FormulaNodeId::new(3),
        FormulaNodeKind::Unary {
            operator: UnaryOperator::Percent,
            operand: Box::new(sum),
        },
    );
    let negate = FormulaNode::new(
        FormulaNodeId::new(4),
        FormulaNodeKind::Unary {
            operator: UnaryOperator::Negate,
            operand: Box::new(percent),
        },
    );

    assert_eq!(
        ReferenceFreeFormulaEvaluator::evaluate(&formula(negate)?)?,
        number(-0.06)?
    );
    Ok(())
}

#[test]
fn arithmetic_errors_are_deterministic_values() -> Result<(), Box<dyn Error>> {
    let division = formula(FormulaNode::new(
        FormulaNodeId::new(2),
        FormulaNodeKind::Binary {
            operator: BinaryOperator::Divide,
            left: Box::new(scalar(0, number(7.0)?)),
            right: Box::new(scalar(1, number(0.0)?)),
        },
    ))?;
    assert_eq!(
        ReferenceFreeFormulaEvaluator::evaluate(&division)?,
        ScalarValue::Error(SpreadsheetError::DivisionByZero)
    );

    let type_error = formula(FormulaNode::new(
        FormulaNodeId::new(1),
        FormulaNodeKind::Unary {
            operator: UnaryOperator::Positive,
            operand: Box::new(scalar(0, ScalarValue::Text(String::from("not a number")))),
        },
    ))?;
    assert_eq!(
        ReferenceFreeFormulaEvaluator::evaluate(&type_error)?,
        ScalarValue::Error(SpreadsheetError::Value)
    );
    Ok(())
}

#[test]
fn non_arithmetic_binary_operators_are_rejected() -> Result<(), Box<dyn Error>> {
    let formula = formula(FormulaNode::new(
        FormulaNodeId::new(2),
        FormulaNodeKind::Binary {
            operator: BinaryOperator::Concatenate,
            left: Box::new(scalar(0, ScalarValue::Text(String::from("a")))),
            right: Box::new(scalar(1, ScalarValue::Text(String::from("b")))),
        },
    ))?;

    assert_eq!(
        ReferenceFreeFormulaEvaluator::validate(&formula),
        Err(ReferenceFreeFormulaError::UnsupportedBinaryOperator {
            node: FormulaNodeId::new(2),
            operator: BinaryOperator::Concatenate,
        })
    );
    Ok(())
}
