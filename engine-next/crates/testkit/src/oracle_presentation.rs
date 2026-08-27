//! Independent deterministic presentation for the eager formula oracle.

use msheet_next_formula::{
    AxisReference, BinaryOperator, Formula, FormulaArgument, FormulaFunctionId,
    FormulaNameReference, FormulaNameScope, FormulaNode, FormulaNodeId, FormulaNodeKind,
    FormulaReference, FormulaSheetReference, LosslessFormulaSyntax, PresentationOrigin,
    SyntaxToken, SyntaxTokenRole, UnaryOperator,
};
use msheet_next_semantics::{DefinedNameId, ScalarValue, SheetId, SpreadsheetError};
use msheet_next_workbook::{DefinedName, DefinedNameScope, Worksheet};

use crate::oracle_cell::OracleFormulaPresentation;
use crate::oracle_formula::has_broken_sheet_reference;

#[derive(Clone, Copy)]
struct PresentationContext<'workbook> {
    sheets: &'workbook [Worksheet],
    defined_names: &'workbook [DefinedName],
}

pub(crate) fn reconcile(
    formula: &Formula,
    retained: Option<LosslessFormulaSyntax>,
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
) -> OracleFormulaPresentation {
    if !has_broken_sheet_reference(formula)
        && let Some(syntax) = retained
        && retained_corresponds(formula, &syntax)
    {
        return OracleFormulaPresentation::new(syntax, PresentationOrigin::Preserved);
    }
    let context = PresentationContext {
        sheets,
        defined_names,
    };
    OracleFormulaPresentation::new(print(formula, context), PresentationOrigin::Generated)
}

fn retained_corresponds(formula: &Formula, syntax: &LosslessFormulaSyntax) -> bool {
    let mut represented = vec![false; formula.node_count()];
    for token in syntax.tokens() {
        let Some(node_id) = token.node_id() else {
            continue;
        };
        let Some(entry) = represented.get_mut(node_id.index()) else {
            return false;
        };
        if is_semantic_role(token.role()) {
            *entry = true;
        }
    }
    represented.into_iter().all(|value| value)
}

const fn is_semantic_role(role: SyntaxTokenRole) -> bool {
    matches!(
        role,
        SyntaxTokenRole::Literal
            | SyntaxTokenRole::Operator
            | SyntaxTokenRole::FunctionName
            | SyntaxTokenRole::Reference
    )
}

#[allow(
    clippy::expect_used,
    reason = "the oracle generator always emits a leading non-empty punctuation token"
)]
fn print(formula: &Formula, context: PresentationContext<'_>) -> LosslessFormulaSyntax {
    let mut tokens = vec![token(SyntaxTokenRole::Punctuation, "=", None)];
    tokens.extend(render_node(formula.root(), context));
    LosslessFormulaSyntax::new(tokens).expect("generated oracle syntax is non-empty")
}

fn render_node(
    node: &FormulaNode<FormulaReference>,
    context: PresentationContext<'_>,
) -> Vec<SyntaxToken> {
    match node.kind() {
        FormulaNodeKind::Scalar(value) => render_scalar(node.id(), value),
        FormulaNodeKind::Unary { operator, operand } => {
            render_unary(node.id(), *operator, operand, context)
        }
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => render_binary(node.id(), *operator, left, right, context),
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } => render_function(node.id(), *function_id, arguments, context),
        FormulaNodeKind::Reference(reference) => render_reference(node.id(), reference, context),
    }
}

fn render_scalar(node_id: FormulaNodeId, value: &ScalarValue) -> Vec<SyntaxToken> {
    let spelling = match value {
        ScalarValue::Blank => String::from("__MSHEET_BLANK()"),
        ScalarValue::Number(number) => number.get().to_string(),
        ScalarValue::Text(text) => format!("\"{}\"", text.replace('"', "\"\"")),
        ScalarValue::Boolean(true) => String::from("TRUE"),
        ScalarValue::Boolean(false) => String::from("FALSE"),
        ScalarValue::Error(error) => error_spelling(*error).to_owned(),
    };
    vec![token(SyntaxTokenRole::Literal, spelling, Some(node_id))]
}

const fn error_spelling(error: SpreadsheetError) -> &'static str {
    match error {
        SpreadsheetError::Null => "#NULL!",
        SpreadsheetError::DivisionByZero => "#DIV/0!",
        SpreadsheetError::Value => "#VALUE!",
        SpreadsheetError::Reference => "#REF!",
        SpreadsheetError::Name => "#NAME?",
        SpreadsheetError::Number => "#NUM!",
        SpreadsheetError::NotAvailable => "#N/A",
        SpreadsheetError::Spill => "#SPILL!",
        SpreadsheetError::Calculation => "#CALC!",
        SpreadsheetError::CircularReference => "#CIRCULAR!",
    }
}

fn render_unary(
    node_id: FormulaNodeId,
    operator: UnaryOperator,
    operand: &FormulaNode<FormulaReference>,
    context: PresentationContext<'_>,
) -> Vec<SyntaxToken> {
    let mut operand_tokens = render_node(operand, context);
    let operator = token(
        SyntaxTokenRole::Operator,
        unary_spelling(operator),
        Some(node_id),
    );
    if operator_text_is_percent(&operator) {
        operand_tokens.push(operator);
        operand_tokens
    } else {
        let mut tokens = vec![operator];
        tokens.extend(operand_tokens);
        tokens
    }
}

fn operator_text_is_percent(token: &SyntaxToken) -> bool {
    token.text() == "%"
}

const fn unary_spelling(operator: UnaryOperator) -> &'static str {
    match operator {
        UnaryOperator::Positive => "+",
        UnaryOperator::Negate => "-",
        UnaryOperator::Percent => "%",
    }
}

fn render_binary(
    node_id: FormulaNodeId,
    operator: BinaryOperator,
    left: &FormulaNode<FormulaReference>,
    right: &FormulaNode<FormulaReference>,
    context: PresentationContext<'_>,
) -> Vec<SyntaxToken> {
    let mut tokens = vec![token(SyntaxTokenRole::Punctuation, "(", None)];
    tokens.extend(render_node(left, context));
    tokens.push(token(
        SyntaxTokenRole::Operator,
        binary_spelling(operator),
        Some(node_id),
    ));
    tokens.extend(render_node(right, context));
    tokens.push(token(SyntaxTokenRole::Punctuation, ")", None));
    tokens
}

const fn binary_spelling(operator: BinaryOperator) -> &'static str {
    match operator {
        BinaryOperator::Add => "+",
        BinaryOperator::Subtract => "-",
        BinaryOperator::Multiply => "*",
        BinaryOperator::Divide => "/",
        BinaryOperator::Power => "^",
        BinaryOperator::Concatenate => "&",
        BinaryOperator::Equal => "=",
        BinaryOperator::NotEqual => "<>",
        BinaryOperator::LessThan => "<",
        BinaryOperator::LessThanOrEqual => "<=",
        BinaryOperator::GreaterThan => ">",
        BinaryOperator::GreaterThanOrEqual => ">=",
    }
}

fn render_function(
    node_id: FormulaNodeId,
    function_id: FormulaFunctionId,
    arguments: &[FormulaArgument<FormulaReference>],
    context: PresentationContext<'_>,
) -> Vec<SyntaxToken> {
    let name = if function_id == FormulaFunctionId::RAND {
        String::from("RAND")
    } else {
        format!("FUNCTION_{}", function_id.token())
    };
    let mut tokens = vec![
        token(SyntaxTokenRole::FunctionName, name, Some(node_id)),
        token(SyntaxTokenRole::Punctuation, "(", None),
    ];
    for (index, argument) in arguments.iter().enumerate() {
        if index > 0 {
            tokens.push(token(SyntaxTokenRole::Punctuation, ",", None));
        }
        if let FormulaArgument::Expression(expression) = argument {
            tokens.extend(render_node(expression, context));
        }
    }
    tokens.push(token(SyntaxTokenRole::Punctuation, ")", None));
    tokens
}

fn render_reference(
    node_id: FormulaNodeId,
    reference: &FormulaReference,
    context: PresentationContext<'_>,
) -> Vec<SyntaxToken> {
    let spelling = match reference {
        FormulaReference::Cell(cell) => format!(
            "{}{}{}",
            sheet_prefix(cell.sheet(), context.sheets),
            axis_spelling('R', cell.row()),
            axis_spelling('C', cell.column())
        ),
        FormulaReference::Name(name) => name_spelling(name, context.sheets, context.defined_names),
    };
    vec![token(SyntaxTokenRole::Reference, spelling, Some(node_id))]
}

fn sheet_prefix(sheet: &FormulaSheetReference, sheets: &[Worksheet]) -> String {
    match sheet {
        FormulaSheetReference::Current => String::new(),
        FormulaSheetReference::Sheet(sheet_id) => sheet_name(sheets, *sheet_id)
            .map_or_else(|| "#REF!".to_owned(), |name| format!("{}!", quote(name))),
        FormulaSheetReference::Broken => "#REF!".to_owned(),
    }
}

fn axis_spelling(axis: char, reference: AxisReference) -> String {
    match reference {
        AxisReference::Absolute(index) => format!("{axis}{}", u64::from(index) + 1),
        AxisReference::Relative(offset) => format!("{axis}[{offset}]"),
    }
}

fn name_spelling(
    reference: &FormulaNameReference,
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
) -> String {
    match reference {
        FormulaNameReference::Contextual(name) => name.as_str().to_owned(),
        FormulaNameReference::Explicit(name_id) => defined_name(defined_names, *name_id)
            .map_or_else(|| "#NAME?".to_owned(), |name| qualified_name(name, sheets)),
        FormulaNameReference::Unresolved { scope, name } => match scope {
            FormulaNameScope::Workbook => format!("WORKBOOK!{}", name.as_str()),
            FormulaNameScope::Worksheet(sheet) => {
                format!("{}{}", sheet_prefix(sheet, sheets), name.as_str())
            }
        },
    }
}

fn qualified_name(name: &DefinedName, sheets: &[Worksheet]) -> String {
    match name.scope() {
        DefinedNameScope::Workbook => format!("WORKBOOK!{}", name.name().display()),
        DefinedNameScope::Worksheet(sheet_id) => format!(
            "{}{}",
            sheet_prefix(&FormulaSheetReference::Sheet(sheet_id), sheets),
            name.name().display()
        ),
    }
}

fn sheet_name(sheets: &[Worksheet], sheet_id: SheetId) -> Option<&str> {
    sheets
        .iter()
        .find(|sheet| sheet.id() == sheet_id)
        .map(|sheet| sheet.name().display())
}

fn defined_name(defined_names: &[DefinedName], name_id: DefinedNameId) -> Option<&DefinedName> {
    defined_names
        .iter()
        .find(|definition| definition.id() == name_id)
}

fn quote(identifier: &str) -> String {
    format!("'{}'", identifier.replace('\'', "''"))
}

#[allow(
    clippy::expect_used,
    reason = "oracle printer supplies non-empty text and node IDs for every semantic token"
)]
fn token(
    role: SyntaxTokenRole,
    text: impl Into<String>,
    node_id: Option<FormulaNodeId>,
) -> SyntaxToken {
    SyntaxToken::new(role, text, node_id).expect("oracle token construction is valid")
}
