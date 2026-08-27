//! Deterministic full-printer fallback for stored formulas.

use msheet_next_semantics::{DefinedNameId, ScalarValue, SheetId, SpreadsheetError};

use crate::{
    AxisReference, BinaryOperator, Formula, FormulaArgument, FormulaFunctionId,
    FormulaNameReference, FormulaNameScope, FormulaNode, FormulaNodeId, FormulaNodeKind,
    FormulaPresentation, FormulaReference, FormulaSheetReference, LosslessFormulaSyntax,
    SyntaxToken, SyntaxTokenRole, UnaryOperator,
};

/// Definition scope required to print one stable explicit name reference.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaDefinedNameScope {
    /// The definition belongs to workbook scope.
    Workbook,
    /// The definition belongs to one stable worksheet scope.
    Worksheet(SheetId),
}

/// Current presentation data for one stable defined-name identity.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct FormulaDefinedNameDisplay {
    name: String,
    scope: FormulaDefinedNameScope,
}

impl FormulaDefinedNameDisplay {
    /// Creates presentation data for one defined name.
    #[must_use]
    pub fn new(name: impl Into<String>, scope: FormulaDefinedNameScope) -> Self {
        Self {
            name: name.into(),
            scope,
        }
    }

    /// Returns the current display spelling.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Returns the definition scope required for explicit qualification.
    #[must_use]
    pub const fn scope(&self) -> FormulaDefinedNameScope {
        self.scope
    }
}

/// Presentation-name boundary used only by deterministic formula printing.
pub trait FormulaDisplayNames {
    /// Returns the current display name for a stable sheet identity.
    fn sheet_name(&self, sheet_id: SheetId) -> Option<String>;

    /// Returns the current display name and scope for a stable definition.
    fn defined_name(&self, name_id: DefinedNameId) -> Option<FormulaDefinedNameDisplay>;

    /// Returns the display spelling for a stable function identity.
    fn function_name(&self, function_id: FormulaFunctionId) -> Option<String>;
}

#[derive(Clone, Debug)]
struct RenderedNode {
    tokens: Vec<SyntaxToken>,
}

/// Stateless deterministic formula full printer.
#[derive(Clone, Copy, Debug, Default)]
pub struct DeterministicFormulaPrinter;

impl DeterministicFormulaPrinter {
    /// Preserves valid retained syntax or regenerates the complete presentation.
    #[must_use]
    pub fn reconcile(
        formula: &Formula,
        retained: Option<LosslessFormulaSyntax>,
        names: &impl FormulaDisplayNames,
    ) -> FormulaPresentation {
        if let Some(syntax) = retained
            && syntax.validate_for(formula).is_ok()
        {
            return FormulaPresentation::preserved(syntax);
        }
        FormulaPresentation::generated(Self::print(formula, names))
    }

    /// Regenerates a complete deterministic presentation from stored meaning.
    #[must_use]
    pub fn print(formula: &Formula, names: &impl FormulaDisplayNames) -> LosslessFormulaSyntax {
        let root = render_node(formula.root(), names);
        let mut tokens = vec![token(SyntaxTokenRole::Punctuation, "=", None)];
        tokens.extend(root.tokens);
        LosslessFormulaSyntax::generated(tokens)
    }
}

fn render_node(
    node: &FormulaNode<FormulaReference>,
    names: &impl FormulaDisplayNames,
) -> RenderedNode {
    let tokens = match node.kind() {
        FormulaNodeKind::Scalar(value) => render_scalar(node.id(), value),
        FormulaNodeKind::Unary { operator, operand } => {
            render_unary(node.id(), *operator, operand, names)
        }
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => render_binary(node.id(), *operator, left, right, names),
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } => render_function(node.id(), *function_id, arguments, names),
        FormulaNodeKind::Reference(reference) => render_reference(node.id(), reference, names),
    };
    RenderedNode { tokens }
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
    names: &impl FormulaDisplayNames,
) -> Vec<SyntaxToken> {
    let mut operand_tokens = render_node(operand, names).tokens;
    let operator_token = token(
        SyntaxTokenRole::Operator,
        unary_spelling(operator),
        Some(node_id),
    );
    if operator == UnaryOperator::Percent {
        operand_tokens.push(operator_token);
        operand_tokens
    } else {
        let mut tokens = vec![operator_token];
        tokens.extend(operand_tokens);
        tokens
    }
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
    names: &impl FormulaDisplayNames,
) -> Vec<SyntaxToken> {
    let mut tokens = vec![token(SyntaxTokenRole::Punctuation, "(", None)];
    tokens.extend(render_node(left, names).tokens);
    tokens.push(token(
        SyntaxTokenRole::Operator,
        binary_spelling(operator),
        Some(node_id),
    ));
    tokens.extend(render_node(right, names).tokens);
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
    names: &impl FormulaDisplayNames,
) -> Vec<SyntaxToken> {
    let function_name = names
        .function_name(function_id)
        .unwrap_or_else(|| format!("FUNCTION_{}", function_id.token()));
    let mut tokens = vec![
        token(SyntaxTokenRole::FunctionName, function_name, Some(node_id)),
        token(SyntaxTokenRole::Punctuation, "(", None),
    ];
    for (index, argument) in arguments.iter().enumerate() {
        if index > 0 {
            tokens.push(token(SyntaxTokenRole::Punctuation, ",", None));
        }
        if let FormulaArgument::Expression(expression) = argument {
            tokens.extend(render_node(expression, names).tokens);
        }
    }
    tokens.push(token(SyntaxTokenRole::Punctuation, ")", None));
    tokens
}

fn render_reference(
    node_id: FormulaNodeId,
    reference: &FormulaReference,
    names: &impl FormulaDisplayNames,
) -> Vec<SyntaxToken> {
    let spelling = match reference {
        FormulaReference::Cell(cell) => format!(
            "{}{}{}",
            sheet_prefix(cell.sheet(), names),
            axis_spelling('R', cell.row()),
            axis_spelling('C', cell.column())
        ),
        FormulaReference::Name(name) => name_spelling(name, names),
    };
    vec![token(SyntaxTokenRole::Reference, spelling, Some(node_id))]
}

fn sheet_prefix(sheet: &FormulaSheetReference, names: &impl FormulaDisplayNames) -> String {
    match sheet {
        FormulaSheetReference::Current => String::new(),
        FormulaSheetReference::Sheet(sheet_id) => names.sheet_name(*sheet_id).map_or_else(
            || "#REF!".to_owned(),
            |name| format!("{}!", quoted_identifier(&name)),
        ),
        FormulaSheetReference::Broken => "#REF!".to_owned(),
    }
}

fn axis_spelling(axis: char, reference: AxisReference) -> String {
    match reference {
        AxisReference::Absolute(index) => format!("{axis}{}", u64::from(index) + 1),
        AxisReference::Relative(offset) => format!("{axis}[{offset}]"),
    }
}

fn name_spelling(reference: &FormulaNameReference, names: &impl FormulaDisplayNames) -> String {
    match reference {
        FormulaNameReference::Contextual(name) => name.as_str().to_owned(),
        FormulaNameReference::Explicit(name_id) => names.defined_name(*name_id).map_or_else(
            || "#NAME?".to_owned(),
            |display| match display.scope() {
                FormulaDefinedNameScope::Workbook => {
                    format!("WORKBOOK!{}", display.name())
                }
                FormulaDefinedNameScope::Worksheet(sheet_id) => format!(
                    "{}{}",
                    sheet_prefix(&FormulaSheetReference::Sheet(sheet_id), names),
                    display.name()
                ),
            },
        ),
        FormulaNameReference::Unresolved { scope, name } => match scope {
            FormulaNameScope::Workbook => format!("WORKBOOK!{}", name.as_str()),
            FormulaNameScope::Worksheet(sheet) => {
                format!("{}{}", sheet_prefix(sheet, names), name.as_str())
            }
        },
    }
}

fn quoted_identifier(identifier: &str) -> String {
    format!("'{}'", identifier.replace('\'', "''"))
}

fn token(
    role: SyntaxTokenRole,
    text: impl Into<String>,
    node_id: Option<FormulaNodeId>,
) -> SyntaxToken {
    SyntaxToken::generated(role, text.into(), node_id)
}
