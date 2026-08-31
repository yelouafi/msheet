//! Deterministic on-demand printing for stored formulas.

use msheet_next_semantics::{
    DefinedNameId, ScalarValue, SheetId, SpreadsheetError, TableColumnId, TableId,
};

use crate::{
    AxisReference, BinaryOperator, Formula, FormulaArgument, FormulaFunctionId,
    FormulaNameReference, FormulaNameScope, FormulaNode, FormulaNodeKind, FormulaReference,
    FormulaSheetReference, FormulaStructuredReference, StructuredReferenceKind, UnaryOperator,
};

/// Definition scope required to print one stable explicit name reference.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaDefinedNameScope {
    /// The definition belongs to workbook scope.
    Workbook,
    /// The definition belongs to one stable worksheet scope.
    Worksheet(SheetId),
}

/// Current display data for one stable defined-name identity.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct FormulaDefinedNameDisplay {
    name: String,
    scope: FormulaDefinedNameScope,
}

impl FormulaDefinedNameDisplay {
    /// Creates display data for one defined name.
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

    /// Returns the current display name for a stable table identity.
    fn table_name(&self, _table_id: TableId) -> Option<String> {
        None
    }

    /// Returns the current display name for a stable table-column identity.
    fn table_column_name(&self, _table_id: TableId, _column_id: TableColumnId) -> Option<String> {
        None
    }

    /// Returns the display spelling for a stable function identity.
    fn function_name(&self, function_id: FormulaFunctionId) -> Option<String>;
}

/// Stateless deterministic formula full printer.
#[derive(Clone, Copy, Debug, Default)]
pub struct DeterministicFormulaPrinter;

impl DeterministicFormulaPrinter {
    /// Renders complete deterministic text from stored meaning and current
    /// display names.
    #[must_use]
    pub fn print(formula: &Formula, names: &impl FormulaDisplayNames) -> String {
        format!("={}", render_node(formula.root(), names))
    }
}

fn render_node(node: &FormulaNode<FormulaReference>, names: &impl FormulaDisplayNames) -> String {
    match node.kind() {
        FormulaNodeKind::Scalar(value) => render_scalar(value),
        FormulaNodeKind::Unary { operator, operand } => render_unary(*operator, operand, names),
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => render_binary(*operator, left, right, names),
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } => render_function(*function_id, arguments, names),
        FormulaNodeKind::Reference(reference) => render_reference(reference, names),
    }
}

fn render_scalar(value: &ScalarValue) -> String {
    match value {
        ScalarValue::Blank => String::from("__MSHEET_BLANK()"),
        ScalarValue::Number(number) => number.get().to_string(),
        ScalarValue::Text(text) => format!("\"{}\"", text.replace('"', "\"\"")),
        ScalarValue::Boolean(true) => String::from("TRUE"),
        ScalarValue::Boolean(false) => String::from("FALSE"),
        ScalarValue::Error(error) => error_spelling(*error).to_owned(),
    }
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
    operator: UnaryOperator,
    operand: &FormulaNode<FormulaReference>,
    names: &impl FormulaDisplayNames,
) -> String {
    let operand = render_node(operand, names);
    if operator == UnaryOperator::Percent {
        format!("{operand}{}", unary_spelling(operator))
    } else {
        format!("{}{operand}", unary_spelling(operator))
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
    operator: BinaryOperator,
    left: &FormulaNode<FormulaReference>,
    right: &FormulaNode<FormulaReference>,
    names: &impl FormulaDisplayNames,
) -> String {
    format!(
        "({}{}{})",
        render_node(left, names),
        binary_spelling(operator),
        render_node(right, names)
    )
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
    function_id: FormulaFunctionId,
    arguments: &[FormulaArgument<FormulaReference>],
    names: &impl FormulaDisplayNames,
) -> String {
    let function_name = names
        .function_name(function_id)
        .unwrap_or_else(|| format!("FUNCTION_{}", function_id.token()));
    let mut rendered = format!("{function_name}(");
    for (index, argument) in arguments.iter().enumerate() {
        if index > 0 {
            rendered.push(',');
        }
        if let FormulaArgument::Expression(expression) = argument {
            rendered.push_str(&render_node(expression, names));
        }
    }
    rendered.push(')');
    rendered
}

fn render_reference(reference: &FormulaReference, names: &impl FormulaDisplayNames) -> String {
    match reference {
        FormulaReference::Cell(cell) => format!(
            "{}{}{}",
            sheet_prefix(cell.sheet(), names),
            axis_spelling('R', cell.row()),
            axis_spelling('C', cell.column())
        ),
        FormulaReference::Range(range) => format!(
            "{}{}{}:{}{}",
            sheet_prefix(range.sheet(), names),
            axis_spelling('R', range.first_row()),
            axis_spelling('C', range.first_column()),
            axis_spelling('R', range.second_row()),
            axis_spelling('C', range.second_column())
        ),
        FormulaReference::InvalidCell
        | FormulaReference::DeletedCell
        | FormulaReference::InvalidRange
        | FormulaReference::DeletedRange => "#REF!".to_owned(),
        FormulaReference::Name(name) => name_spelling(name, names),
        FormulaReference::Structured(reference) => structured_spelling(reference, names),
    }
}

fn structured_spelling(
    reference: &FormulaStructuredReference,
    names: &impl FormulaDisplayNames,
) -> String {
    match reference {
        FormulaStructuredReference::Bound {
            table_id,
            column_id,
            kind,
        } => {
            let Some(table) = names.table_name(*table_id) else {
                return String::from("#REF!");
            };
            let Some(column) = names.table_column_name(*table_id, *column_id) else {
                return String::from("#REF!");
            };
            structured_parts(Some(&table), &column, *kind)
        }
        FormulaStructuredReference::Unresolved {
            table,
            column,
            kind,
        } => structured_parts(
            table.as_ref().map(crate::FormulaLookupName::as_str),
            column.as_str(),
            *kind,
        ),
    }
}

fn structured_parts(table: Option<&str>, column: &str, kind: StructuredReferenceKind) -> String {
    let column = column.replace(']', "]]");
    match kind {
        StructuredReferenceKind::Column => {
            format!("{}[{column}]", table.unwrap_or("#NAME?"))
        }
        StructuredReferenceKind::CurrentRow => format!("[@{column}]"),
    }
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
