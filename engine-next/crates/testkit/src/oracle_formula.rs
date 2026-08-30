//! Independent formula-entry policy for the eager workbook oracle.

use msheet_next_formula::{
    BinaryOperator, Formula, FormulaArgument, FormulaCellReference, FormulaFunctionArity,
    FormulaFunctionId, FormulaLookupName, FormulaNameReference, FormulaNameScope, FormulaNode,
    FormulaNodeKind, FormulaRangeReference, FormulaReference, FormulaResolutionError,
    FormulaSheetReference, ParsedFormula, ParsedNameReference, ParsedReference,
    ParsedSheetReference, ReferenceKernelFormulaError,
};
use msheet_next_semantics::{CellAddress, DefinedNameId, SemanticContractVersion, SheetId};
use msheet_next_workbook::{DefinedName, DefinedNameScope, PrepareError, Worksheet};

pub(crate) fn bind_formula(
    parsed: &ParsedFormula,
    address: CellAddress,
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
) -> Result<Formula, PrepareError> {
    validate_node(parsed.root()).map_err(PrepareError::UnsupportedFormula)?;
    validate_resolution_context(parsed, address, sheets)
        .map_err(PrepareError::FormulaResolution)?;
    let root = bind_node(parsed.root(), sheets, defined_names);
    #[allow(
        clippy::expect_used,
        reason = "mapping preserves the already-validated source tree's exact occurrence IDs"
    )]
    let formula = Formula::new(parsed.ir_version(), parsed.semantic_contract(), root)
        .expect("oracle mapping preserves formula-tree identity invariants");
    Ok(formula)
}

fn validate_node(node: &FormulaNode<ParsedReference>) -> Result<(), ReferenceKernelFormulaError> {
    validate_node_with_range_context(node, false)
}

fn validate_node_with_range_context(
    node: &FormulaNode<ParsedReference>,
    allow_range: bool,
) -> Result<(), ReferenceKernelFormulaError> {
    match node.kind() {
        FormulaNodeKind::Scalar(_)
        | FormulaNodeKind::Reference(ParsedReference::Cell(_) | ParsedReference::Name(_)) => Ok(()),
        FormulaNodeKind::Reference(ParsedReference::Range(_)) if allow_range => Ok(()),
        FormulaNodeKind::Reference(ParsedReference::Range(_)) => {
            Err(ReferenceKernelFormulaError::UnsupportedRangeReference { node: node.id() })
        }
        FormulaNodeKind::Unary { operand, .. } => validate_node_with_range_context(operand, false),
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => {
            if !is_arithmetic(*operator) {
                return Err(ReferenceKernelFormulaError::UnsupportedBinaryOperator {
                    node: node.id(),
                    operator: *operator,
                });
            }
            validate_node_with_range_context(left, false)?;
            validate_node_with_range_context(right, false)
        }
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } => {
            let arity = validate_function(node, *function_id, arguments.len())?;
            let required = match arity {
                FormulaFunctionArity::Exact(expected) => expected,
                FormulaFunctionArity::Inclusive { minimum, .. } => minimum,
            };
            for (argument_index, argument) in arguments.iter().enumerate() {
                match argument {
                    FormulaArgument::Expression(expression) => {
                        let direct_range = matches!(
                            expression.kind(),
                            FormulaNodeKind::Reference(ParsedReference::Range(_))
                        );
                        validate_node_with_range_context(
                            expression,
                            is_aggregate_function(*function_id) && direct_range,
                        )?;
                    }
                    FormulaArgument::Omitted if argument_index < required => {
                        return Err(
                            ReferenceKernelFormulaError::MissingRequiredFunctionArgument {
                                node: node.id(),
                                function_id: *function_id,
                                argument_index,
                            },
                        );
                    }
                    FormulaArgument::Omitted => {}
                }
            }
            Ok(())
        }
    }
}

const fn is_arithmetic(operator: BinaryOperator) -> bool {
    matches!(
        operator,
        BinaryOperator::Add
            | BinaryOperator::Subtract
            | BinaryOperator::Multiply
            | BinaryOperator::Divide
            | BinaryOperator::Power
    )
}

fn validate_function<Target>(
    node: &FormulaNode<Target>,
    function_id: FormulaFunctionId,
    argument_count: usize,
) -> Result<FormulaFunctionArity, ReferenceKernelFormulaError> {
    let expected = if function_id == FormulaFunctionId::RAND {
        FormulaFunctionArity::Exact(0)
    } else if matches!(
        function_id,
        FormulaFunctionId::ABS
            | FormulaFunctionId::SIGN
            | FormulaFunctionId::SQRT
            | FormulaFunctionId::INT
            | FormulaFunctionId::EXP
            | FormulaFunctionId::LN
            | FormulaFunctionId::LOG10
    ) {
        FormulaFunctionArity::Exact(1)
    } else if matches!(
        function_id,
        FormulaFunctionId::ROUND | FormulaFunctionId::MOD | FormulaFunctionId::POWER
    ) {
        FormulaFunctionArity::Exact(2)
    } else if matches!(
        function_id,
        FormulaFunctionId::TRUNC | FormulaFunctionId::LOG
    ) {
        FormulaFunctionArity::Inclusive {
            minimum: 1,
            maximum: 2,
        }
    } else if function_id == FormulaFunctionId::PI {
        FormulaFunctionArity::Exact(0)
    } else if is_aggregate_function(function_id) {
        FormulaFunctionArity::Inclusive {
            minimum: usize::from(function_id != FormulaFunctionId::SUM),
            maximum: 255,
        }
    } else {
        return Err(ReferenceKernelFormulaError::Function {
            node: node.id(),
            function_id,
        });
    };
    let accepts = match expected {
        FormulaFunctionArity::Exact(expected) => argument_count == expected,
        FormulaFunctionArity::Inclusive { minimum, maximum } => {
            argument_count >= minimum && argument_count <= maximum
        }
    };
    if accepts {
        Ok(expected)
    } else {
        Err(ReferenceKernelFormulaError::InvalidFunctionArity {
            node: node.id(),
            function_id,
            expected,
            actual: argument_count,
        })
    }
}

const fn is_aggregate_function(function_id: FormulaFunctionId) -> bool {
    matches!(
        function_id,
        FormulaFunctionId::SUM
            | FormulaFunctionId::COUNT
            | FormulaFunctionId::COUNTA
            | FormulaFunctionId::MIN
            | FormulaFunctionId::MAX
            | FormulaFunctionId::AVERAGE
    )
}

fn validate_resolution_context(
    formula: &ParsedFormula,
    address: CellAddress,
    sheets: &[Worksheet],
) -> Result<(), FormulaResolutionError> {
    let workbook = SemanticContractVersion::MsheetFormulaV1;
    if formula.semantic_contract() != workbook {
        return Err(FormulaResolutionError::SemanticContractMismatch {
            formula: formula.semantic_contract(),
            workbook,
        });
    }
    if sheets.iter().any(|sheet| sheet.id() == address.sheet_id()) {
        Ok(())
    } else {
        Err(FormulaResolutionError::UnknownFormulaSheet(
            address.sheet_id(),
        ))
    }
}

fn bind_node(
    node: &FormulaNode<ParsedReference>,
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
) -> FormulaNode<FormulaReference> {
    let kind = match node.kind() {
        FormulaNodeKind::Scalar(value) => FormulaNodeKind::Scalar(value.clone()),
        FormulaNodeKind::Unary { operator, operand } => FormulaNodeKind::Unary {
            operator: *operator,
            operand: Box::new(bind_node(operand, sheets, defined_names)),
        },
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => FormulaNodeKind::Binary {
            operator: *operator,
            left: Box::new(bind_node(left, sheets, defined_names)),
            right: Box::new(bind_node(right, sheets, defined_names)),
        },
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } => FormulaNodeKind::Function {
            function_id: *function_id,
            arguments: arguments
                .iter()
                .map(|argument| match argument {
                    FormulaArgument::Omitted => FormulaArgument::Omitted,
                    FormulaArgument::Expression(expression) => FormulaArgument::Expression(
                        Box::new(bind_node(expression, sheets, defined_names)),
                    ),
                })
                .collect(),
        },
        FormulaNodeKind::Reference(reference) => {
            FormulaNodeKind::Reference(bind_reference(reference, sheets, defined_names))
        }
    };
    FormulaNode::new(node.id(), kind)
}

fn bind_reference(
    reference: &ParsedReference,
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
) -> FormulaReference {
    match reference {
        ParsedReference::Cell(cell) => FormulaReference::Cell(FormulaCellReference::new(
            match cell.sheet() {
                ParsedSheetReference::Current => FormulaSheetReference::Current,
                ParsedSheetReference::Named(name) => resolve_sheet(sheets, name)
                    .map_or(FormulaSheetReference::Broken, FormulaSheetReference::Sheet),
            },
            cell.row(),
            cell.column(),
        )),
        ParsedReference::Range(range) => FormulaReference::Range(FormulaRangeReference::new(
            match range.sheet() {
                ParsedSheetReference::Current => FormulaSheetReference::Current,
                ParsedSheetReference::Named(name) => resolve_sheet(sheets, name)
                    .map_or(FormulaSheetReference::Broken, FormulaSheetReference::Sheet),
            },
            range.first_row(),
            range.first_column(),
            range.second_row(),
            range.second_column(),
        )),
        ParsedReference::Name(name) => {
            FormulaReference::Name(bind_name(name, sheets, defined_names))
        }
    }
}

fn bind_name(
    reference: &ParsedNameReference,
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
) -> FormulaNameReference {
    match reference {
        ParsedNameReference::Contextual(name) => FormulaNameReference::Contextual(name.clone()),
        ParsedNameReference::WorkbookQualified(name) => {
            find_name(defined_names, DefinedNameScope::Workbook, name).map_or_else(
                || FormulaNameReference::Unresolved {
                    scope: FormulaNameScope::Workbook,
                    name: name.clone(),
                },
                FormulaNameReference::Explicit,
            )
        }
        ParsedNameReference::WorksheetQualified { sheet, name } => {
            bind_worksheet_name(sheet, name, sheets, defined_names)
        }
    }
}

fn bind_worksheet_name(
    sheet: &FormulaLookupName,
    name: &FormulaLookupName,
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
) -> FormulaNameReference {
    let Some(sheet_id) = resolve_sheet(sheets, sheet) else {
        return FormulaNameReference::Unresolved {
            scope: FormulaNameScope::Worksheet(FormulaSheetReference::Broken),
            name: name.clone(),
        };
    };
    find_name(defined_names, DefinedNameScope::Worksheet(sheet_id), name).map_or_else(
        || FormulaNameReference::Unresolved {
            scope: FormulaNameScope::Worksheet(FormulaSheetReference::Sheet(sheet_id)),
            name: name.clone(),
        },
        FormulaNameReference::Explicit,
    )
}

fn resolve_sheet(sheets: &[Worksheet], name: &FormulaLookupName) -> Option<SheetId> {
    sheets
        .iter()
        .find(|sheet| sheet.name().lookup_key() == name)
        .map(Worksheet::id)
}

fn find_name(
    defined_names: &[DefinedName],
    scope: DefinedNameScope,
    name: &FormulaLookupName,
) -> Option<DefinedNameId> {
    defined_names
        .iter()
        .find(|definition| definition.scope() == scope && definition.name().lookup_key() == name)
        .map(DefinedName::id)
}
