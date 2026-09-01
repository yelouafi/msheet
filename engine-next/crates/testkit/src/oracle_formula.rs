//! Independent formula-entry policy for the eager workbook oracle.

use msheet_next_formula::{
    AxisReference, BinaryOperator, Formula, FormulaArgument, FormulaCellReference,
    FormulaFunctionArity, FormulaFunctionId, FormulaLookupName, FormulaNameReference,
    FormulaNameScope, FormulaNode, FormulaNodeKind, FormulaRangeReference, FormulaReference,
    FormulaResolutionError, FormulaSheetReference, FormulaStructuredReference, ParsedFormula,
    ParsedNameReference, ParsedReference, ParsedSheetReference, ReferenceKernelFormulaError,
    StructuredReferenceKind,
};
use msheet_next_semantics::{CellAddress, DefinedNameId, SemanticContractVersion, SheetId};
use msheet_next_workbook::{DefinedName, DefinedNameScope, PrepareError, Table, Worksheet};

pub(crate) fn bind_formula(
    parsed: &ParsedFormula,
    address: CellAddress,
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
    tables: &[Table],
) -> Result<Formula, PrepareError> {
    validate_node(parsed.root()).map_err(PrepareError::UnsupportedFormula)?;
    validate_resolution_context(parsed, address, sheets)
        .map_err(PrepareError::FormulaResolution)?;
    let root = bind_node(parsed.root(), address, sheets, defined_names, tables);
    #[allow(
        clippy::expect_used,
        reason = "mapping preserves the already-validated source tree's exact occurrence IDs"
    )]
    let formula = Formula::new(parsed.ir_version(), parsed.semantic_contract(), root)
        .expect("oracle mapping preserves formula-tree identity invariants");
    Ok(formula)
}

pub(crate) fn freeze_table_references(formula: &Formula, table: &Table) -> Formula {
    let root = freeze_table_node(formula.root(), table);
    #[allow(
        clippy::expect_used,
        reason = "oracle mapping preserves the already-validated source tree's exact occurrence IDs"
    )]
    Formula::new(formula.ir_version(), formula.semantic_contract(), root)
        .expect("oracle table freezing preserves formula-tree identity invariants")
}

fn freeze_table_node(
    node: &FormulaNode<FormulaReference>,
    table: &Table,
) -> FormulaNode<FormulaReference> {
    let kind = match node.kind() {
        FormulaNodeKind::Scalar(value) => FormulaNodeKind::Scalar(value.clone()),
        FormulaNodeKind::Unary { operator, operand } => FormulaNodeKind::Unary {
            operator: *operator,
            operand: Box::new(freeze_table_node(operand, table)),
        },
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => FormulaNodeKind::Binary {
            operator: *operator,
            left: Box::new(freeze_table_node(left, table)),
            right: Box::new(freeze_table_node(right, table)),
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
                    FormulaArgument::Expression(expression) => {
                        FormulaArgument::Expression(Box::new(freeze_table_node(expression, table)))
                    }
                })
                .collect(),
        },
        FormulaNodeKind::Reference(reference) => {
            FormulaNodeKind::Reference(freeze_table_reference(reference, table))
        }
    };
    FormulaNode::new(node.id(), kind)
}

fn freeze_table_reference(reference: &FormulaReference, table: &Table) -> FormulaReference {
    let FormulaReference::Structured(FormulaStructuredReference::Bound {
        table_id,
        column_id,
        kind,
    }) = reference
    else {
        return reference.clone();
    };
    if *table_id != table.id() {
        return reference.clone();
    }
    let Some(index) = table
        .columns()
        .iter()
        .position(|column| column.id() == *column_id)
        .and_then(|index| u32::try_from(index).ok())
    else {
        return match kind {
            StructuredReferenceKind::Column => FormulaReference::DeletedRange,
            StructuredReferenceKind::CurrentRow => FormulaReference::DeletedCell,
        };
    };
    let column = table.range().start().column() + index;
    match kind {
        StructuredReferenceKind::Column => FormulaReference::Range(FormulaRangeReference::new(
            FormulaSheetReference::Sheet(table.range().sheet_id()),
            AxisReference::Absolute(table.range().start().row() + 1),
            AxisReference::Absolute(column),
            AxisReference::Absolute(table.range().end_exclusive().row() - 1),
            AxisReference::Absolute(column),
        )),
        StructuredReferenceKind::CurrentRow => FormulaReference::Cell(FormulaCellReference::new(
            FormulaSheetReference::Sheet(table.range().sheet_id()),
            AxisReference::Relative(0),
            AxisReference::Absolute(column),
        )),
    }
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
        FormulaNodeKind::Reference(ParsedReference::Structured(reference))
            if reference.kind() == StructuredReferenceKind::CurrentRow =>
        {
            Ok(())
        }
        FormulaNodeKind::Reference(ParsedReference::Range(_)) if allow_range => Ok(()),
        FormulaNodeKind::Reference(ParsedReference::Structured(reference))
            if allow_range && reference.kind() == StructuredReferenceKind::Column =>
        {
            Ok(())
        }
        FormulaNodeKind::Reference(ParsedReference::Range(_) | ParsedReference::Structured(_)) => {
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
                        let direct_range = is_direct_range(expression);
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

fn is_direct_range(node: &FormulaNode<ParsedReference>) -> bool {
    match node.kind() {
        FormulaNodeKind::Reference(ParsedReference::Range(_)) => true,
        FormulaNodeKind::Reference(ParsedReference::Structured(reference)) => {
            reference.kind() == StructuredReferenceKind::Column
        }
        FormulaNodeKind::Scalar(_)
        | FormulaNodeKind::Unary { .. }
        | FormulaNodeKind::Binary { .. }
        | FormulaNodeKind::Function { .. }
        | FormulaNodeKind::Reference(ParsedReference::Cell(_) | ParsedReference::Name(_)) => false,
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
    address: CellAddress,
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
    tables: &[Table],
) -> FormulaNode<FormulaReference> {
    let kind = match node.kind() {
        FormulaNodeKind::Scalar(value) => FormulaNodeKind::Scalar(value.clone()),
        FormulaNodeKind::Unary { operator, operand } => FormulaNodeKind::Unary {
            operator: *operator,
            operand: Box::new(bind_node(operand, address, sheets, defined_names, tables)),
        },
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => FormulaNodeKind::Binary {
            operator: *operator,
            left: Box::new(bind_node(left, address, sheets, defined_names, tables)),
            right: Box::new(bind_node(right, address, sheets, defined_names, tables)),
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
                    FormulaArgument::Expression(expression) => {
                        FormulaArgument::Expression(Box::new(bind_node(
                            expression,
                            address,
                            sheets,
                            defined_names,
                            tables,
                        )))
                    }
                })
                .collect(),
        },
        FormulaNodeKind::Reference(reference) => FormulaNodeKind::Reference(bind_reference(
            reference,
            address,
            sheets,
            defined_names,
            tables,
        )),
    };
    FormulaNode::new(node.id(), kind)
}

fn bind_reference(
    reference: &ParsedReference,
    address: CellAddress,
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
    tables: &[Table],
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
        ParsedReference::Structured(reference) => {
            let table = reference
                .table()
                .and_then(|name| {
                    tables
                        .iter()
                        .find(|table| table.name().lookup_key() == name)
                })
                .or_else(|| {
                    reference
                        .table()
                        .is_none()
                        .then(|| {
                            tables
                                .iter()
                                .find(|table| table.data_range().contains(address))
                        })
                        .flatten()
                });
            let bound = table.and_then(|table| {
                table
                    .columns()
                    .iter()
                    .find(|column| column.name().lookup_key() == reference.column_name())
                    .map(|column| FormulaStructuredReference::Bound {
                        table_id: table.id(),
                        column_id: column.id(),
                        kind: reference.kind(),
                    })
            });
            FormulaReference::Structured(bound.unwrap_or_else(|| {
                FormulaStructuredReference::Unresolved {
                    table: reference.table().cloned(),
                    column: reference.column_name().clone(),
                    kind: reference.kind(),
                }
            }))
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
