//! Independent formula-entry policy for the eager workbook oracle.

use msheet_next_formula::{
    BinaryOperator, Formula, FormulaArgument, FormulaCellReference, FormulaFunctionId,
    FormulaLookupName, FormulaNameReference, FormulaNameScope, FormulaNode, FormulaNodeKind,
    FormulaReference, FormulaResolutionError, FormulaSheetReference, ParsedFormula,
    ParsedNameReference, ParsedReference, ParsedSheetReference, ReferenceKernelFormulaError,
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

pub(crate) fn has_broken_sheet_reference(formula: &Formula) -> bool {
    any_reference(formula, |reference| match reference {
        FormulaReference::Cell(cell) => cell.sheet() == &FormulaSheetReference::Broken,
        FormulaReference::Name(FormulaNameReference::Unresolved { scope, .. }) => matches!(
            scope,
            FormulaNameScope::Worksheet(FormulaSheetReference::Broken)
        ),
        FormulaReference::Name(
            FormulaNameReference::Contextual(_) | FormulaNameReference::Explicit(_),
        ) => false,
    })
}

pub(crate) fn references_sheet(formula: &Formula, sheet_id: SheetId) -> bool {
    any_reference(formula, |reference| match reference {
        FormulaReference::Cell(cell) => cell.sheet() == &FormulaSheetReference::Sheet(sheet_id),
        FormulaReference::Name(FormulaNameReference::Unresolved { scope, .. }) => matches!(
            scope,
            FormulaNameScope::Worksheet(FormulaSheetReference::Sheet(target)) if *target == sheet_id
        ),
        FormulaReference::Name(
            FormulaNameReference::Contextual(_) | FormulaNameReference::Explicit(_),
        ) => false,
    })
}

pub(crate) fn references_defined_name(formula: &Formula, name_id: DefinedNameId) -> bool {
    any_reference(formula, |reference| {
        matches!(
            reference,
            FormulaReference::Name(FormulaNameReference::Explicit(target)) if *target == name_id
        )
    })
}

fn validate_node<Target>(node: &FormulaNode<Target>) -> Result<(), ReferenceKernelFormulaError> {
    match node.kind() {
        FormulaNodeKind::Scalar(_) | FormulaNodeKind::Reference(_) => Ok(()),
        FormulaNodeKind::Unary { operand, .. } => validate_node(operand),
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
            validate_node(left)?;
            validate_node(right)
        }
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } => {
            validate_function(node, *function_id, arguments.len())?;
            for argument in arguments {
                if let FormulaArgument::Expression(expression) = argument {
                    validate_node(expression)?;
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
) -> Result<(), ReferenceKernelFormulaError> {
    if function_id != FormulaFunctionId::RAND {
        return Err(ReferenceKernelFormulaError::Function {
            node: node.id(),
            function_id,
        });
    }
    if argument_count == 0 {
        Ok(())
    } else {
        Err(ReferenceKernelFormulaError::InvalidFunctionArity {
            node: node.id(),
            function_id,
            expected: 0,
            actual: argument_count,
        })
    }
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

fn any_reference(formula: &Formula, mut predicate: impl FnMut(&FormulaReference) -> bool) -> bool {
    let mut pending = vec![formula.root()];
    while let Some(node) = pending.pop() {
        match node.kind() {
            FormulaNodeKind::Scalar(_) => {}
            FormulaNodeKind::Unary { operand, .. } => pending.push(operand),
            FormulaNodeKind::Binary { left, right, .. } => {
                pending.push(right);
                pending.push(left);
            }
            FormulaNodeKind::Function { arguments, .. } => {
                pending.extend(arguments.iter().filter_map(|argument| match argument {
                    FormulaArgument::Omitted => None,
                    FormulaArgument::Expression(expression) => Some(expression.as_ref()),
                }));
            }
            FormulaNodeKind::Reference(reference) => {
                if predicate(reference) {
                    return true;
                }
            }
        }
    }
    false
}
