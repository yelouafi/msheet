//! One generic, occurrence-preserving formula abstract syntax tree.

use std::fmt;

use msheet_next_semantics::{ScalarValue, SemanticContractVersion, SheetId};

use crate::{
    BinaryOperator, FormulaFunctionId, FormulaIrVersion, FormulaNameReference, FormulaNameScope,
    FormulaNodeId, FormulaReference, FormulaSheetReference, ParsedReference, UnaryOperator,
};

/// Function argument preserving an explicit omitted-argument distinction.
#[derive(Clone, Debug, PartialEq)]
pub enum FormulaArgument<Target> {
    /// Argument was syntactically omitted.
    Omitted,
    /// Argument is a distinct owned expression occurrence.
    Expression(Box<FormulaNode<Target>>),
}

/// Expression shape shared by parsed and stored formulas.
#[derive(Clone, Debug, PartialEq)]
pub enum FormulaNodeKind<Target> {
    /// Typed scalar literal.
    Scalar(ScalarValue),
    /// Unary operator application.
    Unary {
        /// Locale-neutral operator identity.
        operator: UnaryOperator,
        /// Exclusively owned operand occurrence.
        operand: Box<FormulaNode<Target>>,
    },
    /// Binary operator application.
    Binary {
        /// Locale-neutral operator identity.
        operator: BinaryOperator,
        /// Exclusively owned left occurrence.
        left: Box<FormulaNode<Target>>,
        /// Exclusively owned right occurrence.
        right: Box<FormulaNode<Target>>,
    },
    /// Stable function invocation.
    Function {
        /// Stable function identity.
        function_id: FormulaFunctionId,
        /// Ordered arguments, including omitted positions.
        arguments: Vec<FormulaArgument<Target>>,
    },
    /// Reference target specific to the formula's entry state.
    Reference(Target),
}

/// One uniquely owned semantic occurrence in a formula AST.
#[derive(Clone, Debug, PartialEq)]
pub struct FormulaNode<Target> {
    id: FormulaNodeId,
    kind: FormulaNodeKind<Target>,
}

impl<Target> FormulaNode<Target> {
    /// Constructs one formula occurrence.
    #[must_use]
    pub const fn new(id: FormulaNodeId, kind: FormulaNodeKind<Target>) -> Self {
        Self { id, kind }
    }

    /// Returns the formula-local presentation-correspondence identity.
    #[must_use]
    pub const fn id(&self) -> FormulaNodeId {
        self.id
    }

    /// Returns this occurrence's expression kind.
    #[must_use]
    pub const fn kind(&self) -> &FormulaNodeKind<Target> {
        &self.kind
    }
}

/// Invalid occurrence identity invariant in an owned formula tree.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaTreeError {
    /// Two distinct occurrences carry the same formula-local identity.
    DuplicateNodeId(FormulaNodeId),
    /// Occurrence IDs must be dense from zero for compact correspondence.
    NonContiguousNodeId {
        /// Identity expected at this sorted position.
        expected: FormulaNodeId,
        /// Identity actually found.
        actual: FormulaNodeId,
    },
}

impl fmt::Display for FormulaTreeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "invalid formula AST: {self:?}")
    }
}

impl std::error::Error for FormulaTreeError {}

/// Immutable formula AST parameterized by its reference-target representation.
#[derive(Clone, Debug, PartialEq)]
pub struct FormulaAst<Target> {
    ir_version: FormulaIrVersion,
    semantic_contract: SemanticContractVersion,
    root: FormulaNode<Target>,
    node_count: usize,
}

impl<Target> FormulaAst<Target> {
    /// Constructs an owned formula tree with unique dense occurrence IDs.
    ///
    /// Exclusive child ownership establishes tree shape: cycles and shared
    /// child nodes are not representable in ordinary safe Rust.
    ///
    /// # Errors
    ///
    /// Returns [`FormulaTreeError`] when two occurrences reuse an ID or IDs are
    /// not the dense range from zero through the occurrence count.
    pub fn new(
        ir_version: FormulaIrVersion,
        semantic_contract: SemanticContractVersion,
        root: FormulaNode<Target>,
    ) -> Result<Self, FormulaTreeError> {
        let mut node_ids = collect_node_ids(&root);
        validate_node_ids(&mut node_ids)?;
        Ok(Self {
            ir_version,
            semantic_contract,
            root,
            node_count: node_ids.len(),
        })
    }

    /// Returns the durable formula schema version.
    #[must_use]
    pub const fn ir_version(&self) -> FormulaIrVersion {
        self.ir_version
    }

    /// Returns the semantic compatibility contract.
    #[must_use]
    pub const fn semantic_contract(&self) -> SemanticContractVersion {
        self.semantic_contract
    }

    /// Returns the root expression occurrence.
    #[must_use]
    pub const fn root(&self) -> &FormulaNode<Target> {
        &self.root
    }

    /// Returns the number of distinct expression occurrences.
    #[must_use]
    pub const fn node_count(&self) -> usize {
        self.node_count
    }

    pub(crate) fn try_map_targets<Output, Error>(
        &self,
        map_target: &mut impl FnMut(FormulaNodeId, &Target) -> Result<Output, Error>,
        validate_function: &mut impl FnMut(FormulaNodeId, FormulaFunctionId) -> Result<(), Error>,
    ) -> Result<FormulaAst<Output>, Error> {
        let root = map_node(&self.root, map_target, validate_function)?;
        Ok(FormulaAst {
            ir_version: self.ir_version,
            semantic_contract: self.semantic_contract,
            root,
            node_count: self.node_count,
        })
    }
}

/// Locale-neutral formula AST awaiting workbook name resolution.
pub type ParsedFormula = FormulaAst<ParsedReference>;

/// Durable formula AST containing stable, contextual, or broken targets.
pub type Formula = FormulaAst<FormulaReference>;

impl FormulaAst<FormulaReference> {
    /// Returns whether this formula explicitly targets one stable worksheet.
    #[must_use]
    pub fn references_sheet(&self, sheet_id: SheetId) -> bool {
        let mut pending = vec![self.root()];
        while let Some(node) = pending.pop() {
            if matches!(
                node.kind(),
                FormulaNodeKind::Reference(FormulaReference::Cell(cell))
                    if cell.sheet() == &FormulaSheetReference::Sheet(sheet_id)
            ) || matches!(
                node.kind(),
                FormulaNodeKind::Reference(FormulaReference::Name(
                    FormulaNameReference::Unresolved {
                        scope: FormulaNameScope::Worksheet(FormulaSheetReference::Sheet(target)),
                        ..
                    }
                )) if *target == sheet_id
            ) {
                return true;
            }
            push_children(node.kind(), &mut pending);
        }
        false
    }

    /// Returns whether this formula explicitly targets one stable definition.
    #[must_use]
    pub fn references_defined_name(&self, name_id: msheet_next_semantics::DefinedNameId) -> bool {
        let mut pending = vec![self.root()];
        while let Some(node) = pending.pop() {
            if matches!(
                node.kind(),
                FormulaNodeKind::Reference(FormulaReference::Name(
                    FormulaNameReference::Explicit(target)
                )) if *target == name_id
            ) {
                return true;
            }
            push_children(node.kind(), &mut pending);
        }
        false
    }

    /// Returns whether this formula contains a sheet lookup that failed at entry.
    #[must_use]
    pub fn has_broken_sheet_reference(&self) -> bool {
        let mut pending = vec![self.root()];
        while let Some(node) = pending.pop() {
            if matches!(
                node.kind(),
                FormulaNodeKind::Reference(FormulaReference::Cell(cell))
                    if cell.sheet() == &FormulaSheetReference::Broken
            ) || matches!(
                node.kind(),
                FormulaNodeKind::Reference(FormulaReference::Name(
                    FormulaNameReference::Unresolved {
                        scope: FormulaNameScope::Worksheet(FormulaSheetReference::Broken),
                        ..
                    }
                ))
            ) {
                return true;
            }
            push_children(node.kind(), &mut pending);
        }
        false
    }
}

fn collect_node_ids<Target>(root: &FormulaNode<Target>) -> Vec<FormulaNodeId> {
    let mut node_ids = Vec::new();
    let mut pending = vec![root];
    while let Some(node) = pending.pop() {
        node_ids.push(node.id());
        push_children(node.kind(), &mut pending);
    }
    node_ids
}

fn push_children<'node, Target>(
    kind: &'node FormulaNodeKind<Target>,
    pending: &mut Vec<&'node FormulaNode<Target>>,
) {
    match kind {
        FormulaNodeKind::Scalar(_) | FormulaNodeKind::Reference(_) => {}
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
    }
}

fn validate_node_ids(node_ids: &mut [FormulaNodeId]) -> Result<(), FormulaTreeError> {
    node_ids.sort_unstable();
    for pair in node_ids.windows(2) {
        if pair[0] == pair[1] {
            return Err(FormulaTreeError::DuplicateNodeId(pair[0]));
        }
    }
    for (expected, actual) in node_ids.iter().enumerate() {
        let expected = FormulaNodeId::new(expected);
        if expected != *actual {
            return Err(FormulaTreeError::NonContiguousNodeId {
                expected,
                actual: *actual,
            });
        }
    }
    Ok(())
}

fn map_node<Input, Output, Error>(
    node: &FormulaNode<Input>,
    map_target: &mut impl FnMut(FormulaNodeId, &Input) -> Result<Output, Error>,
    validate_function: &mut impl FnMut(FormulaNodeId, FormulaFunctionId) -> Result<(), Error>,
) -> Result<FormulaNode<Output>, Error> {
    let kind = match node.kind() {
        FormulaNodeKind::Scalar(value) => FormulaNodeKind::Scalar(value.clone()),
        FormulaNodeKind::Unary { operator, operand } => FormulaNodeKind::Unary {
            operator: *operator,
            operand: Box::new(map_node(operand, map_target, validate_function)?),
        },
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => FormulaNodeKind::Binary {
            operator: *operator,
            left: Box::new(map_node(left, map_target, validate_function)?),
            right: Box::new(map_node(right, map_target, validate_function)?),
        },
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } => {
            validate_function(node.id(), *function_id)?;
            FormulaNodeKind::Function {
                function_id: *function_id,
                arguments: map_arguments(arguments, map_target, validate_function)?,
            }
        }
        FormulaNodeKind::Reference(target) => {
            FormulaNodeKind::Reference(map_target(node.id(), target)?)
        }
    };
    Ok(FormulaNode::new(node.id(), kind))
}

fn map_arguments<Input, Output, Error>(
    arguments: &[FormulaArgument<Input>],
    map_target: &mut impl FnMut(FormulaNodeId, &Input) -> Result<Output, Error>,
    validate_function: &mut impl FnMut(FormulaNodeId, FormulaFunctionId) -> Result<(), Error>,
) -> Result<Vec<FormulaArgument<Output>>, Error> {
    arguments
        .iter()
        .map(|argument| match argument {
            FormulaArgument::Omitted => Ok(FormulaArgument::Omitted),
            FormulaArgument::Expression(expression) => {
                map_node(expression, map_target, validate_function)
                    .map(|mapped| FormulaArgument::Expression(Box::new(mapped)))
            }
        })
        .collect()
}
