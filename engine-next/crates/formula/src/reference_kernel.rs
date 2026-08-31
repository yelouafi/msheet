//! Rebuild-time resolution and evaluation for the active reference kernel.

use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellRange, DefinedNameId, ScalarValue, SheetId, SpreadsheetError,
    TableColumnId, TableId,
};

use crate::evaluation::{evaluate_binary, evaluate_unary};
use crate::function::{FormulaReferenceReader, FunctionInput, FunctionValue, evaluate_function};
use crate::{
    AxisReference, Formula, FormulaArgument, FormulaCellReference, FormulaLookupName,
    FormulaNameReference, FormulaNameScope, FormulaNode, FormulaNodeId, FormulaNodeKind,
    FormulaRangeReference, FormulaReference, FormulaSheetReference, FormulaStructuredReference,
    StructuredReferenceKind,
};

/// Concrete result of resolving one direct cell-reference occurrence.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ResolvedCellTarget {
    /// Exact cell in the candidate workbook.
    Cell(CellAddress),
    /// Exact bounded rectangular range in the candidate workbook.
    Range(CellRange),
    /// Missing sheet or out-of-domain relative coordinate.
    Invalid,
    /// Missing explicit definition or unresolved contextual lookup.
    MissingName,
}

/// Candidate result of resolving one retained defined-name identity or lookup.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaDefinedNameTarget {
    /// Current direct-cell target.
    Cell(CellAddress),
    /// Once-valid target permanently invalidated by structural deletion.
    DeletedCell,
}

/// Rebuild-local resolved occurrence targets for one formula cell.
#[derive(Clone, Debug)]
pub struct ResolvedCellReferences {
    targets: Vec<(FormulaNodeId, ResolvedCellTarget)>,
}

/// Exact cell and bounded-range dependencies observed or known for one formula.
#[derive(Clone, Debug, Default, Eq, PartialEq)]
pub struct FormulaDependencySet {
    cells: Vec<CellAddress>,
    ranges: Vec<CellRange>,
}

impl FormulaDependencySet {
    /// Iterates exact cell dependencies in deterministic order.
    pub fn cells(&self) -> impl Iterator<Item = CellAddress> + '_ {
        self.cells.iter().copied()
    }

    /// Iterates exact bounded-range dependencies in deterministic order.
    pub fn ranges(&self) -> impl Iterator<Item = CellRange> + '_ {
        self.ranges.iter().copied()
    }

    /// Returns the set union while preserving deterministic first-observation order for ranges.
    #[must_use]
    pub fn merged(&self, other: &Self) -> Self {
        let mut merged = self.clone();
        for cell in &other.cells {
            merged.record_cell(*cell);
        }
        for range in &other.ranges {
            merged.record_range(*range);
        }
        merged
    }

    fn record_cell(&mut self, address: CellAddress) {
        match self.cells.binary_search(&address) {
            Ok(_) => {}
            Err(index) => self.cells.insert(index, address),
        }
    }

    fn record_range(&mut self, range: CellRange) {
        if !self.ranges.contains(&range) {
            self.ranges.push(range);
        }
    }
}

impl ResolvedCellReferences {
    /// Returns the target of one stored reference occurrence.
    #[must_use]
    pub fn target(&self, node_id: FormulaNodeId) -> Option<ResolvedCellTarget> {
        self.targets
            .binary_search_by_key(&node_id, |target| target.0)
            .ok()
            .and_then(|index| self.targets.get(index))
            .map(|target| target.1)
    }

    /// Iterates exact resolved cell dependencies in occurrence order.
    pub fn resolved_cells(&self) -> impl Iterator<Item = CellAddress> + '_ {
        self.targets.iter().filter_map(|target| match target.1 {
            ResolvedCellTarget::Cell(address) => Some(address),
            ResolvedCellTarget::Range(_)
            | ResolvedCellTarget::Invalid
            | ResolvedCellTarget::MissingName => None,
        })
    }

    /// Iterates exact resolved range dependencies in occurrence order.
    pub fn resolved_ranges(&self) -> impl Iterator<Item = CellRange> + '_ {
        self.targets.iter().filter_map(|target| match target.1 {
            ResolvedCellTarget::Range(range) => Some(range),
            ResolvedCellTarget::Cell(_)
            | ResolvedCellTarget::Invalid
            | ResolvedCellTarget::MissingName => None,
        })
    }
}

/// Candidate lookup boundary for rebuild-time reference resolution.
pub trait ReferenceKernelEnvironment {
    /// Returns whether a stable sheet identity belongs to the candidate.
    fn contains_sheet(&self, sheet_id: SheetId) -> bool;

    /// Returns the target of one exact retained definition identity.
    fn resolve_explicit_name(&self, name_id: DefinedNameId) -> Option<FormulaDefinedNameTarget>;

    /// Resolves a placement-contextual worksheet-first, then workbook lookup.
    fn resolve_contextual_name(
        &self,
        sheet_id: SheetId,
        name: &FormulaLookupName,
    ) -> Option<FormulaDefinedNameTarget>;

    /// Resolves a stable table column to its current data-body range.
    fn resolve_table_column(
        &self,
        _table_id: TableId,
        _column_id: TableColumnId,
    ) -> Option<CellRange> {
        None
    }

    /// Resolves a stable column at the containing formula's current data row.
    fn resolve_table_current_row(
        &self,
        _table_id: TableId,
        _column_id: TableColumnId,
        _formula_address: CellAddress,
    ) -> Option<CellAddress> {
        None
    }
}

/// Resolves stored references from their containing cell address.
#[derive(Clone, Copy, Debug, Default)]
pub struct ReferenceKernelFormulaResolver;

impl ReferenceKernelFormulaResolver {
    /// Resolves direct cell and defined-name occurrences against a candidate.
    #[must_use]
    pub fn resolve(
        formula: &Formula,
        address: CellAddress,
        environment: &impl ReferenceKernelEnvironment,
    ) -> ResolvedCellReferences {
        let mut targets = Vec::new();
        resolve_node(formula.root(), address, environment, &mut targets);
        targets.sort_by_key(|target| target.0);
        ResolvedCellReferences { targets }
    }
}

/// Computes the dependency seed that is knowable without evaluating dynamic selectors.
#[derive(Clone, Copy, Debug, Default)]
pub struct ReferenceKernelFormulaDependencyResolver;

impl ReferenceKernelFormulaDependencyResolver {
    /// Collects all statically consumed references, excluding the source handle of `INDEX`.
    #[must_use]
    pub fn initial_dependencies(
        formula: &Formula,
        references: &ResolvedCellReferences,
    ) -> FormulaDependencySet {
        let mut dependencies = FormulaDependencySet::default();
        collect_initial_dependencies(formula.root(), references, &mut dependencies);
        dependencies
    }
}

/// Scalar result and the exact workbook reads performed while evaluating it.
pub struct ReferenceKernelEvaluation {
    value: ScalarValue,
    dependencies: FormulaDependencySet,
}

impl ReferenceKernelEvaluation {
    /// Returns the calculated scalar result.
    #[must_use]
    pub const fn value(&self) -> &ScalarValue {
        &self.value
    }

    /// Returns the exact references consumed during evaluation.
    #[must_use]
    pub const fn dependencies(&self) -> &FormulaDependencySet {
        &self.dependencies
    }

    /// Splits the result into its calculated value and exact consumed references.
    #[must_use]
    pub fn into_parts(self) -> (ScalarValue, FormulaDependencySet) {
        (self.value, self.dependencies)
    }
}

/// Evaluates the active formula subset using rebuild-local resolved references.
#[derive(Clone, Copy, Debug, Default)]
pub struct ReferenceKernelFormulaEvaluator;

impl ReferenceKernelFormulaEvaluator {
    /// Evaluates registered scalar functions with occurrence-keyed random values.
    #[must_use]
    pub fn evaluate(
        formula: &Formula,
        references: &ResolvedCellReferences,
        mut reader: impl FormulaReferenceReader,
        mut random_value: impl FnMut(FormulaNodeId) -> Option<ScalarValue>,
    ) -> ScalarValue {
        scalarize_result(
            evaluate_node(formula.root(), references, &mut reader, &mut random_value),
            &mut reader,
        )
    }

    /// Evaluates a formula and records only the cell or range handles actually consumed.
    #[must_use]
    pub fn evaluate_with_dependencies(
        formula: &Formula,
        references: &ResolvedCellReferences,
        mut reader: impl FormulaReferenceReader,
        mut random_value: impl FnMut(FormulaNodeId) -> Option<ScalarValue>,
    ) -> ReferenceKernelEvaluation {
        let mut dependencies = FormulaDependencySet::default();
        let mut reader = TracingReferenceReader {
            inner: &mut reader,
            dependencies: &mut dependencies,
        };
        let value = scalarize_result(
            evaluate_node(formula.root(), references, &mut reader, &mut random_value),
            &mut reader,
        );
        ReferenceKernelEvaluation {
            value,
            dependencies,
        }
    }
}

struct TracingReferenceReader<'a, Reader> {
    inner: &'a mut Reader,
    dependencies: &'a mut FormulaDependencySet,
}

impl<Reader: FormulaReferenceReader> FormulaReferenceReader for TracingReferenceReader<'_, Reader> {
    fn read_cell(&mut self, address: CellAddress) -> Option<ScalarValue> {
        self.dependencies.record_cell(address);
        self.inner.read_cell(address)
    }

    fn visit_range(&mut self, range: CellRange, visitor: &mut dyn FnMut(&ScalarValue) -> bool) {
        self.dependencies.record_range(range);
        self.inner.visit_range(range, visitor);
    }

    fn visit_range_positions(
        &mut self,
        range: CellRange,
        visitor: &mut dyn FnMut(&ScalarValue) -> bool,
    ) {
        self.dependencies.record_range(range);
        self.inner.visit_range_positions(range, visitor);
    }
}

fn collect_initial_dependencies(
    node: &FormulaNode<FormulaReference>,
    references: &ResolvedCellReferences,
    dependencies: &mut FormulaDependencySet,
) {
    match node.kind() {
        FormulaNodeKind::Scalar(_) => {}
        FormulaNodeKind::Unary { operand, .. } => {
            collect_initial_dependencies(operand, references, dependencies);
        }
        FormulaNodeKind::Binary { left, right, .. } => {
            collect_initial_dependencies(left, references, dependencies);
            collect_initial_dependencies(right, references, dependencies);
        }
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } => {
            for (index, argument) in arguments.iter().enumerate() {
                if *function_id == crate::FormulaFunctionId::INDEX && index == 0 {
                    continue;
                }
                if let FormulaArgument::Expression(expression) = argument {
                    collect_initial_dependencies(expression, references, dependencies);
                }
            }
        }
        FormulaNodeKind::Reference(_) => match references.target(node.id()) {
            Some(ResolvedCellTarget::Cell(address)) => dependencies.record_cell(address),
            Some(ResolvedCellTarget::Range(range)) => dependencies.record_range(range),
            Some(ResolvedCellTarget::Invalid | ResolvedCellTarget::MissingName) | None => {}
        },
    }
}

fn resolve_node(
    node: &FormulaNode<FormulaReference>,
    address: CellAddress,
    environment: &impl ReferenceKernelEnvironment,
    targets: &mut Vec<(FormulaNodeId, ResolvedCellTarget)>,
) {
    match node.kind() {
        FormulaNodeKind::Scalar(_) => {}
        FormulaNodeKind::Unary { operand, .. } => {
            resolve_node(operand, address, environment, targets);
        }
        FormulaNodeKind::Binary { left, right, .. } => {
            resolve_node(left, address, environment, targets);
            resolve_node(right, address, environment, targets);
        }
        FormulaNodeKind::Function { arguments, .. } => {
            for argument in arguments {
                if let FormulaArgument::Expression(expression) = argument {
                    resolve_node(expression, address, environment, targets);
                }
            }
        }
        FormulaNodeKind::Reference(FormulaReference::Cell(reference)) => {
            targets.push((
                node.id(),
                resolve_cell(reference, address, &mut |sheet_id| {
                    environment.contains_sheet(sheet_id)
                }),
            ));
        }
        FormulaNodeKind::Reference(FormulaReference::Range(reference)) => {
            targets.push((node.id(), resolve_range(reference, address, environment)));
        }
        FormulaNodeKind::Reference(
            FormulaReference::InvalidCell
            | FormulaReference::DeletedCell
            | FormulaReference::InvalidRange
            | FormulaReference::DeletedRange,
        ) => {
            targets.push((node.id(), ResolvedCellTarget::Invalid));
        }
        FormulaNodeKind::Reference(FormulaReference::Name(reference)) => {
            targets.push((node.id(), resolve_name(reference, address, environment)));
        }
        FormulaNodeKind::Reference(FormulaReference::Structured(reference)) => {
            targets.push((
                node.id(),
                resolve_structured(reference, address, environment),
            ));
        }
    }
}

fn resolve_structured(
    reference: &FormulaStructuredReference,
    address: CellAddress,
    environment: &impl ReferenceKernelEnvironment,
) -> ResolvedCellTarget {
    let FormulaStructuredReference::Bound {
        table_id,
        column_id,
        kind,
    } = reference
    else {
        return ResolvedCellTarget::MissingName;
    };
    match kind {
        StructuredReferenceKind::Column => environment
            .resolve_table_column(*table_id, *column_id)
            .map_or(ResolvedCellTarget::Invalid, ResolvedCellTarget::Range),
        StructuredReferenceKind::CurrentRow => environment
            .resolve_table_current_row(*table_id, *column_id, address)
            .map_or(ResolvedCellTarget::Invalid, ResolvedCellTarget::Cell),
    }
}

fn resolve_range(
    reference: &FormulaRangeReference,
    address: CellAddress,
    environment: &impl ReferenceKernelEnvironment,
) -> ResolvedCellTarget {
    let Some(first) = resolve_coordinate(
        address.coordinate(),
        reference.first_row(),
        reference.first_column(),
    ) else {
        return ResolvedCellTarget::Invalid;
    };
    let Some(second) = resolve_coordinate(
        address.coordinate(),
        reference.second_row(),
        reference.second_column(),
    ) else {
        return ResolvedCellTarget::Invalid;
    };
    let sheet_id = match reference.sheet() {
        FormulaSheetReference::Current => Some(address.sheet_id()),
        FormulaSheetReference::Sheet(sheet_id) => {
            environment.contains_sheet(*sheet_id).then_some(*sheet_id)
        }
        FormulaSheetReference::Broken => None,
    };
    let Some(sheet_id) = sheet_id else {
        return ResolvedCellTarget::Invalid;
    };
    let start = CellCoordinate::new(
        first.row().min(second.row()),
        first.column().min(second.column()),
    );
    let Some(end_row) = first.row().max(second.row()).checked_add(1) else {
        return ResolvedCellTarget::Invalid;
    };
    let Some(end_column) = first.column().max(second.column()).checked_add(1) else {
        return ResolvedCellTarget::Invalid;
    };
    CellRange::new(sheet_id, start, CellCoordinate::new(end_row, end_column))
        .map_or(ResolvedCellTarget::Invalid, ResolvedCellTarget::Range)
}

fn resolve_name(
    reference: &FormulaNameReference,
    address: CellAddress,
    environment: &impl ReferenceKernelEnvironment,
) -> ResolvedCellTarget {
    let target = match reference {
        FormulaNameReference::Contextual(name) => {
            environment.resolve_contextual_name(address.sheet_id(), name)
        }
        FormulaNameReference::Explicit(name_id) => environment.resolve_explicit_name(*name_id),
        FormulaNameReference::Unresolved { scope, .. } => {
            return match scope {
                FormulaNameScope::Workbook => ResolvedCellTarget::MissingName,
                FormulaNameScope::Worksheet(FormulaSheetReference::Broken) => {
                    ResolvedCellTarget::Invalid
                }
                FormulaNameScope::Worksheet(FormulaSheetReference::Current) => {
                    unresolved_worksheet_name(address.sheet_id(), environment)
                }
                FormulaNameScope::Worksheet(FormulaSheetReference::Sheet(sheet_id)) => {
                    unresolved_worksheet_name(*sheet_id, environment)
                }
            };
        }
    };
    match target {
        None => ResolvedCellTarget::MissingName,
        Some(FormulaDefinedNameTarget::DeletedCell) => ResolvedCellTarget::Invalid,
        Some(FormulaDefinedNameTarget::Cell(target)) => {
            if environment.contains_sheet(target.sheet_id()) {
                ResolvedCellTarget::Cell(target)
            } else {
                ResolvedCellTarget::Invalid
            }
        }
    }
}

fn unresolved_worksheet_name(
    sheet_id: SheetId,
    environment: &impl ReferenceKernelEnvironment,
) -> ResolvedCellTarget {
    if environment.contains_sheet(sheet_id) {
        ResolvedCellTarget::MissingName
    } else {
        ResolvedCellTarget::Invalid
    }
}

fn resolve_cell(
    reference: &FormulaCellReference,
    address: CellAddress,
    contains_sheet: &mut impl FnMut(SheetId) -> bool,
) -> ResolvedCellTarget {
    let Some(coordinate) =
        resolve_coordinate(address.coordinate(), reference.row(), reference.column())
    else {
        return ResolvedCellTarget::Invalid;
    };
    let sheet_id = match reference.sheet() {
        FormulaSheetReference::Current => Some(address.sheet_id()),
        FormulaSheetReference::Sheet(sheet_id) => contains_sheet(*sheet_id).then_some(*sheet_id),
        FormulaSheetReference::Broken => None,
    };
    sheet_id.map_or(ResolvedCellTarget::Invalid, |sheet_id| {
        ResolvedCellTarget::Cell(CellAddress::new(sheet_id, coordinate))
    })
}

fn resolve_coordinate(
    anchor: CellCoordinate,
    row: AxisReference,
    column: AxisReference,
) -> Option<CellCoordinate> {
    Some(CellCoordinate::new(
        resolve_axis(anchor.row(), row)?,
        resolve_axis(anchor.column(), column)?,
    ))
}

fn resolve_axis(anchor: u32, reference: AxisReference) -> Option<u32> {
    match reference {
        AxisReference::Absolute(index) => Some(index),
        AxisReference::Relative(offset) => {
            u32::try_from(i64::from(anchor) + i64::from(offset)).ok()
        }
    }
}

fn evaluate_node(
    node: &FormulaNode<FormulaReference>,
    references: &ResolvedCellReferences,
    reader: &mut impl FormulaReferenceReader,
    random_value: &mut impl FnMut(FormulaNodeId) -> Option<ScalarValue>,
) -> FunctionValue {
    match node.kind() {
        FormulaNodeKind::Scalar(value) => FunctionValue::Scalar(value.clone()),
        FormulaNodeKind::Unary { operator, operand } => {
            let operand = evaluate_node(operand, references, reader, random_value);
            FunctionValue::Scalar(evaluate_unary(
                *operator,
                &scalarize_result(operand, reader),
            ))
        }
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => {
            let left = evaluate_node(left, references, reader, random_value);
            let left = scalarize_result(left, reader);
            let right = evaluate_node(right, references, reader, random_value);
            let right = scalarize_result(right, reader);
            FunctionValue::Scalar(evaluate_binary(*operator, &left, &right))
        }
        FormulaNodeKind::Reference(_) => evaluate_reference(node.id(), references),
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } => evaluate_function(
            *function_id,
            arguments.len(),
            |input, reader| match input {
                FunctionInput::Argument(index) => {
                    arguments.get(index).and_then(|argument| match argument {
                        FormulaArgument::Omitted => None,
                        FormulaArgument::Expression(expression) => {
                            Some(evaluate_node(expression, references, reader, random_value))
                        }
                    })
                }
                FunctionInput::EpochRandom => random_value(node.id()).map(FunctionValue::Scalar),
            },
            reader,
        ),
    }
}

fn evaluate_reference(
    node_id: FormulaNodeId,
    references: &ResolvedCellReferences,
) -> FunctionValue {
    match references.target(node_id) {
        Some(ResolvedCellTarget::Cell(address)) => FunctionValue::Cell(address),
        Some(ResolvedCellTarget::Range(range)) => FunctionValue::Range(range),
        Some(ResolvedCellTarget::Invalid) => {
            FunctionValue::Scalar(ScalarValue::Error(SpreadsheetError::Reference))
        }
        Some(ResolvedCellTarget::MissingName) => {
            FunctionValue::Scalar(ScalarValue::Error(SpreadsheetError::Name))
        }
        None => FunctionValue::Scalar(ScalarValue::Error(SpreadsheetError::Calculation)),
    }
}

fn scalarize_result(value: FunctionValue, reader: &mut impl FormulaReferenceReader) -> ScalarValue {
    match value {
        FunctionValue::Scalar(value) => value,
        FunctionValue::Cell(address) => reader
            .read_cell(address)
            .unwrap_or(ScalarValue::Error(SpreadsheetError::Reference)),
        FunctionValue::Range(_) => ScalarValue::Error(SpreadsheetError::Value),
    }
}
