use std::collections::BTreeMap;

use msheet_next_formula::{
    FormulaIrVersion, FormulaNode, FormulaNodeId, FormulaNodeKind, ParsedFormula,
};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, DateOrder, DateSystem, LocaleId, ScalarValue,
    SemanticContractVersion, SheetId, WorkbookSemanticSettings,
};

use super::{
    CommandIdentityAllocators, CommandResult, SheetIdAllocator, WorkbookCommand, execute_command,
};
use crate::defined_name::DefinedNameIdAllocator;
use crate::spill::SpillClaims;
use crate::table::{TableColumnIdAllocator, TableIdAllocator};
use crate::{CanonicalWorkbook, CellContent, SheetName, Worksheet};

fn workbook() -> CanonicalWorkbook {
    CanonicalWorkbook::new(
        WorkbookSemanticSettings::new(
            SemanticContractVersion::MsheetFormulaV1,
            DateSystem::Excel1900,
            LocaleId::new("en-US").expect("fixture locale is valid"),
            DateOrder::MonthDayYear,
        ),
        Worksheet::new(
            SheetId::new(1).expect("fixture identity is non-zero"),
            SheetName::from_normalized("sheet1").expect("fixture name is valid"),
        ),
    )
}

fn address(row: u32, column: u32) -> CellAddress {
    CellAddress::new(
        SheetId::new(1).expect("fixture identity is non-zero"),
        CellCoordinate::new(row, column),
    )
}

fn spill_claims(anchor: CellAddress, child: CellAddress) -> SpillClaims {
    SpillClaims::from_projection(
        vec![anchor],
        &BTreeMap::from([(anchor, anchor), (child, anchor)]),
    )
}

fn scalar_formula(value: ScalarValue) -> ParsedFormula {
    ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(FormulaNodeId::new(0), FormulaNodeKind::Scalar(value)),
    )
    .expect("fixture formula is valid")
}

#[test]
fn direct_write_to_a_published_spill_child_becomes_canonical_content() {
    let mut canonical = workbook();
    let anchor = address(0, 0);
    let child = address(0, 1);
    let mut claims = spill_claims(anchor, child);
    let mut sheet_ids = SheetIdAllocator::new(Some(2));
    let mut name_ids = DefinedNameIdAllocator::new(Some(1));
    let mut table_ids = TableIdAllocator::new(Some(1));
    let mut column_ids = TableColumnIdAllocator::new(Some(1));

    let result = execute_command(
        &mut canonical,
        WorkbookCommand::SetCellLiteral {
            address: child,
            value: ScalarValue::Boolean(true),
        },
        CommandIdentityAllocators {
            sheet: &mut sheet_ids,
            defined_name: &mut name_ids,
            table: &mut table_ids,
            table_column: &mut column_ids,
        },
        &mut claims,
    );

    assert_eq!(result, Ok(CommandResult::CellLiteralSet { address: child }));
    assert_eq!(
        canonical.cell(child),
        Some(&CellContent::Literal(ScalarValue::Boolean(true)))
    );
    assert!(claims.priority().is_empty());
    assert_eq!(claims.child_owner(child), None);
}

#[test]
fn direct_formula_write_to_a_spill_child_becomes_a_new_contender() {
    let mut canonical = workbook();
    let anchor = address(0, 0);
    let child = address(0, 1);
    let mut claims = spill_claims(anchor, child);
    let mut sheet_ids = SheetIdAllocator::new(Some(2));
    let mut name_ids = DefinedNameIdAllocator::new(Some(1));
    let mut table_ids = TableIdAllocator::new(Some(1));
    let mut column_ids = TableColumnIdAllocator::new(Some(1));

    let result = execute_command(
        &mut canonical,
        WorkbookCommand::SetCellFormula {
            address: child,
            formula: scalar_formula(ScalarValue::Boolean(true)),
        },
        CommandIdentityAllocators {
            sheet: &mut sheet_ids,
            defined_name: &mut name_ids,
            table: &mut table_ids,
            table_column: &mut column_ids,
        },
        &mut claims,
    );

    assert_eq!(result, Ok(CommandResult::CellFormulaSet { address: child }));
    assert!(matches!(
        canonical.cell(child),
        Some(CellContent::Formula { .. })
    ));
    assert_eq!(claims.priority(), &[child]);
    assert_eq!(claims.child_owner(child), None);
}

#[test]
fn clearing_a_published_spill_child_is_a_no_op_for_the_claim() {
    let mut canonical = workbook();
    let anchor = address(0, 0);
    let child = address(0, 1);
    let mut claims = spill_claims(anchor, child);
    let mut sheet_ids = SheetIdAllocator::new(Some(2));
    let mut name_ids = DefinedNameIdAllocator::new(Some(1));
    let mut table_ids = TableIdAllocator::new(Some(1));
    let mut column_ids = TableColumnIdAllocator::new(Some(1));

    let result = execute_command(
        &mut canonical,
        WorkbookCommand::ClearCell { address: child },
        CommandIdentityAllocators {
            sheet: &mut sheet_ids,
            defined_name: &mut name_ids,
            table: &mut table_ids,
            table_column: &mut column_ids,
        },
        &mut claims,
    );

    assert_eq!(result, Ok(CommandResult::CellCleared { address: child }));
    assert_eq!(canonical.cell(child), None);
    assert_eq!(claims.priority(), &[anchor]);
    assert_eq!(claims.child_owner(child), Some(anchor));
}

#[test]
fn batch_may_replace_an_anchor_before_writing_its_former_child() {
    let mut canonical = workbook();
    let anchor = address(0, 0);
    let child = address(0, 1);
    canonical
        .sheet_mut(anchor.sheet_id())
        .expect("fixture sheet exists")
        .set_literal(anchor.coordinate(), ScalarValue::Boolean(true));
    let mut claims = spill_claims(anchor, child);
    let mut sheet_ids = SheetIdAllocator::new(Some(2));
    let mut name_ids = DefinedNameIdAllocator::new(Some(1));
    let mut table_ids = TableIdAllocator::new(Some(1));
    let mut column_ids = TableColumnIdAllocator::new(Some(1));

    let result = execute_command(
        &mut canonical,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::ClearCell { address: anchor },
                WorkbookCommand::SetCellLiteral {
                    address: child,
                    value: ScalarValue::Text("replacement".to_owned()),
                },
            ],
        },
        CommandIdentityAllocators {
            sheet: &mut sheet_ids,
            defined_name: &mut name_ids,
            table: &mut table_ids,
            table_column: &mut column_ids,
        },
        &mut claims,
    );

    assert_eq!(
        result,
        Ok(CommandResult::Batch(vec![
            CommandResult::CellCleared { address: anchor },
            CommandResult::CellLiteralSet { address: child },
        ]))
    );
    assert_eq!(canonical.cell(anchor), None);
    assert_eq!(
        canonical.cell(child),
        Some(&CellContent::Literal(ScalarValue::Text(
            "replacement".to_owned()
        )))
    );
}
