use std::collections::BTreeMap;

use msheet_next_semantics::{
    CellAddress, CellCoordinate, DateOrder, DateSystem, LocaleId, ScalarValue,
    SemanticContractVersion, SheetId, WorkbookSemanticSettings,
};

use super::{CommandResult, SheetIdAllocator, WorkbookCommand, execute_command};
use crate::defined_name::DefinedNameIdAllocator;
use crate::spill::SpillProtection;
use crate::{CanonicalWorkbook, CellContent, PrepareError, SheetName, Worksheet};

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

fn spill_protection(anchor: CellAddress, child: CellAddress) -> SpillProtection {
    SpillProtection::from_owners(&BTreeMap::from([(anchor, anchor), (child, anchor)]))
}

#[test]
fn direct_write_to_a_published_spill_child_is_rejected() {
    let mut canonical = workbook();
    let anchor = address(0, 0);
    let child = address(0, 1);
    let mut protection = spill_protection(anchor, child);
    let mut sheet_ids = SheetIdAllocator::new(Some(2));
    let mut name_ids = DefinedNameIdAllocator::new(Some(1));

    let result = execute_command(
        &mut canonical,
        WorkbookCommand::SetCellLiteral {
            address: child,
            value: ScalarValue::Boolean(true),
        },
        &mut sheet_ids,
        &mut name_ids,
        &mut protection,
    );

    assert_eq!(
        result,
        Err(PrepareError::SpillChildDestination {
            address: child,
            anchor,
        })
    );
    assert_eq!(canonical.cell(child), None);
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
    let mut protection = spill_protection(anchor, child);
    let mut sheet_ids = SheetIdAllocator::new(Some(2));
    let mut name_ids = DefinedNameIdAllocator::new(Some(1));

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
        &mut sheet_ids,
        &mut name_ids,
        &mut protection,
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
