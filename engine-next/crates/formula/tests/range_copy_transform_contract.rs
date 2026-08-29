//! Formula-reference contracts for rectangular range copies.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, Formula, FormulaCellReference, FormulaIrVersion, FormulaLookupName,
    FormulaNameReference, FormulaNode, FormulaNodeId, FormulaNodeKind, FormulaReference,
    FormulaSheetReference,
};
use msheet_next_semantics::{DefinedNameId, SemanticContractVersion, SheetId};

fn formula(reference: FormulaReference) -> Result<Formula, Box<dyn Error>> {
    Ok(Formula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(FormulaNodeId::new(0), FormulaNodeKind::Reference(reference)),
    )?)
}

fn only_reference(formula: &Formula) -> Result<&FormulaReference, Box<dyn Error>> {
    match formula.root().kind() {
        FormulaNodeKind::Reference(reference) => Ok(reference),
        _ => Err("fixture formula must contain one reference".into()),
    }
}

#[test]
fn copied_cell_references_keep_their_encoded_relative_and_absolute_axes()
-> Result<(), Box<dyn Error>> {
    let original = formula(FormulaReference::Cell(FormulaCellReference::new(
        FormulaSheetReference::Current,
        AxisReference::Relative(-1),
        AxisReference::Absolute(4),
    )))?;

    assert_eq!(original.copy_range(&mut |_| None), original);
    Ok(())
}

#[test]
fn copy_rewrites_only_selected_contextual_name_lookups() -> Result<(), Box<dyn Error>> {
    let rate = FormulaLookupName::from_normalized("rate")?;
    let rate_copy = FormulaLookupName::from_normalized("rate-copy")?;
    let contextual = formula(FormulaReference::Name(FormulaNameReference::Contextual(
        rate.clone(),
    )))?;
    let copied = contextual.copy_range(&mut |lookup| (lookup == &rate).then(|| rate_copy.clone()));
    assert_eq!(
        only_reference(&copied)?,
        &FormulaReference::Name(FormulaNameReference::Contextual(rate_copy))
    );

    for retained in [
        FormulaReference::Name(FormulaNameReference::Explicit(DefinedNameId::new(7)?)),
        FormulaReference::Cell(FormulaCellReference::new(
            FormulaSheetReference::Sheet(SheetId::new(2)?),
            AxisReference::Absolute(1),
            AxisReference::Absolute(2),
        )),
        FormulaReference::DeletedCell,
    ] {
        let original = formula(retained)?;
        assert_eq!(
            original.copy_range(&mut |_| FormulaLookupName::from_normalized("unused").ok()),
            original
        );
    }
    Ok(())
}
