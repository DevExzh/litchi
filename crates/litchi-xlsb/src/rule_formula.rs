//! Check the final tokens as well as text edits. Some workbook builders
//! supply only precompiled formulas.
use crate::formula::{ParsedFormula, Parser, Token, ptg_types};

pub(crate) fn check(formula: &ParsedFormula) -> Result<(), &'static str> {
    // A root reference operation gets PtgMemFunc in the owner's class.
    // The same operation passed as a reference to SUM has no wrapper.
    let tokens = formula
        .rgce
        .strip_prefix(&[ptg_types::PTG_ATTR, 1, 0, 0])
        .unwrap_or(&formula.rgce);
    if tokens.first().is_some_and(|&token| {
        token == ptg_types::PTG_MEM_FUNC || token == ptg_types::PTG_MEM_FUNC + 0x20
    }) {
        return Err("Excel does not accept a wrapped reference operator in a rule formula");
    }
    check_threshold(formula)
}

// Excel can retain a PtgMemFunc in a visual threshold.
pub(crate) fn check_threshold(formula: &ParsedFormula) -> Result<(), &'static str> {
    if !formula.rgcb.is_empty() {
        let tokens = Parser::with_base_cell_and_extra(
            &formula.rgce,
            &formula.rgcb,
            0,
            0,
            crate::raw::Limits::DEFAULT,
        )
        .parse()
        .map_err(|_error| "cannot read the extra data of this rule formula")?;

        if tokens
            .iter()
            .any(|token| matches!(token, Token::Array { .. }))
        {
            return Err("Excel does not accept an array constant in this rule formula");
        }
    }
    Ok(())
}

#[test]
fn existing_operands_survive_flag_edits_but_cannot_be_added_or_replaced() {
    use crate::conditional_formatting::{Formatting, Rule, RuleType};
    use crate::data_validation::{Validation, edit::retained_operands};
    use crate::package::formula::text::Compiler;
    use crate::raw::Limits;
    use crate::writer::data_validation::encode_classic_records;

    let operand = |text| Compiler::compile_shared(text, 0, 0).unwrap();
    let mut source = Formatting::new(vec!["C1".to_owned()]);
    let mut rule = Rule::new(RuleType::Expression, 1);
    rule.formulas.push(operand("(A1,B1)").rgce);
    source.add_rule(rule);
    let mut changed = source.clone();
    changed.rules[0].stop_if_true = true;
    assert!(changed.to_bytes(Limits::DEFAULT).is_err());
    changed
        .classic_bytes(Limits::DEFAULT, Some((&source, &changed)))
        .unwrap();
    changed.rules[0].formulas[0] = operand("(A1,A2)").rgce;
    assert!(
        changed
            .classic_bytes(Limits::DEFAULT, Some((&source, &changed)))
            .is_err()
    );

    let mut source = Validation::new(7, "C1".to_owned());
    source.formula1_binary = Some(operand("(A1,B1)"));
    let mut changed = source.clone();
    changed.allow_blank = !source.allow_blank;
    assert!(encode_classic_records(&changed, Limits::DEFAULT, [false; 2]).is_err());
    encode_classic_records(
        &changed,
        Limits::DEFAULT,
        retained_operands(&source, &changed),
    )
    .unwrap();
    changed.formula1_binary = Some(operand("(A1,A2)"));
    assert!(
        encode_classic_records(
            &changed,
            Limits::DEFAULT,
            retained_operands(&source, &changed)
        )
        .is_err()
    );
}

#[test]
fn a_list_source_uses_a_reference_class_wrapper() {
    use crate::package::formula::text::Compiler;
    use litchi_sheet::formula::classes::Slot;
    let source = Compiler::compile_rule("(A1,B1)", 0, 0, None, Slot::root(true, false)).unwrap();
    assert_eq!(source.rgce[0], ptg_types::PTG_MEM_FUNC);
    assert!(check(&source).is_err());
    assert!(check_threshold(&source).is_ok());
}

#[test]
fn removing_a_neighbour_keeps_the_other_xlsb_rules_operand() {
    use crate::conditional_formatting::{Formatting, Rule, RuleType};
    use crate::package::formula::text::Compiler;
    use crate::raw::Limits;

    let mut group = Formatting::new(vec!["C1".to_owned()]);
    for (priority, formula) in [(1, "A1>0"), (2, "(A1,B1)")] {
        let mut rule = Rule::new(RuleType::Expression, priority);
        rule.formulas
            .push(Compiler::compile_shared(formula, 0, 2).unwrap().rgce);
        group.add_rule(rule);
    }
    let mut changed = group.clone();
    changed.rules.remove(0);
    changed
        .classic_bytes(Limits::DEFAULT, Some((&group, &changed)))
        .unwrap();
    changed.rules[0].formulas[0] = Compiler::compile_shared("(A1,C1)", 0, 2).unwrap().rgce;
    assert!(
        changed
            .classic_bytes(Limits::DEFAULT, Some((&group, &changed)))
            .is_err()
    );
}
