//! Classic worksheet rules use the same name ordinals as cells. Relative
//! references count from the first range of a validation and from the corner
//! of the box around all ranges of a conditional format.
use super::write::compile_names;
use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};
use crate::sheet::formula::{Expr, Target, text};
use crate::sheet::model::{
    CfRule, CompareOp, ConditionalFormat, DvKind, Dxf, Range, Sheet, Validation,
};
use litchi_core::FileFormat;
use litchi_sheet::formula::{classes::Slot, rule};
use litchi_xlsb::package::formula::text::BuilderContext;
use litchi_xlsb::{
    conditional_formatting as cf, data_validation as dv, formula::ParsedFormula, raw::Limits,
};
use litchi_xlsx::authoring::ObjectParts;
use std::collections::{HashMap, HashSet};

fn ranges<'a>(refs: impl Iterator<Item = &'a str>) -> Option<Vec<Range>> {
    let out = refs.map(Range::parse).collect::<Option<Vec<_>>>()?;
    (!out.is_empty()).then_some(out)
}

/// Some XLSB readers render BrtDVal operands relative to A1 even when the
/// validation starts elsewhere. Preserve the first-range offsets for readers
/// that honor them and identify rules whose two interpretations can differ.
fn report_validation_origin(
    v: &Validation,
    sheet: usize,
    index: usize,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let Some(base) = v.ranges.first() else {
        return Ok(());
    };
    let mut affected = false;
    for expr in v.formula1.iter().chain(&v.formula2) {
        expr.walk(&mut |node| {
            let Expr::Reference(reference) = node else {
                return;
            };
            let (first, last, rows, cols) = match reference.target {
                Target::Cell(c) => (c, c, true, true),
                Target::Area(a, b) => (a, b, true, true),
                Target::Columns(a, b) => (a, b, false, true),
                Target::Rows(a, b) => (a, b, true, false),
                Target::Error => return,
            };
            affected |= (rows && base.first_row != 0 && !(first.row_absolute && last.row_absolute))
                || (cols
                    && base.first_column != 0
                    && !(first.column_absolute && last.column_absolute));
        });
    }
    if affected {
        rec.degraded(
            Category::DataValidation,
            Location::SheetObject { sheet, index },
            Reason::XlsbValidationOrigin,
        )?;
    }
    Ok(())
}

fn validation_of(v: &dv::Validation) -> Option<Validation> {
    if v.ime_mode != 0 {
        return None;
    }
    let parse = |formula: Option<&str>, binary: bool| -> Option<Option<Expr>> {
        match formula {
            Some(s) => text::parse(s).ok().map(Some),
            None if binary => None,
            None => Some(None),
        }
    };
    let mut first = if let Some(list) = &v.list_formula {
        if list.contains('"') {
            return None;
        }
        Some(Expr::Text(list.clone()))
    } else {
        parse(v.formula1.as_deref(), v.formula1_binary.is_some())?
    };
    if v.string_list
        && let Some(Expr::Text(list)) = &mut first
        && list.contains('\0')
    {
        if list.contains(',') {
            return None;
        }
        *list = list.replace('\0', ",");
    }
    Some(Validation {
        ranges: ranges(v.cell_ranges.split_whitespace())?,
        kind: DvKind::from_code(v.validation_type),
        operator: CompareOp::from_code(v.operator),
        error_style: v.error_style,
        allow_blank: v.allow_blank,
        show_dropdown: v.show_dropdown,
        show_input: v.show_input_message,
        show_error: v.show_error_message,
        prompt_title: v.input_title.clone(),
        prompt: v.input_text.clone(),
        error_title: v.error_title.clone(),
        error: v.error_text.clone(),
        formula1: first,
        formula2: parse(v.formula2.as_deref(), v.formula2_binary.is_some())?,
    })
}

/// The rule with whether it loses something.
fn conditional_of(
    group: &cf::Formatting,
    rule: &cf::Rule,
    styles: &[(Dxf, bool)],
) -> Option<(ConditionalFormat, bool)> {
    if group.pivot_only
        || rule.extension14.is_some()
        || rule.classic_extension_guid.is_some()
        || rule.formula_texts.len() != rule.formulas.len()
    {
        return None;
    }
    let mut formulas = rule
        .formula_texts
        .iter()
        .map(|s| text::parse(s).ok())
        .collect::<Option<Vec<_>>>()?;
    let mut lossy = false;
    let value = match rule.rule_type {
        // Excel stores the test of its named kinds, such as "contains text"
        // or "is blank", as an ordinary formula.
        cf::RuleType::Expression if formulas.len() == 1 => {
            lossy = rule.template != 1;
            CfRule::Expression(formulas.remove(0))
        },
        cf::RuleType::CellIs if rule.template == 0 && !formulas.is_empty() => CfRule::CellIs {
            operator: CompareOp::from_code(rule.operator?.checked_sub(1)?),
            formulas,
        },
        cf::RuleType::TopN if formulas.is_empty() => CfRule::Top {
            top: !rule.bottom,
            percent: rule.percent,
            rank: u16::try_from(rule.parameter).ok()?,
        },
        _ => return None,
    };
    let style = match rule.dxf_id {
        None => Dxf::default(),
        Some(id) => {
            let (style, partial) = styles.get(id as usize)?;
            lossy |= *partial;
            style.clone()
        },
    };
    let format = ConditionalFormat {
        ranges: ranges(group.ranges.iter().map(String::as_str))?,
        rule: value,
        style,
        stop_if_true: rule.stop_if_true,
    };
    Some((format, lossy))
}

/// Differential formats with whether the model lacks a part of each.
pub(super) type Styles = Vec<(Dxf, bool)>;

fn differentials(book: &litchi_xlsb::Workbook) -> Styles {
    let (styles, partial) = book.differential_formats_with_gaps().unwrap_or_default();
    let mut out = Styles::new();
    for style in styles {
        let lacking = style.size.is_some()
            || style.name.is_some()
            || partial.binary_search(&out.len()).is_ok();
        out.push((crate::sheet::xls::binary_styles::model(&style), lacking));
    }
    out
}

/// `styles` holds the differential formats of the workbook once a
/// conditional format has needed them.
pub(super) fn read(
    source: &litchi_xlsb::sheet::Worksheet,
    sheet: usize,
    to: FileFormat,
    objects: &mut ObjectParts,
    target: &mut Sheet,
    (book, styles): (&litchi_xlsb::Workbook, &mut Option<Styles>),
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let mut validations = Vec::new();
    for (index, v) in source.data_validations().iter().enumerate() {
        if let Some(v) = validation_of(v) {
            if to == FileFormat::Xlsx && invalid_validation(&v, to) {
                rec.dropped(
                    Category::DataValidation,
                    Location::SheetObject { sheet, index },
                    Reason::FormulaNotTranslatable,
                )?;
                continue;
            }
            report_validation_origin(&v, sheet, index, rec)?;
            validations.push(index);
            target.validations.push(v);
        } else {
            rec.dropped(
                Category::DataValidation,
                Location::SheetObject { sheet, index },
                Reason::NotRepresentable,
            )?;
        }
    }
    let mut rules = Vec::new();
    for g in source.conditional_formattings() {
        for v in &g.rules {
            rules.push((rules.len(), g, v));
        }
    }
    rules.sort_by_key(|(_, _, v)| v.priority);
    if styles.is_none() && rules.iter().any(|(_, _, rule)| rule.dxf_id.is_some()) {
        *styles = Some(differentials(book));
    }
    let styles = styles.as_deref().unwrap_or_default();
    let mut formats = Vec::new();
    for (index, g, v) in rules {
        let category = Category::ConditionalFormatting;
        let location = Location::SheetObject { sheet, index };
        let lossy = if let Some((format, lossy)) = conditional_of(g, v, styles) {
            if to == FileFormat::Xlsx && invalid_condition(&format.rule, to) {
                rec.dropped(category, location, Reason::FormulaNotTranslatable)?;
                continue;
            }
            formats.push(index);
            target.conditional_formats.push(format);
            lossy
        } else if to != FileFormat::Ods
            && !g.pivot_only
            && v.extension14.is_none()
            && let Some(visual) = super::visual::to_xml(v)
            && (to != FileFormat::Xls || super::super::xls::visual::leaf_icons(&visual).is_some())
            && let Some(ranges) = ranges(g.ranges.iter().map(String::as_str))
        {
            let position = target.conditional_formats.len();
            objects.add_visual_rule(sheet, position, ranges, visual, v.stop_if_true);
            // The Office 2010 part of a data bar stays behind.
            let mut lossy = v.classic_extension_guid.is_some();
            if to == FileFormat::Xls {
                // The BIFF8 writer numbers the rules of both kinds together.
                formats.push(index);
                lossy |= v.stop_if_true;
            }
            lossy
        } else {
            // This rule only extends a data bar that has its own record.
            let linked = v
                .extension14
                .is_some_and(|extra| extra.linked_classic_priority.is_some());
            if !linked || to != FileFormat::Xlsx {
                rec.dropped(category, location, Reason::NotRepresentable)?;
            }
            continue;
        };
        if lossy {
            rec.degraded(category, location, Reason::Approximated)?;
        }
    }
    rec.project_rules(sheet, Category::DataValidation, validations);
    rec.project_rules(sheet, Category::ConditionalFormatting, formats);
    Ok(())
}

fn invalid_validation(v: &Validation, to: FileFormat) -> bool {
    v.formula1
        .iter()
        .chain(&v.formula2)
        .any(|f| rule::refusal(to, f).is_some())
}

fn invalid_condition(test: &CfRule, to: FileFormat) -> bool {
    match test {
        CfRule::CellIs { formulas, .. } => formulas.iter().any(|f| rule::refusal(to, f).is_some()),
        CfRule::Expression(f) => rule::refusal(to, f).is_some(),
        CfRule::Top { .. } => false,
    }
}

fn validation_binary<'a>(
    v: &'a Validation,
    choices: &mut HashMap<&'a str, ParsedFormula>,
    compile: impl Fn(&Expr, (u32, u32)) -> Option<ParsedFormula>,
) -> Option<dv::Validation> {
    let first = v.ranges.first()?;
    let first = (first.first_row, first.first_column);
    let mut out = dv::Validation::new(
        v.kind as u8,
        v.ranges
            .iter()
            .map(Range::text)
            .collect::<Vec<_>>()
            .join(" "),
    );
    out.operator = v.operator as u8;
    out.allow_blank = v.allow_blank;
    out.show_dropdown = v.show_dropdown;
    out.show_input_message = v.show_input;
    out.show_error_message = v.show_error;
    out.error_style = v.error_style;
    out.input_title.clone_from(&v.prompt_title);
    out.input_text.clone_from(&v.prompt);
    out.error_title.clone_from(&v.error_title);
    out.error_text.clone_from(&v.error);
    out.string_list = false;
    if let Some(f) = &v.formula1 {
        if let (DvKind::List, Expr::Text(list)) = (v.kind, f) {
            if list.contains(['"', '\0']) {
                return None;
            }
            out.string_list = true;
            // A PtgStr holds at most 255 UTF-16 units. Longer literal lists
            // belong in the BrtDValList override immediately before BrtDVal.
            let inline = if list.encode_utf16().count() > 255 {
                out.list_formula = Some(list.clone());
                ""
            } else {
                list.as_str()
            };
            let binary = match choices.entry(inline) {
                std::collections::hash_map::Entry::Occupied(entry) => entry.into_mut(),
                std::collections::hash_map::Entry::Vacant(entry) => {
                    entry.insert(dv::Validation::inline_choices(inline).ok()?)
                },
            };
            out.formula1_binary = Some(binary.clone());
        } else {
            out.formula1_binary = Some(compile(f, first)?);
        }
    }
    if let Some(f) = &v.formula2 {
        out.formula2_binary = Some(compile(f, first)?);
    }
    Some(out)
}

fn add_validation(target: &mut litchi_xlsb::builder::Worksheet, out: dv::Validation) -> bool {
    if out.list_formula.is_none() {
        return target.try_add_compiled_validation(out).is_ok();
    }
    // An override adds a separate record, so it cannot use the single-payload cache.
    if target.data_validations().len() >= 65_534 || out.validate_for_write(Limits::DEFAULT).is_err()
    {
        return false;
    }
    target.add_data_validation(out);
    true
}

/// Whether the leaf writer takes the group.
pub(super) fn writable(group: &cf::Formatting) -> bool {
    group.to_bytes(Limits::DEFAULT).is_ok()
}

pub(super) fn write(
    source: &Sheet,
    sheet: usize,
    storage: Option<&crate::sheet::model::SheetStorage>,
    context: &BuilderContext,
    unavailable: &HashSet<usize>,
    (target, styles): (
        &mut litchi_xlsb::builder::Worksheet,
        &mut litchi_xlsb::builder::StylesWriter,
    ),
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let compile = |f: &Expr, base: (u32, u32), root: Slot| {
        compile_names(
            context,
            &super::write::xlsb_text(f),
            sheet as u32,
            Some(base),
            root,
        )
        .filter(|(_, refs)| !refs.iter().any(|i| unavailable.contains(i)))
        .map(|(p, _)| p)
    };
    let mut choices = HashMap::new();
    for (index, v) in source.validations.iter().enumerate() {
        if invalid_validation(v, FileFormat::Xlsb) {
            rec.dropped(
                Category::DataValidation,
                Location::SheetObject { sheet, index },
                Reason::FormulaNotTranslatable,
            )?;
            continue;
        }
        if let Some(out) = validation_binary(v, &mut choices, |f, base| {
            compile(f, base, Slot::root(v.kind == DvKind::List, false))
        }) && add_validation(target, out)
        {
            report_validation_origin(v, sheet, index, rec)?;
            rec.converted(Category::DataValidation, 1);
        } else {
            rec.dropped(
                Category::DataValidation,
                Location::SheetObject { sheet, index },
                Reason::NotRepresentable,
            )?;
        }
    }
    let mut groups = Vec::<cf::Formatting>::new();
    let mut slots = std::collections::BTreeMap::new();
    for (index, v) in source.conditional_formats.iter().enumerate() {
        let location = Location::SheetObject { sheet, index };
        if invalid_condition(&v.rule, FileFormat::Xlsb) {
            rec.dropped(
                Category::ConditionalFormatting,
                location,
                Reason::FormulaNotTranslatable,
            )?;
            continue;
        }
        let mut lossy = false;
        let parsed = (|| {
            let base = litchi_sheet::formula::rule_origin(
                v.ranges.iter().map(|r| (r.first_row, r.first_column)),
            )?;
            let priority = storage
                .and_then(|s| {
                    s.priorities
                        .get(rec.source_rule(sheet, Category::ConditionalFormatting, index))
                        .copied()
                })
                .unwrap_or(u32::try_from(index + 1).ok()?);
            let (mut rule, formulas) = match &v.rule {
                CfRule::Expression(expr) => (
                    cf::Rule::new(cf::RuleType::Expression, priority),
                    std::slice::from_ref(expr),
                ),
                CfRule::CellIs { operator, formulas } => {
                    let mut rule = cf::Rule::new(cf::RuleType::CellIs, priority);
                    rule.operator = Some(*operator as u8 + 1);
                    rule.parameter = u32::from(rule.operator?);
                    (rule, formulas.as_slice())
                },
                CfRule::Top { top, percent, rank } => {
                    let mut rule = cf::Rule::new(cf::RuleType::TopN, priority);
                    rule.bottom = !top;
                    rule.percent = *percent;
                    rule.parameter = u32::from(*rank);
                    (rule, &[][..])
                },
            };
            rule.stop_if_true = v.stop_if_true;
            for expr in formulas {
                let p = compile(expr, base, Slot::root(false, true))?;
                rule.formulas.push(p.rgce);
                rule.formula_extras.push(p.rgcb);
            }
            let mut out = cf::Formatting::new(v.ranges.iter().map(Range::text).collect());
            out.rules.push(rule);
            if !writable(&out) {
                return None;
            }
            if v.style != Dxf::default() {
                let (style, partial) = crate::sheet::xls::binary_styles::style(&v.style);
                // A source that has not compared its styles with the model may
                // have lost a part of any of them.
                lossy = partial || !storage.is_some_and(|s| s.styles_checked);
                if style != Default::default() {
                    out.rules[0].dxf_id = Some(styles.add_differential(&style).ok()?);
                }
            }
            Some(out)
        })();
        if let Some(mut out) = parsed {
            if lossy {
                rec.degraded(
                    Category::ConditionalFormatting,
                    location,
                    if out.rules[0].dxf_id.is_some() {
                        Reason::Approximated
                    } else {
                        Reason::NotRepresentable
                    },
                )?;
            }
            let slot = *slots.entry(v.ranges.as_slice()).or_insert_with(|| {
                groups.push(cf::Formatting::new(out.ranges.clone()));
                groups.len() - 1
            });
            groups[slot].rules.append(&mut out.rules);
            rec.converted(Category::ConditionalFormatting, 1);
        } else {
            rec.dropped(
                Category::ConditionalFormatting,
                location,
                Reason::NotRepresentable,
            )?;
        }
    }
    if let Some(storage) = storage {
        for group in &storage.visuals {
            target.add_conditional_formatting(group.clone());
            rec.converted(Category::ConditionalFormatting, 1);
        }
    }
    for g in groups {
        target.add_conditional_formatting(g);
    }
    Ok(())
}
