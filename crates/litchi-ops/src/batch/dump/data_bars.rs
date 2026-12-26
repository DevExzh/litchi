//! Keep rule commands together after the workbook and cell plan. Classic
//! additions must precede linked extensions on the same worksheet.
use super::{Code, ElementKind, Error, Out, Props};
use super::{
    budget::{Cost, Xml},
    xlsx::history::{Plan, payload},
};
use crate::Key;

#[derive(Default)]
pub(super) struct Bars(Vec<Sheet>);

struct Sheet {
    index: usize,
    rules: Vec<(i32, Props<'static>)>,
    skipped_bars: bool,
    skipped: bool,
}

impl Bars {
    pub(super) fn collect(
        &mut self,
        node: &crate::format::xlsx::Node<'_>,
        index: usize,
        other: bool,
    ) {
        let (rules, skipped_bars, skipped) = node
            .dump_rules(other)
            .unwrap_or_else(|_| (Vec::new(), !other, other));
        if skipped || skipped_bars || !rules.is_empty() {
            self.0.push(Sheet {
                index,
                rules,
                skipped_bars,
                skipped,
            });
        }
    }

    pub(super) fn len(&self) -> usize {
        self.0.iter().map(|s| s.rules.len()).sum()
    }
    pub(super) fn present(&self) -> bool {
        !self.0.is_empty()
    }

    pub(super) fn emit(self, out: &mut Out, plan: &mut Plan) {
        for mut sheet in self.0 {
            let index = sheet.index;
            let path = format!("/sheet[{index}]");

            // A linked bar which must precede a classic rule starts as a
            // classic bar and receives its extension after all additions.
            let linked = |p: &Props<'_>| p.get(Key::wire("axisPosition")).is_some();
            let classic = sheet
                .rules
                .iter()
                .enumerate()
                .any(|(i, (priority, p))| !linked(p) || *priority != i as i32 + 1);
            let mut extensions = Vec::new();
            let mut priorities = Vec::new();
            let mut first = 0;
            let mut cost = Cost::default();
            let mut count = 0;
            let mut updates = 0;
            // Keep extensions with the rule they complete. Discard a
            // priority adjustment run as a unit if the slots run out.
            for (priority, p) in &sheet.rules {
                let bar = linked(p);
                let split = classic && bar;
                if cost.commands + 1 + usize::from(split) > plan.slots() {
                    sheet.skipped = true;
                    break;
                }
                count += 1;
                cost.commands += 1 + usize::from(split);
                let text = payload(p);
                let fields = p.len();
                cost.staged += 512 + text + 64 * fields;
                cost.xml = cost.xml
                    + Xml::new(
                        192 + text + 48 * fields + usize::from(bar) * 1536,
                        4 + fields * 2 + usize::from(bar) * 24,
                        8 + 5 * fields + usize::from(bar) * 48,
                    );
                if split {
                    updates += 1;
                }
                if *priority > count as i32 && *priority > first {
                    priorities.push((
                        count,
                        Props::new().with(Key::wire("priority"), i64::from(*priority)),
                    ));
                }
                first = *priority;
            }
            if cost.commands + priorities.len() > plan.slots() {
                priorities.clear();
                sheet.skipped = true;
            }
            cost.commands += priorities.len();
            cost.staged += priorities.len() * 384;
            if count > 0 && !plan.group(index, cost, 1 + usize::from(updates != 0)) {
                priorities.clear();
                count = 0;
                sheet.skipped = true;
            }
            for (i, (_, mut props)) in sheet.rules.into_iter().take(count).enumerate() {
                let n = i + 1;
                let split = classic && linked(&props);
                if split {
                    let mut ext = Props::new();
                    let mut base = Props::new().with(Key::wire("type"), "dataBar");
                    for (key, value) in props {
                        if matches!(
                            key.as_str(),
                            "negativeColor" | "axisColor" | "axisPosition" | "direction"
                        ) {
                            ext.push(key, value);
                        } else {
                            base.push(key, value);
                        }
                    }
                    props = base;
                    extensions.push((n, ext));
                }
                out.add(&path, ElementKind::ConditionalFormatting, props);
            }
            // Raise the largest priorities first so no two rules ever
            // own the same priority during replay.
            for (n, props) in priorities.into_iter().rev().chain(extensions) {
                out.set(&format!("{path}/cf[{n}]"), props);
            }
            if sheet.skipped_bars {
                out.warnings.push(Error::new(
                    Code::UnsupportedElement,
                    format!("dump skipped data bars on {path}"),
                ));
            }
            if sheet.skipped {
                out.skip_sheet_format(index, "XLSX conditional formatting details");
            }
        }
    }
}
