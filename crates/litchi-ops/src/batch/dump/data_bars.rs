//! Keep rule commands together after the workbook and cell plan. Classic
//! additions must precede linked extensions on the same worksheet.
use super::{Code, ElementKind, Error, Out, Props};
use crate::{Key, transaction::SemanticLimits};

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

    pub(super) fn emit(self, out: &mut Out) {
        for mut sheet in self.0 {
            let index = sheet.index;
            let path = format!("/sheet[{index}]");
            let limit = SemanticLimits::default().max_operations();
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
            for (i, (priority, mut props)) in sheet.rules.into_iter().enumerate() {
                let n = i + 1;
                let split = classic && linked(&props);
                if out.items.len() + extensions.len() + usize::from(split) >= limit {
                    sheet.skipped = true;
                    break;
                }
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
                if priority > n as i32 && priority > first {
                    priorities.push((
                        n,
                        Props::new().with(Key::wire("priority"), i64::from(priority)),
                    ));
                }
                first = priority;
                out.add(&path, ElementKind::ConditionalFormatting, props);
            }
            // Raise the largest priorities first so no two rules ever
            // own the same priority during replay.
            if priorities.len() + extensions.len() + out.items.len() > limit
                || priorities.len() > 32
            {
                sheet.skipped = true;
                priorities.clear();
            }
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
