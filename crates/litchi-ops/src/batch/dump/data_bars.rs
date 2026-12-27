//! Keep rule commands together after the workbook and cell plan. Classic
//! additions must precede linked extensions on the same worksheet.
use super::xlsx::{EXTENSION, LINKED, PREFIX, RULES};
use super::{Code, ElementKind, Error, Out, Props};
use crate::Key;

#[derive(Default)]
pub(super) struct Bars(Vec<Sheet>);

struct Sheet {
    index: usize,
    commands: Vec<Command>,
    skipped_bars: bool,
    skipped: bool,
}

struct Command {
    what: &'static str,
    update: usize,
    props: Props<'static>,
}

impl Bars {
    pub(super) fn collect(
        &mut self,
        node: &crate::format::xlsx::Node<'_>,
        core: bool,
        index: usize,
        other: bool,
    ) {
        let (mut rules, skipped_bars, skipped) = node
            .dump_rules(other)
            .unwrap_or_else(|_| (Vec::new(), !other, other));
        if core {
            rules.retain(|(_, p)| p.get(Key::wire("axisPosition")).is_some());
            for (i, (priority, _)) in rules.iter_mut().enumerate() {
                *priority = i as i32 + 1;
            }
        }
        if skipped || skipped_bars || !rules.is_empty() {
            self.0.push(Sheet {
                index,
                commands: plan(rules),
                skipped_bars,
                skipped,
            });
        }
    }

    pub(super) fn len(&self) -> usize {
        self.0.iter().map(|s| s.commands.len()).sum()
    }

    pub(super) fn emit_core(self, out: &mut Out) {
        for sheet in self.0 {
            let path = format!("/sheet[{}]", sheet.index);
            for command in sheet.commands {
                if out.items.len() >= crate::transaction::SemanticLimits::default().max_operations()
                {
                    return;
                }
                out.add(&path, ElementKind::ConditionalFormatting, command.props);
            }
        }
    }

    pub(super) fn emit(
        self,
        out: &mut Out,
        skipped: &mut dyn FnMut(usize),
        label: &mut dyn FnMut(usize, &'static str),
    ) {
        for sheet in self.0 {
            let index = sheet.index;
            let path = format!("/sheet[{index}]");

            for cmd in sheet.commands {
                label(index, cmd.what);
                if cmd.update == 0 {
                    out.add(&path, ElementKind::ConditionalFormatting, cmd.props);
                } else {
                    out.set(&format!("{path}/cf[{}]", cmd.update), cmd.props);
                }
            }
            if sheet.skipped_bars {
                out.warnings.push(Error::new(
                    Code::UnsupportedElement,
                    format!("dump skipped data bars on {path}"),
                ));
            }
            if sheet.skipped {
                skipped(index);
            }
        }
    }
}

fn plan(rules: Vec<(i32, Props<'static>)>) -> Vec<Command> {
    let mut commands = Vec::with_capacity(rules.len());
    // A linked bar which must precede a classic rule starts as a
    // classic bar and receives its extension after all additions.
    let linked = |p: &Props<'_>| p.get(Key::wire("axisPosition")).is_some();
    let last_bar = rules.iter().rposition(|(_, p)| linked(p));
    let classic = rules
        .iter()
        .enumerate()
        .any(|(i, (priority, p))| !linked(p) || *priority != i as i32 + 1);
    let mut extensions = Vec::new();
    let mut priorities = Vec::new();
    let mut first = 0;
    for (i, (priority, mut props)) in rules.into_iter().enumerate() {
        let n = i + 1;
        if priority > n as i32 && priority > first {
            priorities.push((
                n,
                RULES,
                Props::new().with(Key::wire("priority"), i64::from(priority)),
            ));
        }
        first = priority;
        // A positional extension needs every rule ahead of it.
        let kind = if linked(&props) {
            LINKED
        } else if last_bar.is_some_and(|last| i < last) {
            PREFIX
        } else {
            RULES
        };
        if classic && kind == LINKED {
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
            extensions.push((n, EXTENSION, ext));
        }
        commands.push(Command {
            what: kind,
            update: 0,
            props,
        });
    }
    // Raise the largest priorities first so no two rules ever
    // own the same priority during replay.
    for (n, kind, props) in priorities.into_iter().rev().chain(extensions) {
        commands.push(Command {
            what: kind,
            update: n,
            props,
        });
    }
    commands
}
