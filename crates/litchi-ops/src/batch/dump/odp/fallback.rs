//! The boxes-first ODP list is the compatibility floor. Its admission
//! charges and command order are independent of every proposed addition.
use super::super::{BatchItem, trial};
use super::{Object, Out, PropValue, Props, Value, connector, put, warn};
use crate::{format::odp::Odp, transaction::SemanticLimits, value::LengthContext};
use std::ops::Range;

#[derive(Default)]
pub(super) struct Fallback {
    xml: usize,
    package: usize,
    retained: usize,
    additions: Vec<BatchItem<'static>>,
    groups: Vec<(Range<usize>, usize)>,
}

// These two connector properties follow the preset and precede its ends
// in the original add. The other stroke fields belong to an optional set.
pub(super) fn pen(file: &Odp, object: &Object, props: &mut Props<'static>) {
    let cache = connector::Properties::default();
    for (offset, key) in ["color", "lineWidth"].into_iter().enumerate() {
        match cache.get(file, object, connector::COLOR + offset) {
            Some(Value::Text(t)) => put(props, key, PropValue::Text(t)),
            Some(Value::Length(l)) if l.coerced_in(LengthContext::LineWidth).is_some() => {
                put(props, key, PropValue::Length(l))
            },
            _ => {},
        }
    }
}

impl Fallback {
    pub(super) fn paint(&mut self, path: &str, line: bool, ordinal: usize, props: Props<'static>) {
        if !props.is_empty() {
            let kind = if line { "connector" } else { "shape" };
            let mut item = BatchItem::new("set");
            item.path = Some(format!("{path}/{kind}[{ordinal}]").into());
            item.props = Some(props);
            self.additions.push(item);
        }
    }

    // Move only the independent additions aside. No group can consume a
    // required drawing or shift any position addressed by the required list.
    pub(super) fn groups(&mut self, out: &mut Out, first: usize, page: usize, incomplete: bool) {
        let start = self.additions.len();
        if incomplete || out.items.len() + start > SemanticLimits::default().max_operations() {
            out.items.truncate(first);
            warn_groups(out, page);
            return;
        }
        self.additions.extend(out.items.drain(first..));
        self.groups.push((start..self.additions.len(), page));
    }

    pub(super) fn settle(mut self, out: &mut Out, weigh: trial::Weigh<'_>) {
        if self.additions.is_empty() {
            return;
        }
        let required = out.items.len();
        let mut ranks = vec![0; required];
        ranks.extend(1..=self.additions.len() as u32);
        out.items.append(&mut self.additions);
        let mut skipped = Vec::<String>::new();
        loop {
            trial::settle(
                out.format,
                &mut out.items,
                &mut ranks,
                true,
                weigh,
                &mut |_, _, item| {
                    if item.kind.is_none()
                        && let Some(props) = item.props
                    {
                        for (k, _) in props.iter() {
                            if !skipped.iter().any(|s| s == k.as_str()) {
                                skipped.push(k.as_str().to_owned());
                            }
                        }
                    }
                },
            );
            // An omitted closing command must never leave its members
            // ungrouped. A cut can intersect at most one group block.
            let kept = out.items.len() - required;
            let Some((block, _)) = self
                .groups
                .iter()
                .find(|(r, _)| r.start < kept && kept < r.end)
            else {
                break;
            };
            out.items.truncate(required + block.start);
            ranks.truncate(out.items.len());
        }
        for (block, page) in self.groups {
            if required + block.end > out.items.len() {
                warn_groups(out, page);
            }
        }
        if !skipped.is_empty() {
            warn(
                out,
                &format!("{} beyond replay limits", skipped.join(", ")),
                "/",
            );
        }
    }

    #[inline(never)]
    pub(super) fn admit(&mut self, out: &mut Out, props: &Props<'_>, new_step: bool) -> bool {
        let limits = SemanticLimits::default();
        let mut text = 0;
        for (_, v) in props.iter() {
            if let Some(value) = v.as_text() {
                for byte in value.bytes() {
                    text += match byte {
                        b'&' | b'<' | b'>' | b'"' => 6,
                        b'\t' | b'\n' | b'\r' | b' ' => 24,
                        _ => 1,
                    };
                }
            }
        }
        // Allow for a route, references, and a new automatic style. The
        // repeated tag and attribute names compress within the ZIP member.
        self.xml += 1280 + text;
        self.package += 160 + text;
        self.retained += if new_step {
            2 * (4096 + self.package)
        } else {
            2 * (160 + text)
        };
        if out.items.len() >= limits.max_operations()
            || self.xml + 8192 > litchi_odf_common::package::MAX_CONTENT_REPLACEMENT_BYTES
            || self.retained > limits.max_snapshot_bytes()
        {
            warn(
                out,
                "remaining drawings and slides beyond replay limits",
                "/",
            );
            return false;
        }
        true
    }
}

fn warn_groups(out: &mut Out, page: usize) {
    warn(
        out,
        "groups and their members beyond replay limits",
        &format!("/slide[{}]", page + 1),
    );
}
