//! The lists of paragraphs and styles.
//!
//! Every list that something in the dump belongs to gets a number of its
//! own. The definitions come before the styles, which can name them.
use std::collections::HashMap;

use super::{Code, Error, Out, Result, warn};
use crate::batch::BatchItem;
use crate::format::docx::replay::{self, FIRST, KeptStyle};
use crate::format::docx::{Docx, Node};
use crate::transaction::SemanticLimits;
use crate::{Key, PropValue, Props};

#[derive(Default)]
pub(in crate::batch::dump) struct Lists {
    /// The lists in the order of their first use.
    nums: Vec<u32>,
    places: HashMap<u32, usize>,
    styles: Vec<KeptStyle>,
}

impl Lists {
    /// The number that a list of the source has on replay.
    pub(in crate::batch::dump) fn number(
        &mut self,
        value: PropValue<'static>,
    ) -> PropValue<'static> {
        match value.as_text().and_then(|text| text.trim().parse().ok()) {
            Some(0) => PropValue::Int(0),
            Some(num) => PropValue::Int(self.place(num)),
            None => value,
        }
    }

    pub(super) fn place(&mut self, num: u32) -> i64 {
        let next = self.nums.len();
        let place = *self.places.entry(num).or_insert(next);
        if place == next {
            self.nums.push(num);
        }
        FIRST + place as i64
    }

    /// Note the styles of the source that `blank` has with other numbering.
    pub(in crate::batch::dump) fn keep(&mut self, styles: &Node<'_>, blank: &Docx) -> Result<()> {
        self.styles = replay::kept_styles(styles.document(), blank)?;
        Ok(())
    }

    pub(super) fn finish(out: &mut Out, docx: &Docx) -> Result<()> {
        let mut lists = std::mem::take(&mut out.docx_lists);
        let mut styles = std::mem::take(&mut lists.styles);
        styles.retain(|style| {
            let own = style.num.filter(|num| *num != 0 && !style.same);
            if let Some(num) = own {
                lists.place(num);
            }
            // A style that has its list in a new document too follows the
            // paragraphs of that list to the new one.
            !style.same || {
                let list = replay::definitions(docx, &[style.num.unwrap_or(0)]);
                list[0].is_some() && replay::definitions(docx, &lists.nums).contains(&list[0])
            }
        });
        for num in styles.iter().filter_map(|style| style.num) {
            if num != 0 {
                lists.place(num);
            }
        }
        if lists.nums.is_empty() && styles.is_empty() {
            return Ok(());
        }
        let Ok(written) = replay::lists(docx, &lists.nums) else {
            strip(out);
            warn(
                out,
                "dump dropped the list numbering, whose definitions cannot be read".to_owned(),
            );
            return Ok(());
        };
        // What is added comes before the body, which stays in the one buffer.
        let old = out.items.len();
        for item in &mut out.items[1..] {
            if item.parent.as_deref() == Some("/styles") {
                linked_level(item, docx);
            }
        }
        for (parent, kind, props) in written.items {
            out.add(&parent, kind, props);
        }
        for style in styles {
            let num = style.num.filter(|num| *num != 0);
            let number = num.map_or(0, |num| lists.place(num));
            let mut props = Props::new().with(Key::wire("numId"), number);
            if let Some(level) = style.level.filter(|_| number != 0) {
                props.push(Key::wire("numLevel"), i64::from(level));
            }
            props.extend(style.indents);
            out.set(&format!("/styles/{}", style.id), props);
        }
        let added = out.items.len() - old;
        out.items[1..].rotate_right(added);
        if out.items.len() > SemanticLimits::default().max_operations() {
            out.items.retain(|item| {
                let below = item.parent.as_deref().or(item.path.as_deref());
                !below.is_some_and(|path| path.starts_with("/numbering"))
            });
            strip(out);
            warn(
                out,
                "dump dropped the list numbering at the batch item limit".to_owned(),
            );
            return Ok(());
        }
        // The levels that each list is used at but does not define, by bit.
        let mut missing = vec![0_u16; lists.nums.len()];
        if written.levels.iter().any(|levels| *levels != 0x1FF) {
            // Neither a list nor a level without a definition numbers
            // anything, while a new definition has all nine levels.
            each_number(out, &mut |number, level| {
                let place = usize::try_from(*number - FIRST).ok();
                let Some((place, levels)) =
                    place.and_then(|place| Some((place, written.levels.get(place)?)))
                else {
                    return true;
                };
                let bit = 1 << level.min(15);
                if levels & bit == 0 {
                    *number = 0;
                    missing[place] |= bit;
                }
                true
            });
        }
        for ((num, missing), number) in lists.nums.iter().zip(missing).zip(&written.numbers) {
            if missing == 0 || *number == 0 {
                continue;
            }
            let levels: Vec<String> = (0..16)
                .filter(|level| missing & (1 << level) != 0)
                .map(|level: u8| level.to_string())
                .collect();
            let levels = levels.join(", ");
            let message =
                format!("dump dropped list {num} at level {levels}, which it does not define");
            out.warnings.push(
                Error::new(Code::UnsupportedProperty, message).with_property_wire("numLevel"),
            );
        }
        for num in written.undefined {
            let message = format!("dump dropped list {num}, which the document does not define");
            out.warnings
                .push(Error::new(Code::UnsupportedProperty, message).with_property_wire("numId"));
        }
        for (place, lost) in written.losses {
            let at = place + 1;
            let message = format!(
                "dump skipped {} of the list definition at /numbering/abstractNum[{at}]",
                lost.join(", ")
            );
            out.warnings
                .push(Error::new(Code::UnsupportedProperty, message).with_property_wire(lost[0]));
        }
        Ok(())
    }
}

/// Name the level of a new style that only the list definition states.
fn linked_level(item: &mut BatchItem<'static>, docx: &Docx) {
    let Some(props) = item.props.as_mut() else {
        return;
    };
    let id = props.get(Key::wire("id")).and_then(PropValue::as_text);
    let Some(level @ 1..) = id.and_then(|id| replay::style_level(docx, id)) else {
        return;
    };
    props.retain(&mut |key, value| {
        if key == "numLevel" {
            *value = PropValue::from(level.to_string());
        }
        true
    });
}

/// Leave out every reference to a list.
fn strip(out: &mut Out) {
    each_number(out, &mut |number, _| *number == 0);
    out.items
        .retain(|item| item.command != "set" || item.props.as_ref().is_some_and(|p| !p.is_empty()));
}

/// Change the list numbers of paragraphs and styles, which stand with their
/// level, or leave them out together with it.
fn each_number(out: &mut Out, keep: &mut dyn FnMut(&mut i64, u8) -> bool) {
    for item in &mut out.items {
        let numbering = |path: &str| path.starts_with("/numbering");
        if item.parent.as_deref().is_some_and(numbering) {
            continue;
        }
        let Some(props) = item.props.as_mut() else {
            continue;
        };
        let level = match props.get(Key::wire("numLevel")) {
            Some(PropValue::Int(level)) => u8::try_from(*level).unwrap_or(u8::MAX),
            Some(level) => level
                .as_text()
                .and_then(|text| text.trim().parse().ok())
                .unwrap_or(0),
            None => 0,
        };
        let mut kept = true;
        props.retain(&mut |key, value| {
            if let PropValue::Int(number) = value
                && key == "numId"
            {
                kept = keep(number, level);
            }
            kept || key != "numId"
        });
        if !kept {
            props.retain(&mut |key, _| key != "numLevel");
            if props.is_empty() {
                item.props = None;
            }
        }
    }
}
