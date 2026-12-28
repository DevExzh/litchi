//! Range ends can be in different blocks. Count them during capture, then
//! splice out only damaged boundaries, in source order, before admission.
use super::{Losses, REVISION, Stories, anchors, count};
use std::collections::HashMap;
use std::ops::Range;

/// A source and a destination can use the same numeric ID.
type Id = (bool, i64);

#[derive(Default)]
pub(in crate::format::docx::stories) struct Moves {
    ends: HashMap<Id, u8>,
    markers: Vec<(usize, Option<Id>, Range<usize>)>,
}

const START: u8 = 1;
const END: u8 = 2;
const PAIR: u8 = START | END;
const BROKEN: u8 = 4;

impl Moves {
    pub(super) fn is_empty(&self) -> bool {
        self.markers.is_empty()
    }
}

impl Stories {
    pub(in crate::format::docx::stories) fn boundary(
        &mut self,
        name: &str,
        id: Option<i64>,
        range: Range<usize>,
        empty: bool,
    ) {
        let id = id.map(|id| (name.starts_with("moveFrom"), id));
        if let Some(id) = id {
            let state = self.moves.ends.entry(id).or_default();
            *state = match (*state, name.ends_with("Start"), empty) {
                (0, true, true) => START,
                (START, false, true) => PAIR,
                _ => BROKEN,
            };
        }
        self.moves.markers.push((self.props.len(), id, range));
    }

    pub(super) fn finish_moves(&mut self, losses: &mut Losses, body: &litchi_docx::Blocks) {
        let Moves { ends, markers } = std::mem::take(&mut self.moves);
        let mut bad = markers
            .into_iter()
            .filter(|(_, id, _)| id.is_none_or(|id| ends.get(&id) != Some(&PAIR)))
            .peekable();
        if bad.peek().is_none() {
            return;
        }
        let mut index = 0;
        let mut positions = std::mem::take(&mut self.positions);
        self.props.retain(&mut |key, value| {
            let at = index;
            index += 1;
            let Some(position) = positions.pop_front() else {
                return true;
            };
            if bad.peek().is_some_and(|m| m.0 == at)
                && let Some(xml) = value.as_text()
            {
                let mut kept = String::new();
                let mut copied = 0;
                while let Some((_, _, range)) = bad.next_if(|m| m.0 == at) {
                    kept.push_str(&xml[copied..range.start]);
                    copied = range.end;
                }
                kept.push_str(&xml[copied..]);
                self.bytes -= xml.len() - kept.len();
                let block = body.get(litchi_core::Position::new(position));
                let unit = block.as_ref().map_or("block", |b| super::unit(b.kind()));
                let ordinal = block.map_or(1, |b| b.ordinal().get() + 1);
                count(
                    &mut losses.omitted[REVISION.trailing_zeros() as usize],
                    unit,
                    ordinal,
                );
                // A standalone boundary has no block left. A plain paragraph
                // goes back to the normal commands at its original position.
                if kept.is_empty()
                    || (unit == "p"
                        && anchors(kept.as_bytes(), &mut Losses::default(), unit, ordinal) == 0
                        && !super::super::canvas::may_hold(kept.as_bytes()))
                {
                    self.bytes -= key.len() + kept.len();
                    return false;
                }
                *value = kept.into();
            }
            self.positions.push_back(position);
            true
        });
    }
}
