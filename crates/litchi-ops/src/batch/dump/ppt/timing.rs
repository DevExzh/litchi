//! Restore timing without an effect in the existing slide addition.
use super::{Code, FileFormat, History, Out, SemanticLimits, Slide, losses, push};
use crate::batch::dump::trial;
use litchi_ppt::{ParsedSlideTiming, Record, TransitionType, slide_order::MAX_SLIDE_ADVANCE_MS};

#[derive(Default)]
pub(super) struct Timings(Vec<(usize, &'static str, ParsedSlideTiming)>);

impl Timings {
    pub(super) fn collect(&mut self, item: usize, page: &Slide<'_>, atom: &Record) -> bool {
        let data = &atom.data;
        if atom.version != 0 || atom.instance != 0 || data.len() != 16 {
            return false;
        }
        let Some(speed) = ["none-slow", "none-medium", "none-fast"].get(usize::from(data[12]))
        else {
            return false;
        };
        let Ok(effect) = litchi_ppt::transition::parse_transition(atom) else {
            return false;
        };
        let Some(timing) = page.timing() else {
            return false;
        };
        if effect.transition_type != TransitionType::None
            || timing.auto_advance && timing.advance_time_ms > MAX_SLIDE_ADVANCE_MS
        {
            return false;
        }
        let inactive_delay = !timing.auto_advance && timing.advance_time_ms != 0;
        self.0.push((item, speed, timing));
        // The timing can be replayed even if sound or other flags cannot.
        !inactive_delay && data[4..8] == [0; 4] && data[10] & !5 == 0 && data[11] & !4 == 0
    }

    pub(super) fn write(self, out: &mut Out, history: &History, uncertain: bool) {
        if self.0.is_empty() {
            return;
        }
        for &(item, speed, ref timing) in &self.0 {
            let props = out.items[item].props.as_mut().expect("slide properties");
            push(props, "transition", speed.into());
            if timing.hidden {
                push(props, "hidden", "true".into());
            }
            if !timing.advance_on_click {
                push(props, "advanceClick", "false".into());
            }
            if timing.auto_advance {
                push(
                    props,
                    "advanceTime",
                    timing.advance_time_ms.to_string().into(),
                );
            }
        }
        // Each 24-byte atom fits inside the allowance for the slide and
        // its rewrites. A nearly full text group could split, however.
        let limit = SemanticLimits::default().max_snapshot_bytes();
        let near = uncertain
            || history.timing_may_split()
            || history.total().saturating_add(33 << 20) > limit / 2;
        if near {
            let mut ranks = vec![0; out.items.len()];
            if !trial::settle_with(
                FileFormat::Ppt,
                &mut out.items,
                &mut ranks,
                true,
                true,
                &|_, _| limit,
                &mut |_, _, _| {},
            ) {
                for (item, ..) in self.0 {
                    if let Some(props) = &mut out.items[item].props {
                        props.retain(&mut |key, _| {
                            !matches!(
                                key,
                                "transition" | "hidden" | "advanceTime" | "advanceClick"
                            )
                        });
                    }
                }
                losses::warning(
                    out,
                    Code::LimitExceeded,
                    "PPT dump leaves out slide timing beyond the replay limits".into(),
                );
            }
        }
    }
}

#[test]
fn a_timed_slide_with_many_paragraphs_still_appends_in_one_command() {
    use crate::{Key, NewNode};
    let blank = crate::create(FileFormat::Ppt).unwrap();
    let slide = NewNode::wire("slide")
        .prop(Key::wire("text"), "Body\n".repeat(700) + "End")
        .prop(Key::wire("advanceTime"), 2500);
    let file = blank.add("/", slide).unwrap().file;
    trial::REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    let item = dump
        .items()
        .iter()
        .find(|item| item.kind.as_deref() == Some("slide"))
        .unwrap();
    assert!(
        item.props
            .as_ref()
            .unwrap()
            .get(Key::wire("advanceTime"))
            .is_some()
    );
}
