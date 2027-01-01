//! What a PPT replay leaves out, one warning for each kind of content.
//! Every test here is a look at flags or at the presence of a record.
use super::{Code, FileFormat, Out};
use crate::Error;
use litchi_ppt::{Record, RecordType, Slide};

#[derive(Clone, Copy)]
pub(super) enum Loss {
    Shapes,
    Drawings,
    Connections,
    Text,
    Hidden,
    Name,
    Formatting,
    Links,
    ScreenTips,
    Appearance,
    Background,
    Design,
    Notes,
    Timing,
    Comments,
    Footers,
    Tables,
    Media,
    Objects,
    Previews,
    Pictures,
    Merges,
    MergedTables,
    ConnectedMerges,
}

/// In the order of [`Loss`].
static MESSAGES: [&str; 24] = [
    "PPT dump leaves out tables, charts, groups, further placeholders and shapes that cannot be added",
    "PPT dump leaves out properties of shapes and connectors that cannot be set",
    "PPT dump leaves out connections of connectors to drawings that it leaves out",
    "PPT dump leaves out text beyond the first title and body of a slide, and text that is too long to add",
    "PPT dump leaves out hidden text that it cannot hide again within the replay limits",
    "PPT dump leaves out names of slides, and names and descriptions of placeholders, that cannot be set",
    "PPT dump leaves out paragraph formats, text languages and character formats that vary within a placeholder or shape",
    "PPT dump leaves out text hyperlinks and shape actions that cannot be set",
    "PPT dump leaves out screen tips on slide-show jumps",
    "PPT dump leaves out fills, lines, margins, rotations and the stacking order of placeholders",
    "PPT dump leaves out picture backgrounds",
    "PPT dump leaves out slide masters with their fonts, colors and objects. A replay uses the master of a new presentation",
    "PPT dump restores single-line speaker notes as plain text. It leaves out other notes, formatting and notes-page drawings",
    "PPT dump leaves out transitions, animations, timings and hidden slides",
    "PPT dump leaves out comments",
    "PPT dump leaves out headers and footers",
    "PPT dump restores plain table grids and text only. Formatting, object names and stacking order can differ",
    "PPT dump leaves out sounds or movies if the source is unavailable, playback is unsupported or the clips exceed the replay size limit",
    "PPT dump leaves out linked, unreadable or unsupported objects and objects beyond the replay limits",
    "PPT dump substitutes a page icon for missing or unsupported object previews",
    "PPT dump restores embedded pictures with their size, position, crop and labels. Effects and stacking order can differ",
    "PPT dump leaves out table merges that exceed replay limits",
    "PPT dump restores grid sizes and text and places merged tables after pictures and plain tables, so formatting, names and stacking order can differ",
    "PPT dump leaves out table merges on slides with connected drawings",
];

/// The `set` commands that follow the slides, in the order of the dump.
#[derive(Clone, Copy)]
pub(super) enum Kept {
    Look,
    Position,
    Background,
    Format,
    Link,
    Drawing,
}

/// In the order of [`Kept`].
static LABELS: [&str; 6] = [
    "names, descriptions, visibility and wrapping of placeholders",
    "positions of placeholders",
    "backgrounds of slides",
    "text formats of placeholders",
    "hyperlinks of placeholders and shapes",
    "shapes and connectors",
];

#[derive(Default)]
pub(super) struct Losses {
    kinds: u32,
    pub(super) groups: usize,
    /// The merged grids passed a trial beyond the estimated history.
    pub(super) uncertain: bool,
    /// Higher priority content ran out of replay space.
    pub(super) limited: bool,
    pub(super) skip_groups: bool,
    /// The commands of each [`Kept`] that exceed the replay limits.
    excess: [usize; 6],
}

impl Losses {
    pub(super) fn add(&mut self, loss: Loss) {
        self.kinds |= 1 << loss as u32;
    }

    pub(super) fn exceed(&mut self, kept: Kept, commands: usize) {
        self.excess[kept as usize] += commands;
    }

    /// Check the shared headers and footers and locate print settings in the same pass.
    pub(super) fn document(&mut self, document: &Record) -> bool {
        let mut print = false;
        for record in &document.children {
            print |= record.record_type == RecordType::PrintOptionsAtom;
            // [MS-PPT] 2.4.15.1: instance 3 is for slides. The flags show
            // the date, slide number, header and footer.
            if record.record_type == RecordType::HeadersFooters
                && record.instance == 3
                && record.children.iter().any(|atom| {
                    atom.record_type == RecordType::HeadersFootersAtom
                        && atom.data.get(2).is_some_and(|flags| flags & 0x39 != 0)
                })
            {
                self.add(Loss::Footers);
            }
        }
        print
    }

    /// The actions and animations in the client data of a placeholder.
    /// `linked` when a command restores its click action.
    pub(super) fn client(&mut self, data: &[u8], linked: bool) {
        // InteractiveInfo for the mouse click and for the mouse over.
        if !linked && contains(data, [0x0f, 0, 0xf2, 0x0f]) || contains(data, [0x1f, 0, 0xf2, 0x0f])
        {
            self.add(Loss::Links);
        }
        // AnimationInfo.
        if contains(data, [0x0f, 0, 0x14, 0x10]) {
            self.add(Loss::Timing);
        }
    }

    pub(super) fn slide<'a>(&mut self, page: &'a Slide<'_>) -> (bool, Option<&'a Record>) {
        let mut timing = None;
        let mut duplicate = false;
        let mut notes = false;
        for record in &page.record().children {
            let data: &[u8] = &record.data;
            match record.record_type {
                // The notes page, by its nonzero reference.
                RecordType::SlideAtom if data.get(16..20).is_some_and(|id| id != [0; 4]) => {
                    self.add(Loss::Notes);
                    notes = true;
                },
                RecordType::SSSlideInfoAtom => {
                    duplicate |= timing.replace(record).is_some();
                },
                RecordType::HeadersFooters => self.add(Loss::Footers),
                RecordType::ProgTags => {
                    for part in record.children.iter().chain([record]) {
                        // Comment10Container.
                        if contains(&part.data, [0x0f, 0, 0xe0, 0x2e]) {
                            self.add(Loss::Comments);
                        }
                        // ExtTimeNodeContainer.
                        if contains(&part.data, [0x1f, 0, 0x44, 0xf1]) {
                            self.add(Loss::Timing);
                        }
                    }
                },
                _ => {},
            }
        }
        if page
            .layout()
            .is_some_and(|l| !l.master_objects || !l.master_scheme)
        {
            self.add(Loss::Design);
        }
        if duplicate {
            self.add(Loss::Timing);
            timing = None;
        }
        (notes, timing)
    }

    pub(super) fn warn(&self, out: &mut Out) {
        for (i, message) in MESSAGES.iter().enumerate() {
            if i == Loss::Tables as usize && self.kinds & (1 << Loss::MergedTables as usize) != 0 {
                continue;
            }
            if self.kinds & (1 << i) != 0 {
                warning(out, Code::UnsupportedElement, (*message).to_owned());
            }
        }
        groups(out, self.groups);
        for (label, &n) in LABELS.iter().zip(&self.excess) {
            if n > 0 {
                let s = if n == 1 { "" } else { "s" };
                let message = format!(
                    "PPT dump leaves out {n} command{s} for the {label}, which exceed the replay limits"
                );
                warning(out, Code::LimitExceeded, message);
            }
        }
    }
}

pub(super) fn groups(out: &mut Out, n: usize) {
    if n > 0 {
        let suffix = if n == 1 { "" } else { "s" };
        warning(
            out,
            Code::LimitExceeded,
            format!("PPT dump leaves out {n} group{suffix} to stay within replay limits"),
        );
    }
}

/// One shared copy.
#[inline(never)]
pub(super) fn warning(out: &mut Out, code: Code, message: String) {
    out.warnings
        .push(Error::new(code, message).with_format(FileFormat::Ppt));
}

#[inline(never)]
fn contains(data: &[u8], header: [u8; 4]) -> bool {
    data.windows(4).any(|window| window == header)
}
