//! What a PPT replay leaves out, one warning for each kind of content.
//! Every test here is a look at flags or at the presence of a record.
use super::{Code, Error, FileFormat, Out};
use litchi_ppt::{RecordType, Slide};

#[derive(Clone, Copy)]
pub(super) enum Loss {
    Shapes,
    Text,
    Name,
    Formatting,
    Links,
    Placement,
    Appearance,
    Background,
    Design,
    Notes,
    Timing,
    Comments,
    Footers,
}

/// In the order of [`Loss`].
static MESSAGES: [&str; 13] = [
    "PPT dump leaves out shapes, pictures, tables and charts",
    "PPT dump leaves out text beyond the first title and body of a slide, and text that is too long to add",
    "PPT dump leaves out slide names that cannot be added",
    "PPT dump leaves out paragraph formats and character formats that vary within a placeholder",
    "PPT dump leaves out text hyperlinks",
    "PPT dump leaves out placeholder positions, which exceed the replay limits",
    "PPT dump leaves out fills, lines, margins and rotations of placeholders",
    "PPT dump leaves out picture backgrounds, and backgrounds that exceed the replay limits",
    "PPT dump leaves out slide masters with their fonts, colors and objects. A replay uses the master of a new presentation",
    "PPT dump leaves out speaker notes",
    "PPT dump leaves out transitions, animations, timings and hidden slides",
    "PPT dump leaves out comments",
    "PPT dump leaves out headers and footers",
];

#[derive(Default)]
pub(super) struct Losses(u16);

impl Losses {
    pub(super) fn add(&mut self, loss: Loss) {
        self.0 |= 1 << loss as u16;
    }

    pub(super) fn slide(&mut self, page: &Slide<'_>) {
        for record in &page.record().children {
            match record.record_type {
                // The notes page, by its nonzero reference.
                RecordType::SlideAtom if record.data.get(16..20).is_some_and(|id| id != [0; 4]) => {
                    self.add(Loss::Notes);
                },
                RecordType::SSSlideInfoAtom => self.add(Loss::Timing),
                RecordType::HeadersFooters => self.add(Loss::Footers),
                RecordType::ProgTags => {
                    // Comment10Container and ExtTimeNodeContainer.
                    let has = |header: [u8; 4]| {
                        contains(&record.data, header)
                            || record.children.iter().any(|c| contains(&c.data, header))
                    };
                    if has([0x0f, 0, 0xe0, 0x2e]) {
                        self.add(Loss::Comments);
                    }
                    if has([0x1f, 0, 0x44, 0xf1]) {
                        self.add(Loss::Timing);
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
    }

    pub(super) fn warn(&self, out: &mut Out) {
        for (i, message) in MESSAGES.iter().enumerate() {
            if self.0 & (1 << i) != 0 {
                out.warnings.push(
                    Error::new(Code::UnsupportedElement, *message).with_format(FileFormat::Ppt),
                );
            }
        }
    }
}

#[inline(never)]
fn contains(data: &[u8], header: [u8; 4]) -> bool {
    data.windows(4).any(|window| window == header)
}
