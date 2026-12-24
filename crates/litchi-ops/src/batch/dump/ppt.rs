//! Restore PPT slide layouts and their first title and body on insertion.
//! A separate set for each shape would duplicate the retained deck history.
use super::{Code, ElementKind, Error, File, FileFormat, Out, Props, Result};
use crate::format::ppt::write::add_slide::{GROUP, GROUP_TEXT};
use crate::{Key, transaction::SemanticLimits};
use litchi_ppt::shapes::{PlaceholderType as Kind, ShapeEnum};
use litchi_ppt::writer::spec::SlideLayoutType as Layout;

pub(super) fn slides(out: &mut Out, source: &File) -> Result<()> {
    if let Some(error) = crate::format::ppt::powerpoint95_refusal(source, "dumping") {
        return Err(error);
    }
    let File::Ppt(file) = (match source {
        File::Signed(signed) => signed.file(),
        file => file,
    }) else {
        return Err(super::refused(source));
    };
    let reader = file.reader()?;
    let limits = SemanticLimits::default();
    let mut history = History::default();
    let mut omitted = false;
    for index in 0..reader.slide_count() {
        let Some(page) = reader.slide_at(index)? else {
            continue;
        };
        let layout = page.layout().map_or(Layout::Blank, |l| l.geometry);
        let mut props = Props::new().with(
            Key::wire("layout"),
            crate::format::ppt::layout::names(layout).0,
        );
        if let Some(name) = page.name().filter(|s| !s.is_empty()) {
            if name.encode_utf16().count() <= 8192 && !name.contains('\0') {
                props.push(Key::wire("name"), name);
            } else {
                omitted = true;
            }
        }
        // Do not load speaker notes to report an omission.
        omitted |= page.timing().is_some()
            || page
                .record()
                .find_child(litchi_ppt::RecordType::SlideAtom)
                .and_then(|atom| atom.data.get(16..20))
                .is_some_and(|id| id != [0; 4]);
        let mut fields = [None, None];
        for shape in page.shapes()? {
            let ShapeEnum::Placeholder(p) = shape else {
                omitted = true;
                continue;
            };
            let slot = match p.placeholder_type() {
                Kind::Title | Kind::CenterTitle | Kind::VerticalTextTitle => 0,
                Kind::Body | Kind::SubTitle | Kind::VerticalTextBody => 1,
                _ => {
                    omitted = true;
                    continue;
                },
            };
            let text = shape.paragraph_text().unwrap_or_default();
            if text.is_empty() {
                continue;
            }
            if fields[slot].is_some() || layout == Layout::BigObject || !fits(text) {
                omitted = true;
            } else {
                fields[slot] = Some(text);
            }
        }
        for (key, value) in ["title", "text"].into_iter().zip(fields) {
            if let Some(text) = value {
                props.push(Key::wire(key), text.replace('\r', "\n"));
            }
        }
        if !history.admits(&props) || out.items.len() >= limits.max_operations() {
            out.warnings.push(Error::new(
                Code::LimitExceeded,
                "PPT dump stopped before exceeding replay history or batch limits",
            ));
            break;
        }
        out.add("/", ElementKind::Slide, props);
    }
    if omitted {
        out.warnings.push(
            Error::new(
                Code::UnsupportedElement,
                "PPT dump preserves only slide layouts, names and the first replayable title and body",
            )
            .with_format(FileFormat::Ppt),
        );
    }
    file.check_source()
}

// TextBytesAtom stores Latin-1. TextCharsAtom stores UTF-16.
fn stored(text: &str) -> usize {
    let units = text.encode_utf16().count();
    if text.chars().all(|c| c <= '\u{ff}') {
        units
    } else {
        2 * units
    }
}

fn fits(text: &str) -> bool {
    !text.contains('\0') && stored(text) <= 65_534
}

/// The size of the file and of its history while a replay adds the slides.
/// Each group of slides is one revision, which repeats the slide list with
/// all outline text. The history keeps the file before and after it.
struct History {
    file: usize,
    list: usize,
    past: usize,
    slides: usize,
    text: usize,
}

impl Default for History {
    fn default() -> Self {
        Self {
            file: 8192,
            list: 0,
            past: 0,
            slides: 0,
            text: 0,
        }
    }
}

impl History {
    fn admits(&mut self, props: &Props<'_>) -> bool {
        let texts = || props.iter().filter_map(|(_, value)| value.as_text());
        let text = texts().map(str::len).sum::<usize>();
        if self.slides == GROUP || self.text + text > GROUP_TEXT {
            self.past += 2 * (self.file + self.list);
            self.file += self.list;
            self.slides = 0;
            self.text = 0;
        }
        self.slides += 1;
        self.text += text;
        // The slide with its drawing, rounded to sectors.
        self.file += 4096;
        self.list += 128 + texts().map(stored).sum::<usize>();
        self.past + 2 * (self.file + self.list) <= SemanticLimits::default().max_snapshot_bytes()
    }
}
