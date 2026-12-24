//! Restore PPT slide layouts and their first title and body on insertion.
//! A separate set for each shape would duplicate the retained deck history.
use super::{Code, ElementKind, Error, File, FileFormat, Out, Props, Result};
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
    let mut size = 8192usize;
    let mut directory = 0usize;
    let mut history = 0usize;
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
        // Each native revision appends the current slide list including
        // all outline text. Charge both endpoints plus CFB sector rounding.
        let bytes = props
            .iter()
            .filter_map(|(_, value)| value.as_text())
            .map(str::len)
            .sum::<usize>();
        directory += 128 + 2 * bytes;
        size += 4096;
        let revision = size + directory;
        let projected = history + 2 * revision;
        if projected > limits.max_snapshot_bytes() || out.items.len() >= limits.max_operations() {
            out.warnings.push(Error::new(
                Code::LimitExceeded,
                "PPT dump stopped before exceeding replay history or batch limits",
            ));
            break;
        }
        if out
            .items
            .len()
            .is_multiple_of(crate::format::ppt::write::add_slide::GROUP)
        {
            history = projected;
            size = revision;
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
fn fits(text: &str) -> bool {
    if text.contains('\0') || text.len() > 2 * 65_534 {
        return false;
    }
    let units = text.encode_utf16().count();
    units <= 32_767 || units <= 65_534 && text.chars().all(|c| c <= '\u{ff}')
}
