//! Compare the placeholders of a deck with those that a replay adds.
use super::{File, FileFormat, Kind, Layout, Props, Result, ShapeEnum};
use crate::batch::{BatchItem, BatchMode};
use crate::format::ppt::{layout::names, node::length};
use crate::{Key, value::Color};
use litchi_ppt::odraw::{self, prop::Id};
use litchi_ppt::shapes::shape::Shape as _;
use litchi_ppt::{Presentation, Slide, text_edit::TextRuns};

/// Left, top, width and height.
pub(super) type Bounds = (i32, i32, i32, i32);

/// A title (slot 0) or body (slot 1) of a slide.
pub(super) struct Placed {
    pub(super) slide: usize,
    pub(super) slot: usize,
    pub(super) layout: Layout,
    pub(super) bounds: Bounds,
    pub(super) format: Option<Format>,
}

impl Placed {
    /// The path in the replayed deck, which adds the title first.
    fn path(&self) -> String {
        format!("/slide[{}]/shape[{}]", self.slide, self.slot + 1)
    }
}

/// Whether a replay adds a body placeholder without text to fill it.
pub(super) fn has_body(layout: Layout) -> bool {
    !matches!(
        layout,
        Layout::Blank | Layout::TitleOnly | Layout::FourObjects | Layout::BigObject
    )
}

/// What a replay gives the title and the body of one layout.
struct Slots {
    layout: Layout,
    found: [Option<(Bounds, Values)>; 2],
}

/// A new deck with one slide of each layout in use.
pub(super) struct Probe {
    file: File,
    slots: Vec<Slots>,
}

impl Probe {
    pub(super) fn new(size: Option<BatchItem<'static>>, placed: &[Placed]) -> Result<Self> {
        let mut slots: Vec<Slots> = Vec::new();
        for place in placed {
            if !slots.iter().any(|slots| slots.layout == place.layout) {
                slots.push(Slots {
                    layout: place.layout,
                    found: [None, None],
                });
            }
        }
        let mut file = crate::create(FileFormat::Ppt)?;
        if !slots.is_empty() {
            let mut items = Vec::from_iter(size);
            items.extend(slots.iter().map(|slots| {
                let mut item = BatchItem::new("add");
                item.parent = Some("/".into());
                item.kind = Some("slide".into());
                item.props = Some(
                    Props::new()
                        .with(Key::wire("layout"), names(slots.layout).0)
                        .with(Key::wire("title"), "x")
                        .with(Key::wire("text"), "x"),
                );
                item
            }));
            file = file.batch(&items, BatchMode::Atomic)?.into_file();
        }
        if let File::Ppt(deck) = &file {
            let reader = deck.reader()?;
            for (index, slots) in slots.iter_mut().enumerate() {
                let Some(page) = reader.slide_at(index)? else {
                    continue;
                };
                for shape in page.shapes()? {
                    let ShapeEnum::Placeholder(p) = shape else {
                        continue;
                    };
                    let slot = usize::from(!matches!(
                        p.placeholder_type(),
                        Kind::Title | Kind::CenterTitle | Kind::VerticalTextTitle
                    ));
                    if let Some(runs) = reader.shared_shape_text_runs(index, shape.id())?
                        && slots.found[slot].is_none()
                    {
                        let values = values(&reader, &page, &runs)?;
                        slots.found[slot] = Some((p.bounds(), values));
                    }
                }
            }
        }
        Ok(Self { file, slots })
    }

    fn slot(&self, place: &Placed) -> Option<&(Bounds, Values)> {
        self.slots
            .iter()
            .find(|slots| slots.layout == place.layout)
            .and_then(|slots| slots.found[place.slot].as_ref())
    }

    /// The commands that move placeholders to where the deck has them.
    pub(super) fn moved(&self, placed: &[Placed]) -> Vec<(String, Props<'static>)> {
        let moved = placed.iter().filter(|place| {
            self.slot(place)
                .is_some_and(|(bounds, _)| *bounds != place.bounds)
        });
        moved
            .map(|place| {
                let mut props = Props::new();
                let (x, y, width, height) = place.bounds;
                for (key, value) in [("x", x), ("y", y), ("width", width), ("height", height)] {
                    props.push(Key::wire(key), length(value).to_string());
                }
                (place.path(), props)
            })
            .collect()
    }

    /// The commands that format the text of placeholders, and whether they
    /// restore every format.
    pub(super) fn formatted(
        &self,
        placed: &[Placed],
    ) -> Result<(Vec<(String, Props<'static>)>, bool)> {
        let fonts = match &self.file {
            File::Ppt(deck) => deck.reader()?.base_fonts()?,
            _ => None,
        };
        let mut complete = true;
        let mut commands = Vec::new();
        for place in placed {
            let (Some(format), Some((_, usual))) = (&place.format, self.slot(place)) else {
                continue;
            };
            complete &= format.complete;
            let mut props = Props::new();
            for (i, (key, mask)) in KEYS.into_iter().enumerate() {
                if format.own & mask == 0
                    || format.values[i].is_some() && format.values[i] == usual[i]
                {
                    continue;
                }
                match &format.values[i] {
                    // A replay cannot add fonts to the deck.
                    Some(name)
                        if key == "font"
                            && !fonts.as_ref().is_some_and(|base| {
                                base.fonts.iter().filter(|font| font.name == *name).count() == 1
                            }) =>
                    {
                        complete = false;
                    },
                    Some(value) => props.push(Key::wire(key), value.clone()),
                    None => complete = false,
                }
            }
            if !props.is_empty() {
                commands.push((place.path(), props));
            }
        }
        Ok((commands, complete))
    }

    /// Whether the deck has only the master of a new presentation.
    pub(super) fn same_design(&self, source: &Presentation) -> Result<bool> {
        let File::Ppt(deck) = &self.file else {
            return Ok(false);
        };
        let new = deck.reader()?;
        let (Ok(old), new) = (source.masters(), new.masters()?) else {
            return Ok(false);
        };
        Ok(old.title().is_empty()
            && old
                .main()
                .iter()
                .map(|m| m.record())
                .eq(new.main().iter().map(|m| m.record())))
    }
}

/// Whether the shape has a look of its own that no command restores.
pub(super) fn decorated(shape: &odraw::Shape<'_>) -> bool {
    let props = shape.props();
    props.get_bool(Id::Filled) == Some(true)
        || props.get_bool(Id::AnyLine) == Some(true)
        || props.get_bool(Id::Shadow) == Some(true)
        || props.get_int(Id::Rotation).unwrap_or(0) != 0
        || [
            Id::TextLeft,
            Id::TextTop,
            Id::TextRight,
            Id::TextBottom,
            Id::AnchorText,
        ]
        .into_iter()
        .any(|id| props.get_int(id).is_some())
}

/// The keys of a character format with their [MS-PPT] CFMasks bits.
const KEYS: [(&str, u32); 6] = [
    ("bold", 1),
    ("italic", 2),
    ("underline", 4),
    ("font", 0x1_0000),
    ("size", 0x2_0000),
    ("color", 0x4_0000),
];

/// The values of [`KEYS`]. A value that varies within the text is absent.
type Values = [Option<String>; KEYS.len()];

fn values(reader: &Presentation, page: &Slide<'_>, runs: &TextRuns) -> Result<Values> {
    // The final paragraph mark counts only when there is nothing else.
    let end = runs.text().encode_utf16().count().max(1);
    let Some(style) = runs.common_style(reader, page, 0..end) else {
        return Ok(Default::default());
    };
    let character = style.character;
    let font = match style.font {
        Some(index) => reader
            .base_fonts()?
            .and_then(|base| base.get(index).map(|font| font.name.clone())),
        None => None,
    };
    Ok([
        character.bold.map(|on| on.to_string()),
        character.italic.map(|on| on.to_string()),
        character
            .underline
            .map(|on| if on { "single" } else { "none" }.to_owned()),
        font,
        character.size.map(|size| format!("{size}pt")),
        character
            .color
            .map(|[r, g, b]| Color::rgb(r, g, b).to_string()),
    ])
}

/// The character format that a text states itself.
pub(super) struct Format {
    own: u32,
    values: Values,
    complete: bool,
}

pub(super) fn format(
    reader: &Presentation,
    page: &Slide<'_>,
    runs: &TextRuns,
) -> Result<Option<Format>> {
    let end = runs.text().encode_utf16().count();
    let mut own = 0;
    for run in runs.runs().iter().filter(|run| run.start < end) {
        own |= run.format.masks();
    }
    let known = KEYS.iter().fold(0, |known, (_, mask)| known | mask);
    let complete = !runs.has_paragraph_styles() && own & !known == 0;
    if own == 0 && complete {
        return Ok(None);
    }
    Ok(Some(Format {
        own,
        values: if own & known == 0 {
            Default::default()
        } else {
            values(reader, page, runs)?
        },
        complete,
    }))
}
