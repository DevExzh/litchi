//! Resolves document and local header/footer records against the actual slide master.

use litchi_ppt::{
    HeaderFooter as Source, HeaderFooterParent, HeaderFooterParentOrdinal, HeaderFooterScope,
    Record, RecordType,
};

use super::model::{
    FieldKind, HeaderFooter, Placeholder, PlaceholderKind as Kind, Shape, ShapeKind, TextBody, Xfrm,
};
use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};

pub(super) fn read(
    record: &Record,
    scope: HeaderFooterScope,
    recorder: &mut Recorder<'_>,
    location: Location,
) -> Result<Option<Source>> {
    let instance = match scope {
        HeaderFooterScope::PresentationSlides => 3,
        HeaderFooterScope::NotesAndHandouts => 4,
        HeaderFooterScope::Local { .. } => 0,
    };
    let mut result = None;
    for entry in record
        .children
        .iter()
        .filter(|r| r.record_type == RecordType::HeadersFooters && r.instance == instance)
    {
        match Source::parse_record(entry, scope) {
            Ok(entry) if result.is_none() => {
                recorder.converted(Category::HeadersFooters, 1);
                result = Some(entry);
            },
            _ => recorder.degraded(Category::HeadersFooters, location, Reason::UnreadableSource)?,
        }
    }
    Ok(result)
}

pub(super) fn local(
    record: &Record,
    parent: HeaderFooterParent,
    index: usize,
    defaults: Option<&Source>,
    recorder: &mut Recorder<'_>,
    location: Location,
) -> Result<Option<Source>> {
    let scope = HeaderFooterScope::Local {
        parent,
        parent_ordinal: HeaderFooterParentOrdinal::new(index),
    };
    let Some(mut local) = read(record, scope, recorder, location)? else {
        return Ok(defaults.cloned());
    };
    if let Some(defaults) = defaults {
        if local.user_date.is_none() {
            local.user_date.clone_from(&defaults.user_date);
        }
        if local.footer.is_none() {
            local.footer.clone_from(&defaults.footer);
        }
        if local.header.is_none() {
            local.header.clone_from(&defaults.header);
        }
    }
    Ok(Some(local))
}

pub(super) fn flags(source: &Source) -> HeaderFooter {
    let opts = source.options;
    HeaderFooter {
        date: opts.show_date,
        number: opts.show_slide_number,
        header: opts.show_header,
        footer: opts.show_footer,
    }
}

pub(super) fn apply(
    shapes: &mut Vec<Shape>,
    inherited: &[Shape],
    source: &Source,
    page_number: Option<u32>,
    size: (i64, i64),
    omit: bool,
) {
    let flags = flags(source);
    for (kind, visible) in [
        (Kind::Date, flags.date),
        (Kind::Footer, flags.footer),
        (Kind::SlideNumber, flags.number),
        (Kind::Header, flags.header && page_number.is_none()),
    ] {
        let matches = |s: &Shape| s.placeholder.is_some_and(|p| p.kind == kind);
        let visible = visible && !omit;
        let existing = shapes.iter().position(matches);
        if !visible {
            // A hidden placeholder still carries its text for editing and later re-enabling.
            if let Some(index) = existing {
                shapes[index].hidden = true;
            }
            continue;
        }
        let template = inherited.iter().find(|s| matches(s));
        let shape = match existing {
            Some(index) => &mut shapes[index],
            None => {
                let mut shape = template.cloned().unwrap_or_else(|| {
                    let mut shape = Shape::new(0, ShapeKind::Shape { text_box: true });
                    shape.placeholder = Some(Placeholder { kind, index: 0 });
                    let column = match kind {
                        Kind::Footer => 1,
                        Kind::SlideNumber => 2,
                        _ => 0,
                    };
                    shape.xfrm = Some(Xfrm {
                        x: size.0 * column / 3,
                        y: if kind == Kind::Header {
                            0
                        } else {
                            size.1 * 93 / 100
                        },
                        cx: size.0 / 3,
                        cy: size.1 * 7 / 100,
                        ..Xfrm::default()
                    });
                    shape
                });
                shape.id = 0;
                shape.hidden = false;
                shapes.push(shape);
                let last = shapes.len() - 1;
                &mut shapes[last]
            },
        };
        // Recent PowerPoint versions store the slide's actual text on the
        // shape. The CString supplies it for older decks or empty placeholders.
        let body = shape.text.get_or_insert_with(TextBody::default);
        let existing_text = body.text();
        let cached =
            (!existing_text.is_empty() && existing_text != "*").then_some(existing_text.as_str());
        let (text, field) = match kind {
            Kind::Date if source.options.use_current_datetime => (
                cached.unwrap_or_default().to_owned(),
                Some(FieldKind::DateTimeFormat(
                    source
                        .options
                        .datetime_format
                        .get()
                        .saturating_add(1)
                        .min(13),
                )),
            ),
            Kind::Date => (
                cached
                    .filter(|_| existing.is_some())
                    .or(source.display_user_date())
                    .or(cached)
                    .unwrap_or_default()
                    .to_owned(),
                None,
            ),
            Kind::SlideNumber => (
                page_number.map_or_else(|| "‹#›".to_owned(), |n| n.to_string()),
                Some(FieldKind::SlideNumber),
            ),
            Kind::Footer => (
                cached
                    .filter(|_| existing.is_some())
                    .or(source.display_footer())
                    .or(cached)
                    .unwrap_or_default()
                    .to_owned(),
                None,
            ),
            _ => (
                cached
                    .filter(|_| existing.is_some())
                    .or(source.display_header())
                    .or(cached)
                    .unwrap_or_default()
                    .to_owned(),
                None,
            ),
        };
        if field.is_none() && text == existing_text {
            continue;
        }
        let mut updated = TextBody::plain(&text);
        updated.props = body.props;
        for paragraph in &mut updated.paragraphs {
            if let Some(old) = body.paragraphs.first() {
                paragraph.props = old.props.clone();
                if let Some(run) = paragraph.runs.first_mut()
                    && let Some(old) = old.runs.first()
                {
                    run.props = old.props.clone();
                }
            }
            if let Some(field) = field {
                if paragraph.runs.is_empty() {
                    paragraph.runs.push(super::model::Run {
                        text: String::new(),
                        props: Default::default(),
                        line_break: false,
                        field: None,
                    });
                }
                paragraph.runs[0].field = Some(field);
            }
        }
        *body = updated;
    }
}
