//! Resolves document and local header/footer records against the actual slide master.

use litchi_ppt::{
    HeaderFooter as Source, HeaderFooterParent, HeaderFooterParentOrdinal, HeaderFooterScope,
    Record, RecordType,
};

use super::model::{
    FieldKind, HeaderFooter, Placeholder, PlaceholderKind as Kind, Shape, ShapeKind, TextBody,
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

/// Older decks use the HeadersFootersAtom for both visibility and display
/// text. PowerPoint 2007 saves the master defaults separately and retains
/// each displayed placeholder in the drawing itself.
pub(super) fn master_flags(
    record: &Record,
    modern: bool,
    legacy: Option<&Source>,
    limits: &litchi_ppt::SourceLimits,
    location: Location,
    recorder: &mut Recorder<'_>,
) -> Result<Option<HeaderFooter>> {
    if !modern {
        return Ok(legacy.map(flags));
    }
    match litchi_ppt::SlideExtension::parse(record, limits) {
        Ok(extension) => Ok(extension.header_footer_defaults.map(|f| HeaderFooter {
            date: f.include_date,
            header: f.include_header,
            footer: f.include_footer,
            number: f.include_slide_number,
        })),
        Err(_) => {
            recorder.degraded(Category::HeadersFooters, location, Reason::UnreadableSource)?;
            Ok(None)
        },
    }
}

/// Source metacharacter sites in one drawing. The same layout can feed
/// slides with different footer strings, so keep the sites after resolving
/// the master's display text. Literal asterisks have no entry here.
pub(super) type Fields = std::collections::HashMap<u32, Vec<FieldSite>>;

pub(super) struct FieldSite {
    pub paragraph: usize,
    pub run: usize,
    pub marker: Marker,
}

#[derive(Clone, Copy)]
pub(super) enum Marker {
    Number,
    Header,
    Footer,
    GenericDate,
    Date(u8),
}

#[derive(Clone, Copy)]
pub(super) struct Context<'a> {
    pub source: Option<&'a Source>,
    pub number: Option<u32>,
}

pub(super) fn resolve(body: &mut TextBody, sites: &[FieldSite], context: Context<'_>) {
    let Context { source, number } = context;
    for site in sites {
        let Some(run) = body
            .paragraphs
            .get_mut(site.paragraph)
            .and_then(|p| p.runs.get_mut(site.run))
        else {
            continue;
        };
        let (kind, text) = match site.marker {
            Marker::Number => (
                Some(FieldKind::SlideNumber),
                number.map_or_else(|| "‹#›".to_owned(), |n| n.to_string()),
            ),
            Marker::Header => (
                None,
                source
                    .and_then(Source::display_header)
                    .unwrap_or_default()
                    .to_owned(),
            ),
            Marker::Footer => (
                None,
                source
                    .and_then(Source::display_footer)
                    .unwrap_or_default()
                    .to_owned(),
            ),
            Marker::GenericDate if source.is_some_and(|s| !s.options.use_current_datetime) => (
                None,
                source
                    .and_then(Source::display_user_date)
                    .unwrap_or_default()
                    .to_owned(),
            ),
            Marker::GenericDate | Marker::Date(_) => {
                let format = match site.marker {
                    Marker::Date(n) => n,
                    _ => source.map_or(1, |s| (s.options.datetime_format.get() + 1).min(13)),
                };
                (
                    Some(FieldKind::DateTimeFormat(format)),
                    source
                        .and_then(Source::display_user_date)
                        .unwrap_or_default()
                        .to_owned(),
                )
            },
        };
        run.field = kind;
        run.text = text;
    }
}

pub(super) enum Page<'a> {
    Slide {
        number: u32,
        local: bool,
        layout: &'a [Shape],
        fields: &'a Fields,
    },
    SlideMaster,
    PrintMaster,
}

pub(super) fn apply(
    shapes: &mut Vec<Shape>,
    fields: &Fields,
    source: &Source,
    page: Page<'_>,
    omit: bool,
) {
    let (page_number, inherited): (_, &[Shape]) = match page {
        Page::Slide { number, layout, .. } => (Some(number), layout),
        _ => (None, &[]),
    };
    let flags = flags(source);
    for (kind, visible) in [
        (Kind::Date, flags.date),
        (Kind::Footer, flags.footer),
        (Kind::SlideNumber, flags.number),
        (
            Kind::Header,
            flags.header && matches!(page, Page::PrintMaster),
        ),
    ] {
        let matches = |s: &Shape| s.placeholder.is_some_and(|p| p.kind == kind);
        let visible = visible && !omit;
        let existing = shapes.iter().position(matches);
        let stored = match kind {
            Kind::Date => source.display_user_date(),
            Kind::Footer => source.display_footer(),
            Kind::Header => source.display_header(),
            _ => None,
        };
        if !visible
            && existing.is_none()
            && (stored.is_none() || matches!(page, Page::Slide { local: false, .. }))
        {
            continue;
        }
        // A title master provides its own placeholder drawing. Missing fields
        // on that layout have no position on slides that use it.
        let template = inherited
            .iter()
            .find(|s| matches(s) && !(s.id == 0 && s.hidden && s.xfrm.is_none()));
        let marked = existing.map_or_else(
            || matches!(page, Page::Slide { fields, .. } if template.is_some_and(|s| fields.contains_key(&s.id))),
            |i| fields.contains_key(&shapes[i].id),
        );
        let shape = match existing {
            Some(index) => &mut shapes[index],
            None => {
                let mut shape = if let Some(template) = template {
                    let mut shape = template.clone();
                    if let Page::Slide { fields, number, .. } = page {
                        if let (Some(body), Some(sites)) =
                            (&mut shape.text, fields.get(&template.id))
                        {
                            resolve(
                                body,
                                sites,
                                Context {
                                    source: Some(source),
                                    number: Some(number),
                                },
                            );
                        }
                    }
                    shape
                } else {
                    // The display bit alone cannot draw a field: PowerPoint
                    // places it at the matching placeholder. Preserve dormant
                    // local text without introducing a visible shape.
                    if stored.is_none_or(str::is_empty)
                        || matches!(page, Page::Slide { local: false, .. })
                    {
                        continue;
                    }
                    let mut shape = Shape::new(0, ShapeKind::Shape { text_box: true });
                    shape.placeholder = Some(Placeholder { kind, index: 0 });
                    shape.hidden = true;
                    shape
                };
                shape.id = 0;
                shapes.push(shape);
                let last = shapes.len() - 1;
                &mut shapes[last]
            },
        };
        if !visible && !matches!(page, Page::SlideMaster) {
            shape.hidden = true;
        }
        if marked {
            continue;
        }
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
                    (source.options.datetime_format.get() + 1).min(13),
                )),
            ),
            Kind::SlideNumber => (
                page_number.map_or_else(|| "‹#›".to_owned(), |n| n.to_string()),
                Some(FieldKind::SlideNumber),
            ),
            _ => (
                cached
                    .filter(|_| existing.is_some() && !matches!(page, Page::SlideMaster))
                    .or(stored)
                    .or(cached)
                    .unwrap_or_default()
                    .to_owned(),
                None,
            ),
        };
        if let Some(field) = field {
            if update_field(body, field, &text) {
                continue;
            }
            // A decorated number placeholder can also hold entirely static
            // text. Only a numeric cache or a field marker can be replaced.
            if kind == Kind::SlideNumber
                && !existing_text.is_empty()
                && existing_text != "‹#›"
                && existing_text.trim().parse::<u32>().is_err()
            {
                continue;
            }
        }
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
                if let Some(run) = paragraph.runs.first_mut() {
                    run.field = Some(field);
                }
            }
        }
        *body = updated;
    }
}

/// Update the field itself, retaining surrounding runs, literal text and formatting.
pub(super) fn update_field(body: &mut TextBody, kind: FieldKind, cache: &str) -> bool {
    let mut found = false;
    for run in body.paragraphs.iter_mut().flat_map(|p| &mut p.runs) {
        if run
            .field
            .is_some_and(|f| (f == FieldKind::SlideNumber) == (kind == FieldKind::SlideNumber))
        {
            run.field = Some(kind);
            if kind == FieldKind::SlideNumber {
                cache.clone_into(&mut run.text);
            }
            found = true;
        }
    }
    if found {
        return true;
    }
    for paragraph in &mut body.paragraphs {
        let Some((index, offset)) = paragraph
            .runs
            .iter()
            .enumerate()
            .find_map(|(i, r)| r.text.find('*').map(|o| (i, o)))
        else {
            continue;
        };
        let mut before = paragraph.runs[index].clone();
        let mut field = before.clone();
        let mut after = before.clone();
        before.text.truncate(offset);
        field.field = Some(kind);
        field.text = if kind == FieldKind::SlideNumber {
            cache.to_owned()
        } else {
            String::new()
        };
        after.text = after.text[offset + 1..].to_owned();
        paragraph.runs.splice(
            index..=index,
            [before, field, after]
                .into_iter()
                .filter(|r| r.field.is_some() || !r.text.is_empty()),
        );
        return true;
    }
    false
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn slide_number_preserves_the_text_and_style_around_the_field() {
        let mut body = TextBody::plain("Slide n° * of 20");
        body.paragraphs[0].runs[0].props.bold = Some(true);
        assert!(update_field(&mut body, FieldKind::SlideNumber, "5"));
        assert_eq!(body.text(), "Slide n° 5 of 20");
        assert_eq!(
            body.paragraphs[0].runs[1].field,
            Some(FieldKind::SlideNumber)
        );
        assert!(
            body.paragraphs[0]
                .runs
                .iter()
                .all(|r| r.props.bold == Some(true))
        );
        assert!(update_field(&mut body, FieldKind::SlideNumber, "6"));
        assert_eq!(body.text(), "Slide n° 6 of 20");
    }
}
