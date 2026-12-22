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
    pub saved: Option<litchi_core::metadata::Timestamp>,
}

pub(super) fn resolve(body: &mut TextBody, sites: &[FieldSite], context: Context<'_>) {
    let Context {
        source,
        number,
        saved,
    } = context;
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
                        .filter(|s| !s.is_empty())
                        .map_or_else(|| date_cache(format, saved), str::to_owned),
                )
            },
        };
        run.field = kind;
        run.text = text;
    }
}

/// A binary automatic field usually stores only a marker. Cache the date
/// at the last saved revision so the package is deterministic. With no
/// source timestamp, a space keeps the field active in Office readers.
fn date_cache(format: u8, saved: Option<litchi_core::metadata::Timestamp>) -> String {
    let Some(stamp) = saved else {
        return " ".to_owned();
    };
    // These fields cache the saved FILETIME in UTC. PowerPoint's
    // predefined formats use English month and weekday names.
    let Some(dt) = stamp.naive() else {
        return " ".to_owned();
    };
    let (year, m, d, h, min, sec) = (
        dt.year(),
        dt.month(),
        dt.day(),
        dt.hour(),
        dt.minute(),
        dt.second(),
    );
    let month = [
        "January",
        "February",
        "March",
        "April",
        "May",
        "June",
        "July",
        "August",
        "September",
        "October",
        "November",
        "December",
    ][(m - 1) as usize];
    let weekday = [
        "Monday",
        "Tuesday",
        "Wednesday",
        "Thursday",
        "Friday",
        "Saturday",
        "Sunday",
    ][dt.weekday().to_monday_zero_offset() as usize];
    let short = &month[..3];
    let yy = year.rem_euclid(100);
    let hour = (h - 1).rem_euclid(12) + 1;
    let period = if h < 12 { "AM" } else { "PM" };
    match format {
        2 => format!("{weekday}, {month} {d}, {year:04}"),
        3 => format!("{d} {month} {year:04}"),
        4 => format!("{month} {d}, {year:04}"),
        5 => format!("{d}-{short}-{yy:02}"),
        6 => format!("{month} {year:04}"),
        7 => format!("{short}-{yy:02}"),
        8 => format!("{m:02}/{d:02}/{yy:02} {h:02}:{min:02}"),
        9 => format!("{m:02}/{d:02}/{yy:02} {hour}:{min:02} {period}"),
        10 => format!("{h:02}:{min:02}"),
        11 => format!("{h:02}:{min:02}:{sec:02}"),
        12 => format!("{hour}:{min:02} {period}"),
        13 => format!("{hour}:{min:02}:{sec:02} {period}"),
        _ => format!("{m:02}/{d:02}/{yy:02}"),
    }
}

pub(super) enum Page<'a> {
    Slide {
        number: u32,
        saved: Option<litchi_core::metadata::Timestamp>,
        local: bool,
        layout: &'a [Shape],
        fields: &'a Fields,
    },
    SlideMaster,
    PrintMaster,
}

pub(super) fn apply(shapes: &mut Vec<Shape>, source: &Source, page: Page<'_>, omit: bool) {
    let flags = flags(source);
    for (kind, visible, stored) in [
        (Kind::Date, flags.date, source.display_user_date()),
        (Kind::Footer, flags.footer, source.display_footer()),
        (Kind::SlideNumber, flags.number, None),
        (
            Kind::Header,
            flags.header && matches!(page, Page::PrintMaster),
            source.display_header(),
        ),
    ] {
        let is_placeholder = |shape: &Shape| shape.placeholder.is_some_and(|p| p.kind == kind);
        let visible = visible && !omit;
        if shapes.iter().any(is_placeholder) {
            if !visible && !matches!(page, Page::SlideMaster) {
                for shape in shapes.iter_mut().filter(|s| is_placeholder(s)) {
                    shape.hidden = true;
                }
            }
            continue;
        }
        // A setting switched off on a slide means no placeholder there; only
        // a master keeps an unshown stored setting.
        if !visible && (stored.is_none() || matches!(page, Page::Slide { .. })) {
            continue;
        }
        // A title master provides its own placeholder drawing. Missing fields
        // on that layout have no position on slides that use it.
        if let Page::Slide {
            number,
            saved,
            layout,
            fields,
            ..
        } = page
            && let Some(template) = layout
                .iter()
                .find(|s| is_placeholder(s) && !(s.id == 0 && s.hidden && s.xfrm.is_none()))
        {
            let mut shape = template.clone();
            if let (Some(body), Some(sites)) = (&mut shape.text, fields.get(&shape.id)) {
                resolve(
                    body,
                    sites,
                    Context {
                        source: Some(source),
                        number: Some(number),
                        saved,
                    },
                );
            }
            shape.id = 0;
            shapes.push(shape);
        } else if let Some(text) = stored.filter(|s| !s.is_empty())
            && !matches!(page, Page::Slide { local: false, .. })
        {
            // Preserve an explicitly stored but unplaced setting as a hidden
            // placeholder. There is no source geometry at which to display it.
            let mut shape = Shape::new(0, ShapeKind::Shape { text_box: true });
            shape.placeholder = Some(Placeholder { kind, index: 0 });
            shape.hidden = true;
            shape.text = Some(TextBody::plain(text));
            shapes.push(shape);
        }
    }
}

#[test]
fn automatic_fields_use_the_saved_utc_clock() {
    let saved = Some("2024-03-01T01:02:03+02:00".parse().unwrap());
    for (format, expected) in [
        (1, "02/29/24"),
        (2, "Thursday, February 29, 2024"),
        (3, "29 February 2024"),
        (4, "February 29, 2024"),
        (5, "29-Feb-24"),
        (6, "February 2024"),
        (7, "Feb-24"),
        (8, "02/29/24 23:02"),
        (9, "02/29/24 11:02 PM"),
        (10, "23:02"),
        (11, "23:02:03"),
        (12, "11:02 PM"),
        (13, "11:02:03 PM"),
    ] {
        assert_eq!(date_cache(format, saved), expected);
    }
}
