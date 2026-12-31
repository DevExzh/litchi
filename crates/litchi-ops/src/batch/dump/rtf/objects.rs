//! Append zero-width objects after the body has been replayed: a run cannot
//! be added across a field or a picture that is already there. An object can
//! be replayed where a paragraph starts or ends.

use super::{Code, ElementKind, Error, Out, Props};
use crate::{BatchItem, Key, format::rtf::Rtf, transaction::SemanticLimits};
use litchi_rtf::{BodyStoryEvent as Event, ImageType, Package, Picture};
use std::collections::HashSet;

pub(in crate::batch::dump) mod bookmarks;

/// The bytes that all objects may take in the one edit that replays them.
const BUDGET: usize = 2 * 1024 * 1024;

#[derive(Clone, Copy)]
enum Object {
    Field(usize),
    Bookmark(usize),
    Picture(usize),
    Note(usize),
    Comment(usize),
    Break(litchi_rtf::edit::BreakKind),
}

/// Every object of the body with its text position, in source order.
fn objects(file: &Rtf) -> Vec<(usize, Object)> {
    let package = file.package();
    let raw = package.raw();
    let events = raw.body_story_events();
    let bookmarks = raw.bookmarks().bookmarks();
    let mut pictures = package.inline_pictures_from(0, 0).peekable();
    let mut out = Vec::new();
    for (order, event) in events.iter().enumerate() {
        // The order of a direct picture is the number of events before it. A
        // picture in Word's wrapper has an event of its own.
        while let Some((i, at)) = pictures.next_if(|(i, _)| {
            package
                .picture_body_order(*i)
                .is_some_and(|(before, _)| before <= order)
                || matches!(*event, Event::PictureCompatibility(record)
                    if raw.picture_compatibility_records().get(record)
                        .is_some_and(|record| record.picture_index == *i))
        }) {
            out.push((at, Object::Picture(i)));
        }
        out.extend(match *event {
            Event::Field(i) => package
                .fields()
                .get(i)
                .map(|f| (f.position, Object::Field(i))),
            Event::BookmarkStart(i) => bookmarks
                .get(i)
                .map(|mark| (mark.position, Object::Bookmark(i))),
            Event::AnnotationEnd(i) => package
                .annotations()
                .get(i)
                .map(|a| (a.range_end, Object::Comment(i))),
            Event::PageBreak(b) => {
                Some((b.position, Object::Break(litchi_rtf::edit::BreakKind::Page)))
            },
            Event::ColumnBreak(b) => Some((
                b.position,
                Object::Break(litchi_rtf::edit::BreakKind::Column),
            )),
            Event::Note(i) => package
                .notes()
                .get(i)
                .map(|note| (note.position, Object::Note(i))),
            _ => None,
        });
    }
    out.extend(
        file.breaks()
            .iter()
            .filter(|(_, kind)| *kind == litchi_rtf::edit::BreakKind::Line)
            .map(|&(at, kind)| (at, Object::Break(kind))),
    );
    out.extend(pictures.map(|(i, at)| (at, Object::Picture(i))));
    // A field can follow the objects of its own result.
    let mut order: Vec<_> = out.iter().enumerate().map(|(i, o)| (o.0, i)).collect();
    order.sort_unstable();
    order
        .into_iter()
        .filter_map(|(_, i)| out.get(i).copied())
        .collect()
}

pub(in crate::batch::dump) fn append(out: &mut Out, file: &Rtf, path: &str) {
    let package = file.package();
    let raw = package.raw();
    if package.has_story_deletions() || !package.revisions().is_empty() {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "RTF dump uses current text and omits tracked changes",
        ));
    }
    if package
        .fields()
        .iter()
        .any(|f| f.field_type == litchi_rtf::FieldType::Shape && !f.shapes.is_empty())
    {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "RTF dump omits text boxes embedded in SHAPE fields",
        ));
    }
    if package.fields().is_empty()
        && package.pictures().is_empty()
        && raw.bookmarks().bookmarks().is_empty()
        && package.notes().is_empty()
        && package.annotations().is_empty()
        && file.breaks().is_empty()
    {
        return;
    }
    let mut objects = objects(file).into_iter().peekable();
    let mut labels = std::mem::take(&mut out.rtf_tables.labels.spans)
        .into_iter()
        .peekable();
    let mut replaced = Vec::new();
    let mut pending = Vec::new();
    let mut seen = HashSet::new();
    // The text position of a bookmark in a cell is that of the next paragraph.
    let placed = package.tables().is_empty() || !package.has_cell_marks();
    let mut budget = BUDGET;
    let mut links = Vec::new();
    let mut snapshots = 1usize;
    // A best-effort replay keeps both endpoints of each individual edit.
    // Reserve space for the body and the growing prefix of inline objects.
    let mut history = SemanticLimits::default().max_snapshot_bytes();
    let body = package
        .body()
        .len()
        .saturating_add(out.items.len().saturating_mul(256));
    let mut exact = true;
    let blank = if package.notes().is_empty() {
        None
    } else {
        Package::new().ok()
    };
    let max = SemanticLimits::default().max_operations();
    if !package.fields().is_empty() {
        out.items
            .reserve_exact(objects.len().min(max.saturating_sub(out.items.len())));
    }
    for (i, paragraph) in package.body().paragraphs().enumerate() {
        let range = paragraph.text_range();
        let first = out.items.len();
        let first_link = links.len();
        let mut runs = paragraph.runs().enumerate();
        let mut end = range.start;
        let mut previous = None;
        let mut lines = 0;
        let last_text = package
            .text()
            .get(range.clone())
            .map_or(range.end, |t| range.start + t.trim_end_matches('\n').len());
        while let Some((at, object)) = objects.next_if(|(at, _)| *at <= range.end) {
            // Run locations refer to the text before the line breaks are inserted.
            let at_no_lines = at.saturating_sub(lines);
            let line = matches!(object, Object::Break(litchi_rtf::edit::BreakKind::Line));
            lines += usize::from(line);
            let run = if matches!(
                object,
                Object::Note(_) | Object::Comment(_) | Object::Break(_)
            ) && at_no_lines > range.start
                && at < last_text
            {
                while end < at_no_lines {
                    let Some((i, run)) = runs.next() else { break };
                    end += run.text().len();
                    previous = Some(i + 1);
                }
                previous.filter(|_| end == at_no_lines)
            } else {
                None
            };
            let label = if let Object::Bookmark(i) = object {
                labels.next_if(|(index, _, _)| *index == i)
            } else {
                None
            };
            if let Some((index, span, leading)) = label {
                if let Some(mark) = raw.bookmarks().bookmarks().get(index)
                    && placed
                    && out.items.len() + pending.len() < max
                    && litchi_rtf::edit::InlineObject::valid_bookmark_name(&mark.name)
                    && seen.insert(mark.name.to_string())
                    && let Some(remaining) = budget.checked_sub(bookmarks::charge(mark))
                {
                    budget = remaining;
                    pending.push((index, span, leading, out.items.len()));
                } else {
                    exact = false;
                }
                continue;
            }
            let at_end = at >= last_text;
            // Tables have their own run axes. An interior position in
            // such a document cannot be resolved by the body run map.
            let item = if at_no_lines != range.start
                && !at_end
                && (run.is_none() || !package.tables().is_empty())
                || out.items.len() >= max
            {
                None
            } else {
                match object {
                    Object::Field(i) => field(package, i, &mut exact),
                    Object::Bookmark(i) => raw
                        .bookmarks()
                        .bookmarks()
                        .get(i)
                        .filter(|mark| {
                            placed
                                && mark.content.is_empty()
                                && litchi_rtf::edit::InlineObject::valid_bookmark_name(&mark.name)
                        })
                        .map(bookmark),
                    Object::Picture(i) => package
                        .pictures()
                        .get(i)
                        .filter(|pic| pic.data().len() < budget / 2)
                        .and_then(picture),
                    Object::Break(kind) if path == "/body" => {
                        let mut props = Props::new();
                        push(
                            &mut props,
                            "breakType",
                            Some(crate::format::rtf::breaks::name(kind)),
                        );
                        Some((ElementKind::Break, props))
                    },
                    Object::Break(_) => None,
                    Object::Comment(i) => package
                        .annotations()
                        .get(i)
                        .filter(|a| {
                            path == "/body"
                                && !package.annotation_in_cell(i)
                                && a.position == a.range_end
                                && !a.text.is_empty()
                                && a.story_events.is_empty()
                                && !a
                                    .text
                                    .chars()
                                    .any(|ch| ch.is_control() && !matches!(ch, '\n' | '\t'))
                                && !a
                                    .author
                                    .chars()
                                    .chain(a.initials.chars())
                                    .any(char::is_control)
                                && a.date
                                    .as_deref()
                                    .is_none_or(litchi_rtf::edit::CommentPatch::valid_date)
                        })
                        .map(|a| {
                            let mut props = Props::new();
                            push(&mut props, "text", Some(&a.text));
                            push(&mut props, "author", Some(&a.author));
                            push(&mut props, "initials", Some(&a.initials));
                            push(&mut props, "date", a.date.as_deref());
                            exact &= a.parent_id.is_none() && a.time.is_none() && a.icon.is_none();
                            (ElementKind::Comment, props)
                        }),
                    Object::Note(i) => blank
                        .as_ref()
                        .filter(|_| placed)
                        .and_then(|blank| note(file, i, blank, &mut exact)),
                }
            };
            // A name is unique, and one copy of an image is enough of a script.
            let item = item.filter(|(kind, props)| {
                let first = props.iter().next().and_then(|(_, value)| value.as_text());
                !matches!(kind, ElementKind::Bookmark | ElementKind::Picture)
                    || seen.insert(first.unwrap_or_default().to_owned())
            });
            let Some((kind, props)) = item else {
                exact = false;
                continue;
            };
            let charge = props
                .iter()
                .map(|(_, value)| value.as_text().map_or(8, str::len))
                .sum::<usize>()
                .saturating_add(256);
            if charge > budget {
                exact = false;
                continue;
            }
            if matches!(object, Object::Note(_) | Object::Comment(_)) {
                let endpoints = body
                    .saturating_add(BUDGET - budget + charge)
                    .saturating_mul(2);
                let Some(left) = history.checked_sub(endpoints) else {
                    exact = false;
                    continue;
                };
                history = left;
                snapshots += 1;
            }
            budget -= charge;
            let mut item = BatchItem::new("add");
            item.kind = Some(kind.as_str().into());
            item.parent = Some(match run {
                Some(run) => format!("{path}/p[{}]/r[{run}]", i + 1).into(),
                None => format!("{path}/p[{}]", i + 1).into(),
            });
            item.index = (!at_end && run.is_none()).then_some(0);
            if let Object::Field(field) = object
                && package
                    .fields()
                    .get(field)
                    .is_some_and(|f| f.field_type == litchi_rtf::field::FieldType::Hyperlink)
            {
                links.push((out.items.len(), field));
            }
            item.props = Some(props);
            out.items.push(item);
        }
        if !pending.is_empty() {
            exact &= bookmarks::settle(
                out,
                raw.bookmarks().bookmarks(),
                (i, range),
                &mut pending,
                &mut replaced,
                (&mut seen, &mut budget),
                &mut links[first_link..],
            );
        }
        // Each object at the start goes before the ones already there.
        let added = out.items.get_mut(first..).unwrap_or_default();
        let start = added.partition_point(|item| item.index.is_some());
        added[..start].reverse();
        for (item, _) in links.iter_mut().skip(first_link) {
            if *item < first + start {
                *item = first + start - 1 - (*item - first);
            }
        }
    }
    // Reserve the entire replayable prefix before spending any space on
    // link formatting. It shares each later history snapshot with the text.
    // Each link already reserved 256 bytes beyond its operands and text.
    // Keep 96 for the field and switches and use the rest for run controls.
    budget = budget.min(history / (2 * snapshots)) + links.len() * 160;
    let mut omitted = Vec::new();
    for (item, field) in links {
        if let Some(cmd) = out.items.get_mut(item) {
            let props = cmd
                .props
                .as_mut()
                .filter(|_| cmd.kind.as_deref() == Some("hyperlink"));
            link_style(package, field, props, &mut budget, &mut omitted);
        }
    }
    let mut losses = package.hyperlink_omissions().peekable();
    if !omitted.is_empty() || losses.peek().is_some() {
        let mut message = String::from("dump skipped RTF link formatting or embedded content");
        for word in losses {
            message.push_str(" \\");
            message.push_str(word);
        }
        for key in omitted {
            message.push(' ');
            message.push_str(key);
        }
        out.warnings
            .push(Error::new(Code::UnsupportedElement, message));
    }
    if !replaced.is_empty() {
        let mut skip = replaced.into_iter().peekable();
        let mut i = 0;
        out.items.retain(|_| {
            let keep = skip.next_if_eq(&i).is_none();
            i += 1;
            keep
        });
    }
    if !exact || objects.peek().is_some() {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "dump skipped RTF bookmarks, fields or pictures inside a paragraph's text, link formatting, comments, breaks or notes with settings that replay cannot write, or those beyond its limits",
        ));
    }
}

type Item = (ElementKind, Props<'static>);

/// Set a property that has a text.
#[inline(never)]
fn push(props: &mut Props<'static>, key: &'static str, value: Option<&str>) {
    if let Some(value) = value.filter(|value| !value.is_empty()) {
        props.push(Key::wire(key), value.to_owned());
    }
}

fn bookmark(mark: &litchi_rtf::Bookmark<'_>) -> Item {
    let mut props = Props::new();
    push(&mut props, "name", Some(&mark.name));
    push(&mut props, "text", Some(&mark.content));
    (ElementKind::Bookmark, props)
}

fn field(package: &Package, i: usize, exact: &mut bool) -> Option<Item> {
    let field = package.fields().get(i)?;
    if field.field_type == litchi_rtf::FieldType::Shape && !field.shapes.is_empty() {
        return None;
    }
    let code = field.instruction.trim();
    let text = if field.field_type == litchi_rtf::field::FieldType::Hyperlink {
        package.hyperlink_replay_text(i)?
    } else {
        std::borrow::Cow::Borrowed(field.result.as_ref())
    };
    if field
        .result_events
        .iter()
        .any(|&event| field.hyperlink_drawing(event).is_none())
        || text.len() > litchi_rtf::field::MAX_RESULT_LEN
        || code.is_empty()
        || code.chars().any(char::is_control)
        || text.chars().any(|c| c.is_control() && c != '\t')
    {
        return None;
    }
    // The state bits, such as a lock, are lost.
    *exact &= field.status == Default::default();
    // Only a link that `add` spells the same way is written as one.
    let link = field
        .hyperlink()
        .filter(|link| link.has_canonical_instruction());
    // Allocate once, including any formatting filled in after budgeting.
    let capacity = link.as_ref().map_or(2, |link| {
        let n = usize::from(link.external_target().is_some())
            + usize::from(link.bookmark().is_some())
            + usize::from(link.screen_tip().is_some())
            + usize::from(!text.is_empty());
        n + package.hyperlink_replay_formats(i).next().map_or(0, |f| {
            usize::from(f.bold().is_some())
                + usize::from(f.italic().is_some())
                + usize::from(f.size().is_some())
                + usize::from(f.underline().is_some())
                + usize::from(f.font_name(package).is_some())
                + usize::from(f.foreground(package).is_some())
        })
    });
    let mut props = Props::with_capacity(capacity);
    let kind = if let Some(link) = link {
        push(&mut props, "url", link.external_target());
        push(
            &mut props,
            if link.external_target().is_some() {
                "docLocation"
            } else {
                "anchor"
            },
            link.bookmark(),
        );
        push(&mut props, "tooltip", link.screen_tip());
        ElementKind::Hyperlink
    } else {
        push(&mut props, "instruction", Some(code));
        ElementKind::Field
    };
    push(&mut props, "text", Some(&text));
    if kind == ElementKind::Field && field.field_type == litchi_rtf::field::FieldType::Hyperlink {
        *exact = false;
    }
    Some((kind, props))
}

fn link_style(
    package: &Package,
    i: usize,
    mut props: Option<&mut Props<'static>>,
    budget: &mut usize,
    omitted: &mut Vec<&'static str>,
) {
    use crate::format::rtf::links;
    let mut formats = package.hyperlink_replay_formats(i);
    let Some(first) = formats.next() else {
        return;
    };
    let mut missing = |key| {
        if !omitted.contains(&key) {
            omitted.push(key);
        }
    };
    for other in formats.filter(|f| *f != first) {
        for (j, spec) in links::PROPS.iter().enumerate().skip(6) {
            if links::style(package, &other, j) != links::style(package, &first, j) {
                missing(spec.name);
            }
        }
    }
    for (j, spec) in links::PROPS.iter().enumerate().skip(6) {
        if let Some(value) = links::style(package, &first, j) {
            use crate::node::Value;
            use crate::props::PropValue;
            let Some(props) = props.as_deref_mut() else {
                missing(spec.name);
                continue;
            };
            let (cost, value) = match value {
                Value::Text(name) if litchi_rtf::edit::RunTables::can_append_font(&name) => {
                    // ASCII never needs a Unicode escape. Even a brace or
                    // backslash costs only two bytes in the font table.
                    let expansion = if name.is_ascii() { 2 } else { 8 };
                    (
                        name.len() * expansion + 48,
                        PropValue::from(name.into_owned()),
                    )
                },
                Value::Bool(flag) => (4, PropValue::Bool(flag)),
                Value::Length(size) => (10, PropValue::Length(size)),
                Value::Color(color) => (48, PropValue::Color(color)),
                Value::Token(token) => (16, PropValue::from(token)),
                _ => {
                    missing(spec.name);
                    continue;
                },
            };
            if cost > *budget {
                missing(spec.name);
                continue;
            }
            *budget -= cost;
            props.push(Key::wire(spec.name), value);
        } else if spec.name == "underline" && first.underline().is_some() {
            missing(spec.name);
        }
    }
}

fn picture(pic: &Picture<'_>) -> Option<Item> {
    use base64::Engine as _;
    let mime = match pic.image_type {
        ImageType::Png => "png",
        ImageType::Jpeg => "jpeg",
        _ => return None,
    };
    if pic.image_type == ImageType::Jpeg && !pic.data().ends_with(&[0xff, 0xd9])
        || !litchi_imgconv::frame::complete(pic.data())
        || litchi_imgconv::frame::dimensions(pic.data()).is_none()
    {
        return None;
    }
    let mut props = Props::new();
    let mut src = format!("data:image/{mime};base64,");
    base64::engine::general_purpose::STANDARD.encode_string(pic.data(), &mut src);
    push(&mut props, "src", Some(&src));
    let [Some(width @ 1..), Some(height @ 1..)] = pic.display_twips() else {
        return None;
    };
    let points = |twips| f64::from(twips) / 20.0;
    push(&mut props, "width", Some(&format!("{}pt", points(width))));
    push(&mut props, "height", Some(&format!("{}pt", points(height))));
    let alt = pic.alt_text().unwrap_or_default();
    if alt.trim() != alt || alt.chars().any(char::is_control) {
        return None;
    }
    push(&mut props, "alt", Some(alt));
    if let Some(crop) = pic.crop_percentages() {
        let [left, top, right, bottom] = crop.map(|v| f64::from(v) / 1000.0);
        let crop = format!("{left},{top},{right},{bottom}");
        push(&mut props, "crop", Some(&crop));
    }
    Some((ElementKind::Picture, props))
}

/// A note with one format for its text. Another format is lost.
fn note(file: &Rtf, index: usize, blank: &Package, exact: &mut bool) -> Option<Item> {
    let native = file.package().notes().get(index)?;
    let text = native.content.trim_end_matches('\n');
    *exact &= text == native.content
        && native.story_events.is_empty()
        && native.shapes.is_empty()
        && native.shape_groups.is_empty();
    if text.is_empty()
        || text
            .chars()
            .any(|c| c.is_control() && !matches!(c, '\t' | '\n'))
    {
        return None;
    }
    let mut props = Props::new();
    let mut align = "left";
    // The parser already retained the first character format. Only
    // flattened layout or mixed content needs a separate story view.
    let package = file.package();
    if package.has_flattened_story_paragraphs()
        || package.has_mixed_story_formatting()
        || text.contains('\n')
        || !native.story_events.is_empty()
    {
        match file.plain_note(index, blank) {
            Some(story) => {
                let body = story.body();
                let mut runs = body.runs();
                let first = runs.next();
                *exact &= runs.all(|run| first.is_some_and(|first| run.same_format(first)));
                let first = body.paragraphs().next().map(|p| p.format());
                let layout = first.map(|f| f.alignment());
                if let Some(d) = first.and_then(|f| f.direction()) {
                    let name = if d == litchi_rtf::text::Direction::RightToLeft {
                        "rtl"
                    } else {
                        "ltr"
                    };
                    push(&mut props, "direction", Some(name));
                }
                align = crate::format::rtf::alignment_name(layout.unwrap_or_default());
                *exact &= story.fields().is_empty()
                    && story.tables().is_empty()
                    && story.pictures().is_empty()
                    && story.raw().bookmarks().bookmarks().is_empty()
                    && story.revisions().is_empty()
                    && body.paragraphs().all(|p| {
                        p.format().style().is_none()
                            && Some(p.format().alignment()) == layout
                            && p.format().direction() == first.and_then(|f| f.direction())
                    })
                    && litchi_rtf::edit::BreakKind::in_body(&story).is_empty();
            },
            None => *exact = false,
        }
    }
    push(&mut props, "text", Some(text));
    push(&mut props, "align", Some(align));
    let latin = crate::format::rtf::look(file, &native.formatting, 10).is_some();
    for (index, spec) in crate::format::rtf::NOTE_PROPS.iter().enumerate() {
        if spec.access.add
            && (spec.access.get || index >= 10)
            && !(latin && spec.name == "font")
            && let Some(value) = crate::format::rtf::look(file, &native.formatting, index)
        {
            let value = value.to_string();
            if !spec.name.starts_with("font")
                || litchi_rtf::edit::RunTables::can_append_font(&value)
            {
                push(&mut props, spec.name, Some(&value));
            } else {
                *exact = false;
            }
        }
    }
    let kind = if native.is_footnote {
        ElementKind::Footnote
    } else {
        ElementKind::Endnote
    };
    Some((kind, props))
}
