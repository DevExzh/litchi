//! A full projection is indivisible. When it cannot be published, rebuild
//! the original command list and let trial replay decide which additions fit.
use super::super::{BatchItem, trial};
use super::{Fallback, Node, Out, Result, project};
use crate::transaction::SemanticLimits;

// Both modes share consecutive compatible additions. The first add
// can expand the page, then the remaining run keeps one more pair of
// snapshots. Include the accumulated payload again at each new edit.
// This weight only triggers trials and guides settle's search.
fn history(items: &mut dyn Iterator<Item = &BatchItem<'static>>) -> usize {
    let mut bytes = 4096usize;
    let mut retained = 0usize;
    let mut previous = None;
    let mut first_member = usize::MAX;
    for item in items {
        let run = match item.kind.as_deref() {
            Some(kind @ ("shape" | "connector" | "group")) => Some((kind, item.parent.as_deref())),
            _ => None,
        };
        // Overlapping member ranges start a new depth. The preceding
        // groups must be visible before these positions can resolve.
        if matches!(run, Some(("group", _)))
            && let Some(members) = item
                .props
                .as_ref()
                .and_then(|p| p.get(crate::Key::wire("shapes")))
                .and_then(|v| v.as_text())
        {
            let mut parts = members.split(',');
            let first = parts.next().and_then(|n| n.parse().ok()).unwrap_or(0);
            let last = parts
                .next_back()
                .and_then(|n| n.parse().ok())
                .unwrap_or(first);
            if previous == run && last >= first_member {
                retained = retained.saturating_add(bytes.saturating_mul(4));
            }
            first_member = first;
        }
        if previous.is_some() && previous != run {
            retained = retained.saturating_add(bytes.saturating_mul(2));
        }
        let mut charge = 512;
        if let Some(props) = &item.props {
            charge += 32 * props.len();
            for (_, value) in props.iter() {
                if let Some(text) = value.as_text() {
                    charge = charge.saturating_add(text.len().saturating_mul(2));
                }
            }
        }
        bytes = bytes.saturating_add(charge);
        if run.is_none() || previous != run {
            retained = retained.saturating_add(bytes.saturating_mul(2));
        }
        previous = run;
    }
    retained.saturating_add(bytes.saturating_mul(2))
}

pub(super) fn presentation(out: &mut Out, root: &Node<'_>) -> Result<()> {
    let header = out.items.len();
    let warnings = out.warnings.len();
    let limits = SemanticLimits::default();
    // Reserve the writable document properties appended by metadata.
    let fits = |items: &[BatchItem<'static>]| {
        items.len() + 7 < limits.max_operations() && bound(items) <= limits.max_snapshot_bytes() / 2
    };
    let mut content = super::content::Content::default();
    let mut extend = !super::pictures::exceed_limits(root);
    // Weigh the commands with the sizes of their pictures first. Pictures
    // that have to give way are never loaded.
    for only_sizes in [true, false] {
        content.only_sizes = only_sizes;
        project(out, root, None, &mut content, extend)?;
        if content.retry {
            // An incomplete extra group must not cost a slide its original
            // label or placeholder commands. Keep pictures on the retry.
            out.items.truncate(header);
            out.warnings.truncate(warnings);
            content = super::content::Content::default();
            content.skip_wrappers = true;
            content.only_sizes = only_sizes;
            project(out, root, None, &mut content, true)?;
        }
        if !only_sizes || !content.pictures {
            break;
        }
        out.items.append(&mut content.items);
        out.items.append(&mut content.labels);
        extend = fits(&out.items);
        out.items.truncate(header);
        out.warnings.truncate(warnings);
        let skip_wrappers = content.skip_wrappers;
        content = super::content::Content::default();
        content.skip_wrappers = skip_wrappers;
    }
    if content.extended {
        // Pictures and group members change positional references. Admit
        // the entire projection, including the old tail, or rebuild it
        // without these additions before settling the original commands.
        out.items.append(&mut content.items);
        out.items.append(&mut content.labels);
        if fits(&out.items) {
            return root.file().check_source();
        }
        out.items.truncate(header);
        out.warnings.truncate(warnings);
        content = super::content::Content::default();
        project(out, root, None, &mut content, false)?;
    }
    let large_history = history(&mut out.items.iter()) > limits.max_snapshot_bytes() / 4;
    let near = out.items.len() >= limits.max_operations()
        || out
            .items
            .iter()
            .flat_map(|item| item.props.iter())
            .flat_map(|p| p.iter())
            .filter_map(|(_, v)| v.as_text())
            .map(str::len)
            .sum::<usize>()
            >= 1_000_000;
    // Both batch modes coalesce these drawing runs. A partial initial
    // projection is unusable because removing a drawing shifts references.
    let weigh: trial::Weigh<'_> = &|items, _| history(items);
    if content.inherited
        && (near
            || large_history
            || out.items.len() + content.items.len() > limits.max_operations()
            || bound(&out.items) > limits.max_snapshot_bytes())
    {
        out.items.truncate(header);
        out.warnings.truncate(warnings);
        content = super::content::Content::default();
        content.skip_inherited = true;
        project(out, root, None, &mut content, false)?;
    }
    let count = out.items.len();
    if !near && (!large_history || bound(&out.items) <= limits.max_snapshot_bytes() / 4) {
        content.settle(out, weigh, count, false);
        return root.file().check_source();
    }
    if count <= limits.max_operations() {
        let has_tail = !content.items.is_empty() || !content.labels.is_empty();
        if content.settle(out, weigh, header, true) {
            return root.file().check_source();
        }
        if has_tail {
            // The joint trial may have exhausted its work budget. Give the
            // drawing list exactly the opportunity it had on its own.
            out.items.truncate(header);
            let before = out.warnings.len();
            let mut drawings = super::content::Content::default();
            drawings.skip_inherited = true;
            project(out, root, None, &mut drawings, false)?;
            out.warnings.truncate(before);
            if super::content::Content::default().settle(out, weigh, header, true) {
                return root.file().check_source();
            }
        }
    }
    out.items.truncate(header);
    out.warnings.truncate(warnings);
    let mut fallback = Fallback::default();
    content = super::content::Content::default();
    project(out, root, Some(&mut fallback), &mut content, false)?;
    fallback.settle(out, weigh);
    content.settle(out, weigh, out.items.len(), true);
    root.file().check_source()
}

// The new package is a small fixed template. Charge uncompressed XML, including
// escaping, namespace declarations, style markup and ZIP overhead. Consecutive
// boxes and free connectors, including their direct paint, publish at most
// twice per slide (the first opens an empty page). Comments follow the slide
// settings in a second publication, as do links after inserted runs. Charge
// both pairs at the final package size for those interleaved groups.
// Only the stored packages count towards history. Using their uncompressed
// size also covers inputs whose text or styles compress poorly.
pub(in crate::batch::dump) fn bound(items: &[BatchItem<'static>]) -> usize {
    let mut package = 16_384usize;
    // Replay groups consecutive named slides with their text boxes. Count
    // the whole group at its final size, including both publication stages.
    let mut slides = false;
    // Include the batch buffer itself. Its charge plus the conservative
    // XML sizes also covers all text staged by append_slide.
    let mut staged = 0usize;
    let mut paragraph = None;
    let mut pieces = 1;
    let closing_snapshots = |run| match run {
        Some(("settings" | "run", _)) => 4,
        _ => 2,
    };
    let mut retained = 0usize;
    let mut previous = None;
    for item in items {
        let kind = item.kind.as_deref();
        let mut drawing = matches!(kind, Some("shape" | "connector"));
        let mut plain = kind == Some("shape");
        let box_on_slide = slides
            && plain
            && item
                .props
                .as_ref()
                .is_some_and(crate::format::odp::write::coalesce::slide_box);
        let mut picture = kind == Some("picture");
        let mut size = 0;
        let mut fields = 0;
        let mut simple = false;
        if let Some(props) = &item.props {
            fields = props.len();
            for (key, v) in props.iter() {
                let key = key.as_str();
                picture &= !matches!(key, "flipH" | "flipV" | "crop");
                plain &= matches!(key, "x" | "y" | "width" | "height" | "text" | "name");
                drawing &= matches!(
                    key,
                    "x" | "y"
                        | "width"
                        | "height"
                        | "text"
                        | "name"
                        | "shape"
                        | "rotation"
                        | "line"
                        | "color"
                        | "lineJoin"
                        | "lineDash"
                        | "lineCap"
                        | "lineWidth"
                        | "lineOpacity"
                        | "fill"
                        | "opacity"
                );
                simple |= matches!(
                    key,
                    "layout" | "transition" | "placeholderType" | "title" | "description"
                );
                if let Some(text) = v.as_text() {
                    if kind == Some("picture") && key == "src" {
                        // Only the first use adds a ZIP member and manifest
                        // entry. Charge its base64 length plus both headers.
                        size += super::pictures::data_len(text).unwrap_or(text.len())
                            + 512 * usize::from(text.starts_with("data:"));
                        continue;
                    }
                    // XML tokens and a single annotation's children have
                    // independent limits in addition to the package size.
                    if text.len() >= 1_000_000 || kind == Some("comment") && text.len() >= 65_000 {
                        return usize::MAX;
                    }
                    if kind == Some("run") && key == "text" {
                        if paragraph != item.parent.as_deref() {
                            paragraph = item.parent.as_deref();
                            pieces = 1;
                        }
                        // Each whitespace control can reopen the same anchor.
                        pieces =
                            pieces.max(1 + text.matches('\t').count() + text.matches("  ").count());
                    }
                    size += if key == "text" {
                        text.bytes()
                            .map(|b| match b {
                                b' ' | b'\r' | b'\t' | b'\n' => 24,
                                b'<' | b'>' | b'&' | b'"' => 6,
                                _ => 1,
                            })
                            .sum::<usize>()
                    } else {
                        6 * text.len()
                    };
                }
            }
        }
        // A frame and a paint style, or the larger namespace declarations
        // and text styles of an annotation, run or paragraph.
        size += if plain {
            // The frame tag with four dimensions and a plain text box.
            320
        } else if picture {
            // Frame, image reference, geometry and optional description.
            // A mirror or crop also creates a style and takes the larger charge below.
            512
        } else if drawing {
            768 + 96 * fields.saturating_sub(5)
        } else if kind == Some("slide") {
            256
        } else if simple {
            if fields == 1 { 512 } else { 896 }
        } else if kind == Some("notes") {
            640
        } else if kind == Some("hyperlink") {
            192
        } else {
            2048 + 224 * fields
        };
        if kind == Some("hyperlink") {
            size = size.saturating_mul(pieces);
        }
        slides = box_on_slide
            || kind == Some("slide")
                && fields == 1
                && item
                    .props
                    .as_ref()
                    .is_some_and(|p| p.get(crate::Key::wire("name")).is_some());
        if slides {
            staged = staged.saturating_add(size + size_of::<BatchItem<'_>>());
            if staged > SemanticLimits::default().max_staged_bytes() {
                return usize::MAX;
            }
        } else {
            staged = 0;
        }
        let run = match kind {
            _ if slides => Some(("slides", None)),
            _ if drawing => Some(("drawing", item.parent.as_deref())),
            Some("notes") => Some(("notes", None)),
            Some("run" | "hyperlink") => Some(("run", None)),
            Some("comment") => Some(("settings", None)),
            None if item
                .path
                .as_deref()
                .is_some_and(|p| p.contains("/notes/paragraph[")) =>
            {
                Some(("paragraph", None))
            },
            None if simple
                && !item
                    .path
                    .as_deref()
                    .is_some_and(|p| p.contains("/picture[")) =>
            {
                Some(("settings", None))
            },
            _ => None,
        };
        if previous.is_some() && previous != run {
            retained = retained.saturating_add(closing_snapshots(previous) * package);
        }
        package = package.saturating_add(size);
        if package > litchi_odf_common::package::MAX_CONTENT_REPLACEMENT_BYTES {
            return usize::MAX;
        }
        if run.is_none() || run != previous && closing_snapshots(run) == 2 {
            retained = retained.saturating_add(2 * package);
        }
        previous = run;
    }
    retained.saturating_add(closing_snapshots(previous) * package)
}

#[cfg(test)]
#[test]
fn drawing_runs_and_notes_stay_below_the_replay_bound() {
    use crate::{BatchMode, create, open_bytes};
    let blank = create(litchi_core::FileFormat::Odp).unwrap();
    let frame = r#"<draw:frame svg:x="1cm" svg:y="1cm" svg:width="6cm" svg:height="4cm"><draw:text-box><text:p>Story</text:p></draw:text-box></draw:frame>"#;
    let picture = r#"<draw:frame svg:width="3cm" svg:height="1cm"><draw:image><office:binary-data>R0lGODdhBAADAIEAAO4iEQAAAAAAAAAAACwAAAAABAADAAAICAABCBxIUGBAADs=</office:binary-data></draw:image></draw:frame>"#;
    let labelled = picture
        .replace("</draw:frame>", "<svg:title>Plot</svg:title></draw:frame>")
        .repeat(180);
    for (n, paint, extra) in [
        (700, true, picture),
        (1, false, labelled.as_str()),
        (
            700,
            false,
            r#"<draw:line svg:x1="1cm" svg:y1="1cm" svg:x2="4cm" svg:y2="4cm"><svg:title>Route</svg:title></draw:line>"#,
        ),
        (
            700,
            false,
            r#"<draw:custom-shape svg:x="1cm" svg:y="2cm" svg:width="6cm" svg:height="4cm"><svg:title>Arrow</svg:title><svg:desc>Next</svg:desc><draw:enhanced-geometry/></draw:custom-shape>"#,
        ),
        (
            700,
            false,
            r#"<p:notes><draw:frame p:class="notes"><draw:text-box><text:p>Speak</text:p></draw:text-box></draw:frame></p:notes>"#,
        ),
        (
            700,
            false,
            r#"<office:annotation xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Lee</dc:creator><text:p>Read</text:p></office:annotation>"#,
        ),
        (
            700,
            true,
            r#"<p:notes><draw:frame p:class="notes"><draw:text-box><text:p>Speak</text:p></draw:text-box></draw:frame></p:notes>"#,
        ),
    ] {
        let source = format!(
            r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:p="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:mimetype="application/vnd.oasis.opendocument.presentation" office:version="1.3"><office:body><office:presentation><draw:page draw:name="page1">{}{extra}</draw:page></office:presentation></office:body></office:document>"#,
            frame.repeat(n)
        );
        let source = if paint {
            source.replace("<office:body>", r##"<office:automatic-styles xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"><style:style style:name="gr" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#33bb11"/></style:style></office:automatic-styles><office:body>"##)
                .replace("<office:document ",r#"<office:document xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" "#)
                .replace("<draw:frame svg:",r#"<draw:frame draw:style-name="gr" svg:"#)
        } else {
            source
        };
        let file = open_bytes(source.into_bytes()).unwrap();
        trial::REPLAYS.set(0);
        let dump = file.dump().unwrap();
        let pictures = extra.matches("<draw:image>").count();
        assert_eq!(
            dump.items().len(),
            n + 1 + pictures.max(1) + extra.matches("<svg:title>").count()
        );
        assert_eq!(
            dump.items()
                .iter()
                .filter(|i| i.kind.as_deref() == Some("picture"))
                .count(),
            pictures
        );
        assert_eq!(trial::REPLAYS.get(), 0);
        if paint {
            assert!(
                dump.items()[1]
                    .props
                    .as_ref()
                    .unwrap()
                    .get(crate::Key::wire("fill"))
                    .is_some()
            );
        }
        let upper = bound(dump.items());
        assert!(upper < SemanticLimits::default().max_snapshot_bytes());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = blank.batch(dump.items(), mode).unwrap();
            assert!(upper >= batch.diagnostics().snapshot_bytes());
        }
    }
}

#[cfg(test)]
mod notes;

#[test]
fn hundreds_of_slides_with_list_boxes_do_not_need_a_trial() {
    use crate::{BatchMode, ItemResult, create, format::odp::write::SCENE_WRITES, open_bytes};
    use litchi_core::FileFormat;

    let page = r#"<d:frame svg:x="1cm" svg:y="1cm" svg:width="8cm" svg:height="6cm">
      <d:text-box>
        <t:list>
          <t:list-item><t:p>one</t:p></t:list-item>
          <t:list-item><t:p>two</t:p></t:list-item>
        </t:list>
      </d:text-box>
    </d:frame>"#
        .repeat(6);
    let mut xml=r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:d="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:mimetype="application/vnd.oasis.opendocument.presentation" office:version="1.3">
    <office:body><office:presentation>"#.to_owned();
    for i in 1..=300 {
        xml.push_str(&format!(
            r#"<d:page d:name="page{i}" d:master-page-name="Default">{page}</d:page>"#
        ));
    }
    xml.push_str("</office:presentation></office:body></office:document>");
    let source = open_bytes(xml.into_bytes()).unwrap();
    trial::REPLAYS.set(0);
    let dump = source.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    assert_eq!(dump.items().len(), 2100);
    let blank = create(FileFormat::Odp).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        SCENE_WRITES.set(0);
        let replay = blank.batch(dump.items(), mode).unwrap();
        assert!(SCENE_WRITES.get() <= 4);
        assert!(replay.diagnostics().snapshot_bytes() <= bound(dump.items()));
        assert!(
            replay
                .value()
                .iter()
                .all(|r| matches!(r, ItemResult::Applied(_)))
        );
        assert_eq!(
            replay
                .file()
                .get("/slide[300]/shape[6]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("one\ntwo")
        );
        assert_eq!(
            replay
                .patch()
                .inverse()
                .apply(replay.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            blank.to_bytes().unwrap()
        );
    }
}
