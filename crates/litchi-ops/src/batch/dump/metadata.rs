//! One optional property edit at the end of a replay. Keeping
//! it last avoids retaining property parts in earlier workbook snapshots.
use super::{Command, ElementKind, Error, File, FileFormat, Node, Out, PropValue, trial};
use crate::{Code, Key, node::Value, transaction::SemanticLimits};

fn skipped(out: &mut Out, props: &crate::Props<'_>) {
    #[cfg(feature = "doc")]
    if out.format == FileFormat::Doc
        && out
            .items
            .iter()
            .any(|i| i.kind.as_deref() == Some("picture"))
    {
        out.doc_marks.tables.plan = super::doc::pictures::Plan::Retry;
    }
    let mut message = String::from("dump skipped document properties to keep the batch replayable");
    for (i, (name, _)) in props.iter().enumerate() {
        message.push_str(if i == 0 { " (" } else { ", " });
        message.push_str(name.as_str());
    }
    message.push(')');
    out.warnings.push(
        Error::new(Code::UnsupportedProperty, message)
            .with_property_wire("metadata")
            .with_format(out.format),
    );
}

pub(super) fn emit(out: &mut Out, file: &File, _bytes: usize) {
    let format = out.format;
    if matches!(format, FileFormat::Odt | FileFormat::Rtf) {
        return;
    }
    let warn = |out: &mut Out, message| {
        out.warnings.push(
            Error::new(Code::UnsupportedProperty, message)
                .with_property_wire("metadata")
                .with_format(format),
        )
    };
    let Ok(Some(node)) = crate::node::MetadataNode::find(file, None) else {
        warn(out, "dump skipped unreadable document properties");
        return;
    };
    let Node::Metadata(fields) = &node else {
        return;
    };
    if let Some(key) = fields.custom.unsupported.first() {
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                "dump skipped custom properties with unsupported native types",
            )
            .with_property_wire(key.as_str())
            .with_format(format),
        );
    }
    let Ok(mut props) = out.props(&node, ElementKind::Metadata, Command::Set, &[]) else {
        warn(out, "dump skipped unreadable document properties");
        return;
    };
    // Keep personal and producer fields outside the additional replay command.
    // DOC and XLS already stage the other descriptive fields on the root.
    props.retain(&mut |key, value| {
        if matches!(key, "language" | "contentStatus") {
            return true;
        }
        if matches!(format, FileFormat::Doc | FileFormat::Xls) {
            return false;
        }
        match key {
            "title" | "subject" | "author" | "keywords" | "category" | "description" => true,
            "company" => {
                !(matches!(
                    format,
                    FileFormat::Docx | FileFormat::Xlsb | FileFormat::Pptx
                ) && value.as_text() == Some(""))
            },
            "manager" => !(format == FileFormat::Pptx && value.as_text() == Some("")),
            _ => false,
        }
    });
    for (name, value) in fields.custom_properties() {
        let value = match value {
            Value::Bool(v) => PropValue::Bool(*v),
            Value::Int(v) => PropValue::Int(*v),
            Value::Number(v) => PropValue::Number(*v),
            Value::Text(v) => PropValue::Text(v.clone()),
            _ => continue,
        };
        props.push(Key::wire(name.clone()), value);
    }
    if props.is_empty() {
        return;
    }
    let limits = SemanticLimits::default();
    let mut size = 0usize;
    for (key, value) in props.iter() {
        let bytes = match value {
            PropValue::Text(s) => s.len(),
            PropValue::List(items) => items.iter().map(|s| s.len() + 4).sum(),
            _ => 32,
        };
        size = size.saturating_add(key.as_str().len() + bytes + 128);
    }
    if size > 1024 * 1024 || out.items.len().saturating_add(props.len()) >= limits.max_operations()
    {
        skipped(out, &props);
        return;
    }
    let before = out.items.len();
    // An XLSX package edit invalidates cached formula results. Verified
    // array formulas must remain the last edits that populate their ranges.
    let mut position = before;
    if format == FileFormat::Docx
        && out
            .items
            .last()
            .is_some_and(|item| item.kind.as_deref() == Some("wordStories"))
    {
        // The import closes the Word story sequence and may carry media.
        position -= 1;
    } else if format == FileFormat::Xlsx {
        while position > 0
            && out.items[position - 1]
                .props
                .as_ref()
                .is_some_and(|p| p.get(Key::wire("arrayformula")).is_some())
        {
            position -= 1;
        }
    }
    // Account for both property images, any new relationships and content
    // types, escaped XML, and the command itself before adding the edit.
    let reserve = size
        .saturating_mul(32)
        .saturating_add(256 * 1024)
        .saturating_mul(1 + before - position);
    let near = match format {
        #[cfg(feature = "doc")]
        FileFormat::Doc => {
            super::doc::limits::retained(&mut out.items.iter()).saturating_add(reserve)
                > limits.max_snapshot_bytes() / 2
        },
        #[cfg(feature = "xls")]
        FileFormat::Xls => {
            let (history, book) = super::replay_cost::estimate(&out.items, 0, false);
            history
                .saturating_add(book.saturating_mul(2))
                .saturating_add(reserve)
                > limits.max_snapshot_bytes() / 2
        },
        #[cfg(feature = "ppt")]
        FileFormat::Ppt => {
            _bytes.saturating_mul(2).saturating_add(reserve) > limits.max_snapshot_bytes()
        },
        #[cfg(feature = "xlsb")]
        FileFormat::Xlsb => xlsb_near(&out.items, reserve, limits.max_snapshot_bytes()),

        #[cfg(feature = "docx")]
        FileFormat::Docx => {
            super::docx::metadata_near(&out.items[..position], reserve, before - position, _bytes)
        },
        #[cfg(feature = "xlsx")]
        FileFormat::Xlsx => super::xlsx::metadata_near(&out.items, reserve),
        #[cfg(feature = "pptx")]
        FileFormat::Pptx => super::presentation::metadata_near(&out.items, reserve),
        #[cfg(feature = "ods")]
        FileFormat::Ods => {
            super::ods::history(&mut out.items.iter()).saturating_add(reserve)
                > limits.max_snapshot_bytes() / 2
        },
        #[cfg(feature = "odp")]
        FileFormat::Odp => {
            super::odp::replay::bound(&out.items).saturating_add(reserve)
                > limits.max_snapshot_bytes() / 2
        },
        _ => return,
    };
    #[cfg(feature = "docx")]
    if near && out.docx_prefix_full == Some(crate::BatchMode::Atomic) {
        skipped(out, &props);
        return;
    }
    out.set("/metadata", props);
    out.items[position..].rotate_right(1);
    if near || size > 64 * 1024 {
        // Only one item is optional. A failure drops it as a whole.

        let mut ranks = vec![0; out.items.len()];
        ranks[position] = 1;
        let mut omitted = None;
        let weigh: trial::Weigh<'_> = &|_, _| limits.max_snapshot_bytes();
        let mut omit = |_: &mut Vec<_>, _, item: super::BatchItem<'static>| omitted = item.props;
        #[cfg(not(feature = "docx"))]
        trial::settle(format, &mut out.items, &mut ranks, true, weigh, &mut omit);
        #[cfg(feature = "docx")]
        if let Err(mode) = trial::settle_checked(
            format,
            &mut out.items,
            &mut ranks,
            true,
            false,
            weigh,
            &mut omit,
        ) && format == FileFormat::Docx
        {
            out.docx_prefix_full = Some(mode);
        }
        if let Some(props) = omitted {
            skipped(out, &props);
        }
    }
}

#[cfg(feature = "xlsb")]
fn xlsb_near(items: &[super::BatchItem<'_>], reserve: usize, limit: usize) -> bool {
    // The metadata patch retains changed property parts. For the preceding
    // workbook, charge a pair of images at each non-cell edit. A group of
    // ordinary cell writes shares its package images and retains the deltas.
    let mut book = 32768usize;
    let mut history = reserve;
    let mut group = false;
    for item in items {
        let path = item.path.as_deref().unwrap_or_default();
        let cell = path
            .rsplit_once('/')
            .is_some_and(|(_, at)| litchi_core::selector::CellRef::parse(at).is_some());
        let mut bytes = if cell { 256usize } else { 8192 };
        if let Some(props) = &item.props {
            for (key, value) in props.iter() {
                bytes = bytes.saturating_add(
                    128 + key.as_str().len()
                        + value.as_text().map_or(0, str::len).saturating_mul(8),
                );
            }
        }
        book = book.saturating_add(bytes);
        history = history.saturating_add(bytes.saturating_mul(8));
        if !cell || !group {
            history = history.saturating_add(book.saturating_mul(4));
        }
        group = cell;
    }
    history.saturating_add(book.saturating_mul(4)) > limit / 2
}

#[cfg(all(test, feature = "docx", feature = "xlsx"))]
#[test]
fn ordinary_content_needs_no_metadata_trial() {
    use super::super::BatchItem;
    use crate::{Props, create};
    for (format, count) in [(FileFormat::Docx, 700), (FileFormat::Xlsx, 1600)] {
        let file = create(format)
            .unwrap()
            .set(
                "/metadata",
                Props::new().with(Key::wire("title"), "Example"),
            )
            .unwrap();
        let mut out = Out::new(format);
        out.items.push(super::meta());
        for row in 1..=count {
            let item = if format == FileFormat::Docx {
                let mut item = BatchItem::new("add");
                item.parent = Some("/body".into());
                item.kind = Some("paragraph".into());
                item.props = Some(Props::new().with(Key::wire("text"), "test"));
                item
            } else {
                let mut item = BatchItem::new("set");
                item.path = Some(format!("/sheet[1]/A{row}").into());
                item.props = Some(
                    Props::new()
                        .with(Key::wire("value"), "test")
                        .with(Key::wire("font.bold"), true),
                );
                item
            };
            out.items.push(item);
        }
        trial::REPLAYS.set(0);
        emit(&mut out, &file, 0);
        assert_eq!(out.items.last().unwrap().path.as_deref(), Some("/metadata"));
        assert_eq!(trial::REPLAYS.get(), 0, "{format:?}");
    }
}
