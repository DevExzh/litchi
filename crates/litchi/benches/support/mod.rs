//! Shared workload definitions for the unified-API benchmarks.
//!
//! Every input is generated in-process through the unified API
//! (`create` + one atomic `edit` that adds `n` elements), so the suite runs
//! from a clean checkout without any corpus file and the document size is a
//! parameter. Each [`Spec`] names, for one format, the element a document is
//! grown with, the property `set` used by the edit benchmarks, and a
//! navigation path and selector.

#![allow(
    dead_code,
    reason = "each bench target uses a different subset of the helpers"
)]

use litchi::common::FileFormat;
use litchi::transaction::SemanticLimits;
use litchi::{BatchItem, EditOptions, File, Key, NewNode, Props};

/// How a format's documents grow: one `add` per element under `parent`.
#[derive(Clone, Copy)]
pub enum Grow {
    /// `add(parent, kind)` with `text` set to a generated sentence.
    Text {
        parent: &'static str,
        kind: &'static str,
    },
    /// `add(parent, kind)` with the given fixed properties plus `text`.
    Shape {
        parent: &'static str,
        kind: &'static str,
        props: &'static [(&'static str, &'static str)],
    },
    /// `set(sheet/A{i}, value)`: spreadsheet cells are written, not added.
    Cells { sheet: &'static str },
    /// `add(parent, kind)` with two generated properties: `key0 = "{prefix0}{i}"`
    /// and `key1 = "{prefix1}{i}"`.
    Named {
        parent: &'static str,
        kind: &'static str,
        keys: [(&'static str, &'static str); 2],
    },
}

/// One format's workload.
#[derive(Clone, Copy)]
pub struct Spec {
    pub name: &'static str,
    pub format: FileFormat,
    /// Run before growing, for formats whose `create()` has no container yet
    /// (a slide or a drawing page): `(parent, kind)`.
    pub prelude: Option<(&'static str, &'static str)>,
    pub grow: Grow,
    /// The path of element `i` (1-based) that the `set` benchmarks target.
    pub set_path: fn(usize) -> String,
    /// The property the `set` benchmarks assign to that element.
    pub set_key: &'static str,
    /// A selector the `query` benchmark evaluates over the whole document.
    pub selector: &'static str,
}

fn body_p(i: usize) -> String {
    format!("/body/p[{i}]")
}
fn slide_shape(i: usize) -> String {
    format!("/slide[1]/shape[{i}]")
}
fn page_shape(i: usize) -> String {
    format!("/page[1]/shape[{i}]")
}
fn cell_a(i: usize) -> String {
    format!("/sheet[1]/A{i}")
}
fn series(i: usize) -> String {
    format!("/series[{i}]")
}
fn query(i: usize) -> String {
    format!("/query[{i}]")
}

const TEXT_BODY: Grow = Grow::Text {
    parent: "/body",
    kind: "paragraph",
};
const SLIDE_SHAPE: Grow = Grow::Shape {
    parent: "/slide[1]",
    kind: "shape",
    props: &[],
};

/// Every format the enabled features cover, in a stable order.
#[cfg(any(
    feature = "docx",
    feature = "doc",
    feature = "rtf",
    feature = "odt",
    feature = "oth",
    feature = "odm",
    feature = "pages",
    feature = "xlsx",
    feature = "xlsb",
    feature = "xls",
    feature = "ods",
    feature = "numbers",
    feature = "pptx",
    feature = "ppt",
    feature = "odp",
    feature = "keynote",
    feature = "odg",
    feature = "odc",
    feature = "odb"
))]
pub fn specs() -> Vec<Spec> {
    let text = |name, format| Spec {
        name,
        format,
        prelude: None,
        grow: TEXT_BODY,
        set_path: body_p,
        set_key: "text",
        selector: "paragraph",
    };
    let slides = |name, format| Spec {
        name,
        format,
        prelude: Some(("/", "slide")),
        grow: SLIDE_SHAPE,
        set_path: slide_shape,
        set_key: "text",
        selector: "shape",
    };
    let cells = |name, format| Spec {
        name,
        format,
        prelude: None,
        grow: Grow::Cells { sheet: "/sheet[1]" },
        set_path: cell_a,
        set_key: "value",
        selector: "cell",
    };
    let mut specs = Vec::new();
    #[cfg(feature = "docx")]
    specs.push(text("docx", FileFormat::Docx));
    #[cfg(feature = "doc")]
    specs.push(text("doc", FileFormat::Doc));
    #[cfg(feature = "rtf")]
    specs.push(text("rtf", FileFormat::Rtf));
    #[cfg(feature = "odt")]
    specs.push(text("odt", FileFormat::Odt));
    #[cfg(feature = "oth")]
    specs.push(text("oth", FileFormat::Oth));
    #[cfg(feature = "odm")]
    specs.push(text("odm", FileFormat::Odm));
    #[cfg(feature = "pages")]
    specs.push(text("pages", FileFormat::Pages));
    #[cfg(feature = "xlsx")]
    specs.push(cells("xlsx", FileFormat::Xlsx));
    #[cfg(feature = "xlsb")]
    specs.push(cells("xlsb", FileFormat::Xlsb));
    #[cfg(feature = "xls")]
    specs.push(cells("xls", FileFormat::Xls));
    #[cfg(feature = "ods")]
    specs.push(cells("ods", FileFormat::Ods));
    #[cfg(feature = "numbers")]
    specs.push(cells("numbers", FileFormat::Numbers));
    #[cfg(feature = "pptx")]
    specs.push(slides("pptx", FileFormat::Pptx));
    #[cfg(feature = "ppt")]
    specs.push(slides("ppt", FileFormat::Ppt));
    #[cfg(feature = "odp")]
    specs.push(slides("odp", FileFormat::Odp));
    #[cfg(feature = "keynote")]
    specs.push(slides("keynote", FileFormat::Keynote));
    #[cfg(feature = "odg")]
    specs.push(Spec {
        name: "odg",
        format: FileFormat::Odg,
        prelude: Some(("/", "page")),
        grow: Grow::Shape {
            parent: "/page[1]",
            kind: "shape",
            props: &[
                ("x", "1cm"),
                ("y", "1cm"),
                ("width", "4cm"),
                ("height", "1cm"),
            ],
        },
        set_path: page_shape,
        set_key: "text",
        selector: "shape",
    });
    #[cfg(feature = "odc")]
    specs.push(Spec {
        name: "odc",
        format: FileFormat::Odc,
        prelude: None,
        grow: Grow::Named {
            parent: "/",
            kind: "series",
            keys: [("values", "local-table.B2:B"), ("label", "local-table.A")],
        },
        set_path: series,
        set_key: "label",
        selector: "series",
    });
    #[cfg(feature = "odb")]
    specs.push(Spec {
        name: "odb",
        format: FileFormat::Odb,
        prelude: None,
        grow: Grow::Named {
            parent: "/",
            kind: "query",
            keys: [("name", "q"), ("command", "SELECT ")],
        },
        set_path: query,
        set_key: "command",
        selector: "query",
    });
    let _ = (&text, &slides, &cells);
    specs
}

#[cfg(not(any(
    feature = "docx",
    feature = "doc",
    feature = "rtf",
    feature = "odt",
    feature = "oth",
    feature = "odm",
    feature = "pages",
    feature = "xlsx",
    feature = "xlsb",
    feature = "xls",
    feature = "ods",
    feature = "numbers",
    feature = "pptx",
    feature = "ppt",
    feature = "odp",
    feature = "keynote",
    feature = "odg",
    feature = "odc",
    feature = "odb"
)))]
pub fn specs() -> Vec<Spec> {
    Vec::new()
}

/// The spec named `name`, if its feature is enabled.
pub fn spec(name: &str) -> Option<Spec> {
    specs().into_iter().find(|spec| spec.name == name)
}

/// The value written to element `i` by the generators and the `set` benchmarks.
pub fn value(spec: &Spec, i: usize, generation: usize) -> String {
    match spec.set_key {
        "value" => format!("{}", i * 7 + generation),
        "label" => format!("local-table.A{}", (i + generation) % 50 + 1),
        "command" => format!("SELECT {} FROM t", i + generation),
        _ => format!("Paragraph {i} edit {generation} with some ordinary words."),
    }
}

/// The `add` of element `i` under the spec's growth rule, as a node.
fn node(spec: &Spec, i: usize) -> Option<(&'static str, NewNode<'static>)> {
    match spec.grow {
        Grow::Text { parent, kind } => Some((
            parent,
            NewNode::wire(kind).prop(
                Key::wire("text"),
                format!("Paragraph {i} holds a few ordinary words of body text."),
            ),
        )),
        Grow::Shape {
            parent,
            kind,
            props,
        } => {
            let mut node = NewNode::wire(kind);
            for (key, value) in props {
                node = node.prop(Key::wire(*key), (*value).to_owned());
            }
            Some((
                parent,
                node.prop(Key::wire("text"), format!("Shape {i} text")),
            ))
        },
        Grow::Named { parent, kind, keys } => Some((
            parent,
            NewNode::wire(kind)
                .prop(
                    Key::wire(keys[0].0),
                    format!(
                        "{}{}",
                        keys[0].1,
                        if kind.eq_ignore_ascii_case("query") {
                            i
                        } else {
                            i % 50 + 2
                        }
                    ),
                )
                .prop(Key::wire(keys[1].0), format!("{}{}", keys[1].1, i)),
        )),
        Grow::Cells { .. } => None,
    }
}

/// An empty document of the spec's format with its prelude container.
pub fn empty(spec: &Spec) -> File {
    let file = litchi::create(spec.format).expect("create");
    match spec.prelude {
        Some((parent, kind)) => file.add(parent, NewNode::wire(kind)).expect("prelude").file,
        None => file,
    }
}

/// Add elements `from..from + count` (1-based) to `file` in one atomic edit.
pub fn grow(spec: &Spec, file: &File, from: usize, count: usize) -> File {
    try_grow(spec, file, from, count)
        .unwrap_or_else(|error| panic!("{}: grow by {count}: {error}", spec.name))
}

/// Generous transaction limits for building inputs: the default operation
/// and snapshot ceilings bound a single caller batch, not input generation.
pub fn unbounded() -> EditOptions {
    let maximum = isize::MAX as usize;
    let limits = SemanticLimits::builder()
        .max_operations(maximum)
        .and_then(|builder| builder.max_snapshot_bytes(maximum))
        .and_then(|builder| builder.max_staged_bytes(maximum))
        .and_then(|builder| builder.max_expanded_targets(maximum))
        .and_then(|builder| builder.build())
        .expect("limits");
    EditOptions::new().semantic_limits(limits)
}

/// [`grow`], returning the failure.
pub fn try_grow(spec: &Spec, file: &File, from: usize, count: usize) -> litchi::Result<File> {
    file.edit_with_options(unbounded(), |tx| {
        for i in from..from + count {
            match node(spec, i) {
                Some((parent, node)) => {
                    tx.add(parent, node)?;
                },
                None => {
                    tx.set(
                        (spec.set_path)(i).as_str(),
                        Props::from_wire([(spec.set_key, value(spec, i, 0))]),
                    )?;
                },
            }
        }
        Ok(())
    })
    .map(litchi::transaction::Commit::into_file)
}

/// A document of `n` elements, serialized and reopened, so the benchmarks
/// start from a source-backed handle as a caller's `open` would give them.
pub fn document(spec: &Spec, n: usize) -> Vec<u8> {
    let file = grow(spec, &empty(spec), 1, n);
    file.to_bytes()
        .unwrap_or_else(|error| panic!("{}: serialize: {error}", spec.name))
}

/// `count` property-set batch items over elements spread through `1..=n`.
pub fn set_items(
    spec: &Spec,
    n: usize,
    count: usize,
    generation: usize,
) -> Vec<BatchItem<'static>> {
    (0..count)
        .map(|k| {
            let i = k % n + 1;
            let mut item = BatchItem::new("set");
            item.path = Some((spec.set_path)(i).into());
            item.props = Some(Props::from_wire([(
                spec.set_key,
                value(spec, i, generation + k / n),
            )]));
            item
        })
        .collect()
}

/// `count` structural `add` batch items (spreadsheets: new cells below the
/// existing ones, which grow the sheet the same way).
pub fn add_items(spec: &Spec, n: usize, count: usize) -> Vec<BatchItem<'static>> {
    (0..count)
        .map(|k| {
            let i = n + k + 1;
            match node(spec, i) {
                Some((parent, node)) => {
                    let mut item = BatchItem::new("add");
                    item.parent = Some(parent.into());
                    item.kind = Some(node.kind_name().to_owned().into());
                    item.props = Some(node.props().clone());
                    item
                },
                None => {
                    let mut item = BatchItem::new("set");
                    item.path = Some((spec.set_path)(i).into());
                    item.props = Some(Props::from_wire([(spec.set_key, value(spec, i, 0))]));
                    item
                },
            }
        })
        .collect()
}
