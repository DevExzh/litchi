//! Output: node views, batch results and errors, as text or JSON.
//!
//! JSON shapes:
//!
//! - `get`: the `litchi-ops` node view, serialized by
//!   `litchi_ops::node::View::serialize_into` (OfficeCLI's `DocumentNode`).
//! - `query`: OfficeCLI's `NodesResult`, `{"matches": N, "results": [view,
//!   ...]}`, each result the node view above.
//! - `view --json`: `litchi_ops::File::view_json`.
//! - `capabilities --json`: `litchi_ops::capabilities::Capabilities`.
//! - writes (`set`, `add`, `remove`, `move`, `swap`, `batch`): OfficeCLI's
//!   batch rendering, `{"results": [...], "summary": {...}}`, built by
//!   [`Report`] from the public accessors of `litchi_ops::BatchCommit`.
//! - errors, on stderr: OfficeCLI's `ErrorResult`, `{"error": message,
//!   "code": code, "suggestion": ...}`, plus `item` and `property` when the
//!   error names them.

mod pending;

use std::borrow::Cow;
use std::io::Write;
use std::sync::atomic::{AtomicBool, Ordering};

use std::cell::RefCell;

use litchi_core::FileFormat;
use litchi_ops::batch::{Applied, BatchItem, ItemResult, ReadOutput};
use litchi_ops::error::Remedy;
use litchi_ops::node::{Node, SerializeError, View, ViewOptions};
use litchi_ops::{Code, Error, Result};
use serde::Serialize;
use serde::ser::{Error as _, SerializeMap as _, SerializeSeq as _, Serializer};
use serde_json::ser::PrettyFormatter;

/// Set when stdout's reader went away (`litchi get ... | head`). Such a
/// run ends quietly, as Unix filters do, instead of reporting `io_error`.
static BROKEN_PIPE: AtomicBool = AtomicBool::new(false);

/// Whether a write to stdout failed because its reader closed the pipe.
pub(crate) fn broken_pipe() -> bool {
    BROKEN_PIPE.load(Ordering::Relaxed)
}

/// The error a failed write to stdout reports.
pub(crate) fn io(error: &std::io::Error) -> Error {
    if error.kind() == std::io::ErrorKind::BrokenPipe {
        BROKEN_PIPE.store(true, Ordering::Relaxed);
    }
    Error::new(Code::IoError, format!("writing the output failed: {error}"))
}

fn json_error(error: &serde_json::Error) -> Error {
    if let Some(kind) = error.io_error_kind() {
        return io(&std::io::Error::from(kind));
    }
    Error::new(
        Code::InternalError,
        format!("serializing the output failed: {error}"),
    )
}

/// Writes `value` as indented JSON and a newline, as OfficeCLI does.
pub(crate) fn json(out: &mut impl Write, value: &impl Serialize) -> Result<()> {
    serde_json::to_writer_pretty(&mut *out, value).map_err(|error| json_error(&error))?;
    writeln!(out).map_err(|error| io(&error))
}

/// Publish a document view only after serialization succeeds.
pub(crate) fn document_json(out: &mut dyn Write, view: &litchi_ops::view::Json<'_>) -> Result<()> {
    let mut buffer = pending::start();
    view.write_pretty(&mut buffer).map_err(|error| io(&error))?;
    pending::publish(buffer, out)
}

/// Keep a view failure (`output_too_large`, a leaf read error) typed.
pub(crate) fn view_json(out: &mut dyn Write, view: &View<'_, '_>) -> Result<()> {
    let mut buffer = pending::start();
    let mut serializer =
        serde_json::Serializer::with_formatter(&mut buffer, PrettyFormatter::new());
    view.serialize_into(&mut serializer)
        .map_err(|error| match error {
            SerializeError::View(error) => error,
            SerializeError::Serializer(error) => json_error(&error),
            // `SerializeError` is non-exhaustive.
            _ => Error::new(Code::InternalError, "serializing the node view failed"),
        })?;
    pending::publish(buffer, out)
}

/// Writes the views of `nodes` as OfficeCLI's `NodesResult`,
/// `{"matches": N, "results": [view, ...]}`, streaming each view and keeping
/// the first view failure typed.
pub(crate) fn nodes_json(
    out: &mut dyn Write,
    nodes: &[Node<'_>],
    options: ViewOptions,
) -> Result<()> {
    let failure = RefCell::new(None);
    let result = Nodes {
        nodes,
        options,
        failure: &failure,
    };
    let mut buffer = pending::start();
    let written = serde_json::to_writer_pretty(&mut buffer, &result);
    if let Some(error) = failure.into_inner() {
        return Err(error);
    }
    written.map_err(|error| json_error(&error))?;
    pending::publish(buffer, out)
}

struct Nodes<'a, 'f> {
    nodes: &'a [Node<'f>],
    options: ViewOptions,
    failure: &'a RefCell<Option<Error>>,
}

impl Serialize for Nodes<'_, '_> {
    fn serialize<S: Serializer>(&self, serializer: S) -> std::result::Result<S::Ok, S::Error> {
        let mut map = serializer.serialize_map(Some(2))?;
        map.serialize_entry("matches", &self.nodes.len())?;
        map.serialize_entry(
            "results",
            &Views {
                nodes: self.nodes,
                options: self.options,
                failure: self.failure,
            },
        )?;
        map.end()
    }
}

struct Views<'a, 'f> {
    nodes: &'a [Node<'f>],
    options: ViewOptions,
    failure: &'a RefCell<Option<Error>>,
}

impl Serialize for Views<'_, '_> {
    fn serialize<S: Serializer>(&self, serializer: S) -> std::result::Result<S::Ok, S::Error> {
        let mut seq = serializer.serialize_seq(Some(self.nodes.len()))?;
        let formats = litchi_ops::node::RtfTableFormats::new(self.nodes, self.options);
        for node in self.nodes {
            seq.serialize_element(&OneView {
                formats: formats.as_ref(),
                view: node.view_with(self.options),
                failure: self.failure,
            })?;
        }
        seq.end()
    }
}

struct OneView<'a, 'n, 'f> {
    formats: Option<&'a litchi_ops::node::RtfTableFormats<'f>>,
    view: View<'n, 'f>,
    failure: &'a RefCell<Option<Error>>,
}

impl Serialize for OneView<'_, '_, '_> {
    fn serialize<S: Serializer>(&self, serializer: S) -> std::result::Result<S::Ok, S::Error> {
        match self.formats {
            Some(formats) => formats.write(&self.view, serializer),
            None => self.view.serialize_into(serializer),
        }
        .map_err(|error| match error {
            SerializeError::View(error) => {
                let custom = S::Error::custom(&error);
                *self.failure.borrow_mut() = Some(error);
                custom
            },
            SerializeError::Serializer(error) => error,
            _ => S::Error::custom("serializing the node view failed"),
        })
    }
}

/// Writes a node view as an indented outline: the node's path, type and
/// text, its `format` entries, then its children.
pub(crate) fn node_text(out: &mut impl Write, view: &View<'_, '_>, indent: usize) -> Result<()> {
    let mut line = format!("{:indent$}{} ({})", "", view.path(), view.kind());
    if let Some(text) = view.text()? {
        line.push_str(&format!(" {:?}", text.as_ref()));
    } else if let Some(preview) = view.preview()? {
        line.push_str(&format!(" {:?}", preview.to_string()));
    }
    if let Some(style) = view.style()? {
        line.push_str(&format!(" [style={style}]"));
    }
    let listed = view.options().depth > 0;
    if !listed {
        if let Some(count) = view.child_count()?.filter(|&count| count > 0) {
            line.push_str(&format!(" ({count} children)"));
        }
    }
    writeln!(out, "{line}").map_err(|error| io(&error))?;
    for prop in view.format()? {
        writeln!(
            out,
            "{:width$}{}={prop}",
            "",
            prop.key(),
            width = indent + 2
        )
        .map_err(|error| io(&error))?;
    }
    if let Node::Metadata(node) = view.node() {
        for (key, value) in node.custom_properties() {
            writeln!(out, "{:width$}{key}={value}", "", width = indent + 2).map_err(|e| io(&e))?;
        }
    }
    if listed {
        let options = view.child_options();
        for child in view.children() {
            node_text(out, &child?.view_with(options), indent + 2)?;
        }
    }
    Ok(())
}

/// Writes an error on stderr: text or OfficeCLI's `ErrorResult` JSON. A
/// `--unsupported warn` command that failed after skipping properties
/// prints each skipped property as a `warning[...]` first (JSON: the
/// error's `warnings`), so the failure is never shown without its cause.
pub(crate) fn error(error: &Error, json: bool) {
    if json {
        let mut stderr = std::io::stderr().lock();
        let value = ErrorJson::of(error);
        let _ = serde_json::to_writer_pretty(&mut stderr, &value);
        let _ = writeln!(stderr);
        return;
    }
    warnings(error.warnings());
    let mut stderr = std::io::stderr().lock();
    let _ = writeln!(stderr, "error[{}]: {}", error.code(), error.message());
    if let Some(item) = error.item() {
        let _ = writeln!(stderr, "  item: {item}");
    }
    if let Some(property) = error.property_wire() {
        let _ = writeln!(stderr, "  property: {property}");
    }
    if let Some(suggestion) = suggestion(error) {
        let _ = writeln!(stderr, "  suggestion: {suggestion}");
    }
}

/// The error's suggestion in the command line's terms: a read-only
/// document's conversion is `litchi convert`, where the library names its
/// Rust methods.
fn suggestion(error: &Error) -> Option<Cow<'_, str>> {
    if error
        .suggestion()
        .is_some_and(|text| text.contains("Locked::unlock"))
    {
        return Some(Cow::Borrowed(
            "use --password-env NAME to read the password from the environment",
        ));
    }
    match error.remedy() {
        Some(Remedy::Convert(FileFormat::Xlsx)) if error.format() == Some(FileFormat::Xls) => {
            Some(Cow::Borrowed(
                "use `litchi convert INPUT OUTPUT.xls --upgrade-biff8` for a new BIFF8 copy or `litchi convert INPUT OUTPUT.xlsx` for XLSX",
            ))
        },
        Some(Remedy::Convert(target)) => {
            let name = format!("{target:?}");
            Some(Cow::Owned(format!(
                "convert it with `litchi convert INPUT OUTPUT.{}` and edit the {} copy",
                name.to_ascii_lowercase(),
                name.to_ascii_uppercase(),
            )))
        },
        Some(Remedy::RaiseLimit) => match limit_flag(error) {
            Some(flag) => Some(Cow::Owned(format!("raise {flag}"))),
            None => error.suggestion().map(Cow::Borrowed),
        },
        _ => error.suggestion().map(Cow::Borrowed),
    }
}

/// The global option that raises the bound a [`Remedy::RaiseLimit`] error
/// names, with the condition for raising it, when the command line has one.
fn limit_flag(error: &Error) -> Option<&'static str> {
    use litchi_ops::ExternalLinkLimitKind;
    use litchi_ops::error::LimitOption;
    match error.limit_option()? {
        LimitOption::XlsExternalLink(ExternalLinkLimitKind::ExternalSheets) => {
            Some("--xls-max-external-sheets if the input is trusted")
        },
        LimitOption::XlsExternalLink(ExternalLinkLimitKind::CachedCells) => {
            Some("--xls-max-cached-cells if the input is trusted")
        },
        LimitOption::XlsxXmlAttributes => {
            Some("--xml-attribute-limit if the output size is acceptable")
        },
        _ => None,
    }
}

/// Writes each property a `--unsupported warn` command skipped on stderr:
/// `warning[<code>]: <message>` and its `item`, `property` and `suggestion`
/// lines, the shape of an error.
pub(crate) fn warnings(warnings: &[Error]) {
    if warnings.is_empty() {
        return;
    }
    let mut stderr = std::io::stderr().lock();
    for warning in warnings {
        let _ = writeln!(stderr, "warning[{}]: {}", warning.code(), warning.message());
        if let Some(item) = warning.item() {
            let _ = writeln!(stderr, "  item: {item}");
        }
        if let Some(property) = warning.property_wire() {
            let _ = writeln!(stderr, "  property: {property}");
        }
        if let Some(suggestion) = suggestion(warning) {
            let _ = writeln!(stderr, "  suggestion: {suggestion}");
        }
    }
}

/// OfficeCLI's `ErrorResult`, plus the item and property Litchi reports.
#[derive(Serialize)]
pub(crate) struct ErrorJson<'a> {
    error: &'a str,
    code: &'static str,
    #[serde(skip_serializing_if = "Option::is_none")]
    suggestion: Option<Cow<'a, str>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    item: Option<usize>,
    #[serde(skip_serializing_if = "Option::is_none")]
    property: Option<&'a str>,
    /// The properties a `--unsupported warn` command skipped before it
    /// failed (`litchi_ops::Error::warnings`).
    #[serde(skip_serializing_if = "Vec::is_empty")]
    warnings: Vec<ErrorJson<'a>>,
}

impl<'a> ErrorJson<'a> {
    pub(crate) fn of(error: &'a Error) -> Self {
        Self {
            error: error.message(),
            code: error.code().as_str(),
            suggestion: suggestion(error),
            item: error.item(),
            property: error.property_wire(),
            warnings: error.warnings().iter().map(ErrorJson::of).collect(),
        }
    }
}

/// One item of a write's result, OfficeCLI's `BatchResult` shape.
#[derive(Serialize)]
pub(crate) struct ItemJson<'a> {
    index: usize,
    success: bool,
    /// Whether the item changed the document (successes only).
    #[serde(skip_serializing_if = "Option::is_none")]
    changed: Option<bool>,
    /// The standalone JSON value returned by a read.
    #[serde(skip_serializing_if = "Option::is_none")]
    output: Option<&'a ReadOutput>,
    /// The canonical path `add` created.
    #[serde(skip_serializing_if = "Option::is_none")]
    path: Option<String>,
    /// The match count of a `set` with `find` (OfficeCLI's `matched`).
    #[serde(skip_serializing_if = "Option::is_none")]
    matched: Option<usize>,
    #[serde(skip_serializing_if = "Option::is_none")]
    error: Option<&'a str>,
    #[serde(skip_serializing_if = "Option::is_none")]
    code: Option<&'static str>,
    #[serde(skip_serializing_if = "Option::is_none")]
    suggestion: Option<Cow<'a, str>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    property: Option<&'a str>,
    /// The failed input item, echoed so a caller can inspect and retry it.
    #[serde(skip_serializing_if = "Option::is_none")]
    item: Option<&'a BatchItem<'a>>,
    #[serde(skip)]
    review: Option<Review>,
    /// Item warnings, including skipped properties and stale previews.
    #[serde(skip_serializing_if = "Vec::is_empty")]
    warnings: Vec<ErrorJson<'a>>,
}

impl<'a> ItemJson<'a> {
    /// Whether the item succeeded.
    pub(crate) const fn success(&self) -> bool {
        self.success
    }

    /// A successful item.
    pub(crate) fn applied(
        index: usize,
        applied: &'a Applied,
        review: Option<&'static str>,
    ) -> Self {
        Self {
            index,
            success: true,
            changed: Some(applied.changed),
            output: None,
            path: applied.path.as_ref().map(ToString::to_string),
            matched: applied.matched(),
            error: None,
            code: None,
            suggestion: None,
            property: None,
            item: None,
            review: review.and_then(|verb| {
                let mut warnings = applied.warnings.iter();
                let warning = warnings.find(|w| {
                    matches!(w.format(), Some(FileFormat::Docx | FileFormat::Rtf))
                        && w.property_wire().is_some_and(action)
                })?;
                Some(Review {
                    verb,
                    // RTF sums up all places in one warning.
                    by_location: warning.format() == Some(FileFormat::Docx),
                })
            }),
            warnings: applied.warnings.iter().map(ErrorJson::of).collect(),
        }
    }

    /// A failed item; `item` is its input when known.
    pub(crate) fn failed(index: usize, error: &'a Error, item: Option<&'a BatchItem<'a>>) -> Self {
        Self {
            index,
            success: false,
            changed: None,
            output: None,
            path: None,
            matched: None,
            error: Some(error.message()),
            code: Some(error.code().as_str()),
            suggestion: suggestion(error),
            property: error.property_wire(),
            item,
            review: None,
            warnings: error.warnings().iter().map(ErrorJson::of).collect(),
        }
    }

    /// The item's outcome in a batch.
    pub(crate) fn of(
        index: usize,
        result: &'a ItemResult,
        item: Option<&'a BatchItem<'a>>,
    ) -> Self {
        match result {
            ItemResult::Applied(applied) => {
                Self::applied(index, applied, item.and_then(review_action))
            },
            ItemResult::Read(read) => Self {
                index,
                success: true,
                changed: Some(false),
                output: Some(read),
                path: None,
                matched: None,
                error: None,
                code: None,
                suggestion: None,
                property: None,
                item: None,
                review: None,
                warnings: read.warnings.iter().map(ErrorJson::of).collect(),
            },
            ItemResult::Failed(error) => Self::failed(index, error, item),
            // `ItemResult` is non-exhaustive.
            _ => Self {
                index,
                success: false,
                changed: None,
                output: None,
                path: None,
                matched: None,
                error: Some("unrecognized item outcome"),
                code: Some(Code::InternalError.as_str()),
                suggestion: None,
                property: None,
                item,
                review: None,
                warnings: Vec::new(),
            },
        }
    }
}

/// OfficeCLI's batch summary, plus whether the document changed and where
/// it was saved.
#[derive(Serialize, Default)]
#[serde(rename_all = "camelCase")]
pub(crate) struct Summary {
    pub(crate) total: usize,
    pub(crate) executed: usize,
    pub(crate) succeeded: usize,
    pub(crate) failed: usize,
    pub(crate) skipped: usize,
    pub(crate) changed: bool,
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub(crate) atomic_rolled_back: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub(crate) saved: Option<String>,
}

/// A write's result: OfficeCLI's `{"results": [...], "summary": {...}}`.
#[derive(Serialize)]
pub(crate) struct Report<'a> {
    pub(crate) results: Vec<ItemJson<'a>>,
    pub(crate) summary: Summary,
}

/// A review of tracked changes that left some of them behind.
#[derive(Clone, Copy)]
struct Review {
    verb: &'static str,
    /// Whether each warning names one place.
    by_location: bool,
}

fn action(key: &str) -> bool {
    key.eq_ignore_ascii_case("action") || key.eq_ignore_ascii_case("revision.action")
}

pub(crate) fn review_action(item: &BatchItem<'_>) -> Option<&'static str> {
    if !item
        .path
        .as_deref()?
        .trim_start_matches('/')
        .split('[')
        .next()?
        .eq_ignore_ascii_case("revision")
    {
        return None;
    }
    let (_, value) = item
        .props
        .as_ref()?
        .iter()
        .find(|(key, _)| action(key.as_str()))?;
    match value.as_text()? {
        v if v.eq_ignore_ascii_case("accept") => Some("accepted"),
        v if v.eq_ignore_ascii_case("reject") => Some("rejected"),
        _ => None,
    }
}

fn warning_summary(line: &mut String, item: &ItemJson<'_>, label: &str) {
    let warnings = &item.warnings;
    if let Some(Review { verb, by_location }) = item.review {
        if by_location {
            let pending = warnings
                .iter()
                .filter(|w| w.property.is_some_and(action))
                .count();
            let noun = if pending == 1 {
                "location"
            } else {
                "locations"
            };
            line.push_str(&format!(" (pending at {pending} {noun}"));
        } else {
            line.push_str(" (some changes stay tracked");
        }
        if item.changed == Some(true) {
            line.push_str(&format!(", other changes {verb}"));
        }
        line.push(')');
    }
    let advisory = |warning: &ErrorJson<'_>| {
        warning.code == Code::RefreshFailed.as_str()
            || (warning.code == Code::UnsupportedElement.as_str()
                && warning
                    .property
                    .is_some_and(|key| key.eq_ignore_ascii_case("merge")))
    };
    let mut skipped = warnings
        .iter()
        .filter(|warning| !advisory(warning))
        .filter_map(|warning| warning.property)
        .filter(|key| item.review.is_none() || !action(key));
    if let Some(first) = skipped.next() {
        line.push_str(" (");
        line.push_str(label);
        line.push_str(": ");
        line.push_str(first);
        for property in skipped {
            line.push_str(", ");
            line.push_str(property);
        }
        line.push(')');
    }
    for warning in warnings
        .iter()
        .filter(|warning| warning.property.is_none() || advisory(warning))
    {
        line.push_str(" (");
        line.push_str(if warning.code == Code::StalePreview.as_str() {
            "slide preview is out of date"
        } else {
            warning.error
        });
        line.push(')');
    }
}

impl Report<'_> {
    /// Writes the report as JSON, or as one line per item and a summary.
    pub(crate) fn write(&self, out: &mut impl Write, json: bool, verb: &str) -> Result<()> {
        if json {
            return self::json(out, self);
        }
        let single = self.summary.total == 1;
        for item in &self.results {
            let line = if let Some(output) = item.output {
                format!("#{}: {}", item.index, output.json())
            } else if item.success {
                let target = item
                    .path
                    .as_deref()
                    .map(|path| format!(" {path}"))
                    .unwrap_or_default();
                let mut effect = match item.matched {
                    Some(matched) => format!(" ({matched} matched)"),
                    None => String::new(),
                };
                if item.changed == Some(false) {
                    effect.push_str(" (no change)");
                }
                warning_summary(&mut effect, item, "skipped");
                let status = if item.review.is_some() {
                    "partial"
                } else {
                    "ok"
                };
                if single {
                    format!("{verb}{target}: {status}{effect}")
                } else {
                    format!("#{}: {status}{target}{effect}", item.index)
                }
            } else {
                let mut line = format!(
                    "#{}: error[{}]: {}",
                    item.index,
                    item.code.unwrap_or("internal_error"),
                    item.error.unwrap_or_default()
                );
                if item.code == Some(Code::InvalidValue.as_str())
                    && let Some(key) = item.property
                {
                    line.push_str(" (property ");
                    line.push_str(key);
                    line.push(')');
                }
                warning_summary(&mut line, item, "after skipping");
                line
            };
            writeln!(out, "{line}").map_err(|error| io(&error))?;
        }
        let summary = &self.summary;
        if !single {
            writeln!(
                out,
                "{} items: {} succeeded, {} failed, {} skipped{}",
                summary.total,
                summary.succeeded,
                summary.failed,
                summary.skipped,
                if summary.atomic_rolled_back {
                    "; rolled back"
                } else {
                    ""
                }
            )
            .map_err(|error| io(&error))?;
        }
        if let Some(saved) = &summary.saved {
            writeln!(out, "saved {saved}").map_err(|error| io(&error))?;
        }
        Ok(())
    }
}

#[test]
fn rtf_table_query_reuses_only_identical_property_maps() {
    let plain = r"\trowd\cellx1000\cellx2000\pard\intbl A\cell B\cell\row";
    let different =
        r"\trowd\cellx1300\clvertalb\cellx2300\pard\intbl\qr C\cell\pard\intbl D\par E\cell\row";
    let doc =
        litchi_ops::open_bytes(format!(r"{{\rtf1{}{different}}}", plain.repeat(20)).into_bytes())
            .unwrap();
    let nodes = doc
        .query("tc")
        .unwrap()
        .collect::<Result<Vec<_>>>()
        .unwrap();
    let options = ViewOptions::default();
    let mut all = Vec::new();
    nodes_json(&mut all, &nodes, options).unwrap();
    let mut expected = String::from("{\n  \"matches\": 42,\n  \"results\": [\n");
    for (i, node) in nodes.iter().enumerate() {
        if i != 0 {
            expected.push_str(",\n");
        }
        expected.push_str("    ");
        expected.push_str(
            &serde_json::to_string_pretty(&node.view_with(options))
                .unwrap()
                .replace('\n', "\n    "),
        );
    }
    expected.push_str("\n  ]\n}\n");
    assert_eq!(String::from_utf8(all).unwrap(), expected);
    let error = nodes_json(&mut Vec::new(), &nodes, options.max_nodes(1)).unwrap_err();
    assert_eq!(error.code(), Code::OutputTooLarge);
}
