//! Typed rich-text, table, and inert form-control content for presentation pages.
//!
//! These values deliberately model authored presentation objects rather than
//! executable form behavior. Package mutation is owned by [`crate::edit`].

mod table;

use litchi_core::{Error, Result, xml::escape_xml};
use litchi_odf_common::core::{AuthoredXmlFragment, XmlSourcePart, XmlSplicePublication};
use litchi_odf_common::package::{
    is_linked_href, rebuild_package, replace_content_xml, replace_content_xml_spliced,
    resolve_package_path, splice,
};
use quick_xml::XmlVersion;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use std::cmp::Reverse;
use std::collections::{BTreeMap as OrderedMap, BTreeSet as OrderedSet};

const MAX_NAME_BYTES: usize = 4 * 1024;
const MAX_TEXT_BYTES: usize = 16 * 1024 * 1024;
const MAX_CHILDREN: usize = 65_536;
const MAX_XML_DEPTH: usize = 512;
const MAX_CONTENT_XML_BYTES: usize = 128 * 1024 * 1024;
const MAX_SCAN_EVENTS: usize = 1_000_000;
const DRAW_NS: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
const OFFICE_NS: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const FORM_NS: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:form:1.0";
const NUMBER_NS: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0";
const STYLE_NS: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:style:1.0";
const TABLE_NS: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const TEXT_NS: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const XLINK_NS: &[u8] = b"http://www.w3.org/1999/xlink";

/// Maximum source-backed text-box models accepted by one atomic replacement batch.
pub const MAX_TEXT_BOX_MODEL_REPLACEMENTS: usize = 256;

#[derive(Clone)]
pub(crate) struct ResourceDependency {
    pub(crate) href: String,
    pub(crate) path: String,
    pub(crate) bytes: Vec<u8>,
    pub(crate) media_type: String,
}

#[derive(Clone)]
pub(crate) struct StyleDependency {
    name: String,
    xml: String,
}

#[derive(Clone)]
pub(crate) struct DrawingDependency {
    kind: DrawingDependencyKind,
    name: String,
    xml: String,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
enum DrawingDependencyKind {
    FillImage,
    Gradient,
    Hatch,
    Opacity,
    StrokeDash,
    Marker,
}

impl DrawingDependencyKind {
    const fn element_local(self) -> &'static [u8] {
        match self {
            Self::FillImage => b"fill-image",
            Self::Gradient => b"gradient",
            Self::Hatch => b"hatch",
            Self::Opacity => b"opacity",
            Self::StrokeDash => b"stroke-dash",
            Self::Marker => b"marker",
        }
    }

    const fn reference_attributes(self) -> &'static [&'static [u8]] {
        match self {
            Self::FillImage => &[b"fill-image-name"],
            Self::Gradient => &[b"fill-gradient-name"],
            Self::Hatch => &[b"fill-hatch-name"],
            Self::Opacity => &[b"opacity-name"],
            Self::StrokeDash => &[b"stroke-dash"],
            Self::Marker => &[b"marker-start", b"marker-end"],
        }
    }

    const fn qualified_reference_attributes(self) -> &'static [&'static str] {
        match self {
            Self::FillImage => &["draw:fill-image-name"],
            Self::Gradient => &["draw:fill-gradient-name"],
            Self::Hatch => &["draw:fill-hatch-name"],
            Self::Opacity => &["draw:opacity-name"],
            Self::StrokeDash => &["draw:stroke-dash"],
            Self::Marker => &["draw:marker-start", "draw:marker-end"],
        }
    }
}

#[derive(Clone)]
pub(crate) struct TransferObject {
    page: usize,
    kind: ObjectKind,
    source_name: String,
    destination_name: String,
    xml: String,
    styles: Vec<StyleDependency>,
    drawing_dependencies: Vec<DrawingDependency>,
    resources: Vec<ResourceDependency>,
}

#[derive(Clone)]
pub(crate) struct TransferControl {
    page: usize,
    source_name: String,
    destination_name: String,
    declaration_xml: String,
    visual_xml: String,
    styles: Vec<StyleDependency>,
    drawing_dependencies: Vec<DrawingDependency>,
    resources: Vec<ResourceDependency>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum ObjectKind {
    TextBox,
    Table,
}

#[derive(Clone)]
pub(crate) enum Operation {
    PutTable {
        page: Option<usize>,
        name: String,
        table: Box<Table>,
    },
    AddObject {
        page: usize,
        kind: ObjectKind,
        name: String,
        xml: String,
    },
    ReplaceObject {
        kind: ObjectKind,
        name: String,
        new_name: String,
        xml: String,
    },
    ReplaceTextBoxModels {
        replacements: Vec<OwnedTextBoxModelReplacement>,
    },
    RemoveObject {
        kind: ObjectKind,
        name: String,
    },
    AddControl {
        page: usize,
        control: FormControl,
    },
    ReplaceControl {
        name: String,
        control: FormControl,
    },
    ReplaceControlModel {
        name: String,
        new_name: String,
        declaration_xml: String,
        visual_xml: String,
    },
    RemoveControl {
        name: String,
    },
    TransferObject(TransferObject),
    TransferControl(TransferControl),
    AddResources {
        resources: Vec<ResourceDependency>,
    },
    /// Checked splices of the presentation pages.
    SpliceScene {
        changes: Vec<crate::scene::Change>,
    },
    /// A retained-source `meta.xml` patch.
    SetMetadata {
        metadata: Box<litchi_core::Metadata>,
    },
}

#[derive(Clone)]
pub(crate) enum OwnedPageSelector {
    Index(usize),
    Name(String),
}

#[derive(Clone)]
pub(crate) struct OwnedTextBoxModelReplacement {
    page: OwnedPageSelector,
    name: String,
    model: TextBoxModel,
}

impl OwnedTextBoxModelReplacement {
    pub(crate) fn from_borrowed(value: TextBoxModelReplacement<'_>) -> Self {
        let page = match value.page {
            crate::charts::Page::Index(index) => OwnedPageSelector::Index(index),
            crate::charts::Page::Name(name) => OwnedPageSelector::Name(name.to_string()),
        };
        Self {
            page,
            name: value.name.to_string(),
            model: value.model.clone(),
        }
    }
}

#[derive(Clone, Copy)]
struct Span {
    start: usize,
    end: usize,
}

enum FormsSite {
    Content(usize),
    Empty {
        start: usize,
        end: usize,
        name_end: usize,
    },
    Missing(usize),
}

struct ResourceRemap {
    xml: String,
    resources: Vec<ResourceDependency>,
    values: Vec<(String, String)>,
}

/// Namespace-aware selector for one producer or standard XML owner occurrence.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ElementSelector {
    namespace: String,
    local_name: String,
    occurrence: usize,
}

impl ElementSelector {
    /// Select one zero-based occurrence by expanded XML name.
    ///
    /// # Errors
    ///
    /// Returns an error for an empty/oversized namespace or invalid local name.
    pub fn new(
        namespace: impl Into<String>,
        local_name: impl Into<String>,
        occurrence: usize,
    ) -> Result<Self> {
        let namespace_value = namespace.into();
        let local_name_value = local_name.into();
        validate_text(&namespace_value)?;
        validate_name(local_name_value.clone(), "element local")?;
        if namespace_value.is_empty()
            || local_name_value.contains(':')
            || local_name_value.chars().any(char::is_whitespace)
        {
            return invalid("ODP element selector requires an expanded namespace and local name");
        }
        Ok(Self {
            namespace: namespace_value,
            local_name: local_name_value,
            occurrence,
        })
    }

    /// Expanded namespace URI.
    #[must_use]
    pub fn namespace(&self) -> &str {
        &self.namespace
    }

    /// Element local name.
    #[must_use]
    pub fn local_name(&self) -> &str {
        &self.local_name
    }

    /// Zero-based occurrence among matching descendants.
    #[must_use]
    pub const fn occurrence(&self) -> usize {
        self.occurrence
    }
}

/// Source-backed inventory of rich presentation owners.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Inventory {
    text_boxes: Vec<TextBoxModel>,
    tables: Vec<TableModel>,
    form_controls: Vec<FormControlModel>,
}

impl Inventory {
    /// Borrow source-backed text boxes in page order.
    #[must_use]
    pub fn text_boxes(&self) -> &[TextBoxModel] {
        &self.text_boxes
    }

    /// Borrow source-backed tables in page order.
    #[must_use]
    pub fn tables(&self) -> &[TableModel] {
        &self.tables
    }

    /// Borrow paired inert form controls in page order.
    #[must_use]
    pub fn form_controls(&self) -> &[FormControlModel] {
        &self.form_controls
    }
}

/// A source-backed arbitrary text-box story.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct TextBoxModel {
    page: usize,
    name: String,
    xml: String,
    paragraphs: usize,
    lists: usize,
}

/// One borrowed page/object/model tuple in an atomic text-box replacement batch.
///
/// The page and exact drawing name select an existing source owner. The model
/// supplies the complete replacement frame and may retain producer-specific
/// attributes and children that are outside the typed rich-text vocabulary.
#[derive(Clone, Copy, Debug)]
pub struct TextBoxModelReplacement<'a> {
    page: crate::charts::Page<'a>,
    name: &'a str,
    model: &'a TextBoxModel,
}

impl<'a> TextBoxModelReplacement<'a> {
    /// Build one replacement from a checked page selector and exact object name.
    #[must_use]
    pub const fn new(
        page: crate::charts::Page<'a>,
        name: &'a str,
        model: &'a TextBoxModel,
    ) -> Self {
        Self { page, name, model }
    }

    /// Select an object by checked zero-based page position and exact name.
    #[must_use]
    pub const fn at(page: usize, name: &'a str, model: &'a TextBoxModel) -> Self {
        Self::new(crate::charts::Page::Index(page), name, model)
    }

    /// Select an object by exact page name and exact object name.
    #[must_use]
    pub const fn on(page: &'a str, name: &'a str, model: &'a TextBoxModel) -> Self {
        Self::new(crate::charts::Page::Name(page), name, model)
    }

    /// Page selector resolved against the immutable staged package.
    #[must_use]
    pub const fn page(self) -> crate::charts::Page<'a> {
        self.page
    }

    /// Exact producer-visible drawing name of the existing owner.
    #[must_use]
    pub const fn name(self) -> &'a str {
        self.name
    }

    /// Complete validated source-backed replacement model.
    #[must_use]
    pub const fn model(self) -> &'a TextBoxModel {
        self.model
    }
}

impl TextBoxModel {
    /// Zero-based owning presentation page.
    #[must_use]
    pub const fn page(&self) -> usize {
        self.page
    }

    /// Stable drawing name.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Compact source-backed fragment with inherited namespace bindings materialized.
    #[must_use]
    pub fn xml(&self) -> &str {
        &self.xml
    }

    /// Number of paragraphs across paragraphs, headings, and nested lists.
    #[must_use]
    pub const fn paragraph_count(&self) -> usize {
        self.paragraphs
    }

    /// Number of list owners, including nested lists.
    #[must_use]
    pub const fn list_count(&self) -> usize {
        self.lists
    }

    /// Replace the complete story owner while retaining arbitrary producer markup.
    ///
    /// # Errors
    ///
    /// Returns an error unless the fragment is a bounded uniquely named text box.
    pub fn set_xml(&mut self, xml: impl Into<String>) -> Result<()> {
        *self = parse_text_box_model(self.page, xml.into())?;
        Ok(())
    }

    /// Replace or remove one namespace-selected story/extension element.
    ///
    /// `None` removes the selected owner. A replacement must have the same
    /// expanded root name, so the edit cannot accidentally change ownership.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing occurrence or invalid replacement fragment.
    pub fn edit_element(
        &mut self,
        selector: &ElementSelector,
        replacement: Option<&str>,
    ) -> Result<()> {
        let edited = edit_selected_element(&self.xml, selector, replacement)?;
        *self = parse_text_box_model(self.page, edited)?;
        Ok(())
    }

    /// Replace one paragraph occurrence with a typed paragraph.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing paragraph or invalid authored content.
    pub fn replace_paragraph(&mut self, occurrence: usize, paragraph: &Paragraph) -> Result<()> {
        let edited = replace_matching_element(
            &self.xml,
            TEXT_NS,
            &[b"p".as_slice(), b"h".as_slice()],
            occurrence,
            &paragraph.xml()?,
        )?;
        *self = parse_text_box_model(self.page, edited)?;
        Ok(())
    }
}

/// A source-backed arbitrary presentation table.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct TableModel {
    page: usize,
    name: String,
    xml: String,
    rows: usize,
    cells: usize,
}

impl TableModel {
    /// Zero-based owning presentation page.
    #[must_use]
    pub const fn page(&self) -> usize {
        self.page
    }

    /// Stable drawing name.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Compact source-backed fragment with inherited namespace bindings materialized.
    #[must_use]
    pub fn xml(&self) -> &str {
        &self.xml
    }

    /// Count table-row owners, including producer-specific repeated/spanned rows.
    #[must_use]
    pub const fn row_count(&self) -> usize {
        self.rows
    }

    /// Count regular and covered cell owners without expanding repeats or spans.
    #[must_use]
    pub const fn cell_owner_count(&self) -> usize {
        self.cells
    }

    /// Replace the complete table owner while retaining arbitrary producer markup.
    ///
    /// # Errors
    ///
    /// Returns an error unless the fragment is a bounded uniquely named table frame.
    pub fn set_xml(&mut self, xml: impl Into<String>) -> Result<()> {
        *self = parse_table_model(self.page, xml.into())?;
        Ok(())
    }

    /// Replace or remove one namespace-selected table/extension element.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing occurrence or invalid replacement fragment.
    pub fn edit_element(
        &mut self,
        selector: &ElementSelector,
        replacement: Option<&str>,
    ) -> Result<()> {
        let edited = edit_selected_element(&self.xml, selector, replacement)?;
        *self = parse_table_model(self.page, edited)?;
        Ok(())
    }

    /// Replace the story inside one regular table-cell owner while preserving
    /// its formula, repeat, span, value, style, and producer-extension attributes.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing cell or invalid rich text.
    pub fn replace_cell_story(&mut self, occurrence: usize, story: &RichText) -> Result<()> {
        let edited = replace_element_content(
            &self.xml,
            TABLE_NS,
            b"table-cell",
            occurrence,
            &story.xml()?,
        )?;
        *self = parse_table_model(self.page, edited)?;
        Ok(())
    }
}

/// A source-backed arbitrary inert form declaration and visual control pair.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct FormControlModel {
    page: usize,
    name: String,
    element_name: String,
    declaration_xml: String,
    visual_xml: String,
}

impl FormControlModel {
    /// Zero-based owning presentation page.
    #[must_use]
    pub const fn page(&self) -> usize {
        self.page
    }

    /// Stable declaration/control identity.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Producer control element local name, including types outside the common typed subset.
    #[must_use]
    pub fn element_name(&self) -> &str {
        &self.element_name
    }

    /// Return the common typed kind when this producer control is recognized.
    #[must_use]
    pub fn known_kind(&self) -> Option<ControlKind> {
        match self.element_name.as_str() {
            "button" => Some(ControlKind::Button),
            "text" => Some(ControlKind::Text),
            "checkbox" => Some(ControlKind::Checkbox),
            _ => None,
        }
    }

    /// Exact compact declaration fragment.
    #[must_use]
    pub fn declaration_xml(&self) -> &str {
        &self.declaration_xml
    }

    /// Exact compact visual-control fragment.
    #[must_use]
    pub fn visual_xml(&self) -> &str {
        &self.visual_xml
    }

    /// Replace the paired owners while retaining producer-specific attributes and children.
    ///
    /// # Errors
    ///
    /// Returns an error unless both fragments share one bounded form/control identity.
    pub fn set_xml(
        &mut self,
        declaration_xml: impl Into<String>,
        visual_xml: impl Into<String>,
    ) -> Result<()> {
        *self = parse_form_control_model(self.page, declaration_xml.into(), visual_xml.into())?;
        Ok(())
    }

    /// Replace or remove one namespace-selected declaration extension owner.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing occurrence or invalid replacement fragment.
    pub fn edit_declaration_element(
        &mut self,
        selector: &ElementSelector,
        replacement: Option<&str>,
    ) -> Result<()> {
        let declaration = edit_selected_element(&self.declaration_xml, selector, replacement)?;
        *self = parse_form_control_model(self.page, declaration, self.visual_xml.clone())?;
        Ok(())
    }

    /// Replace or remove one namespace-selected visual-control extension owner.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing occurrence or invalid replacement fragment.
    pub fn edit_visual_element(
        &mut self,
        selector: &ElementSelector,
        replacement: Option<&str>,
    ) -> Result<()> {
        let visual = edit_selected_element(&self.visual_xml, selector, replacement)?;
        *self = parse_form_control_model(self.page, self.declaration_xml.clone(), visual)?;
        Ok(())
    }

    /// Set or remove one root `form:*` attribute without regenerating the control body.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid local name/value or malformed declaration.
    pub fn set_form_attribute(&mut self, local_name: &str, value: Option<&str>) -> Result<()> {
        validate_name(local_name.to_string(), "form attribute")?;
        if local_name.contains(':') || local_name.chars().any(char::is_whitespace) {
            return invalid("ODP form attribute requires a local XML name");
        }
        if let Some(attribute_value) = value {
            validate_text(attribute_value)?;
        }
        let declaration =
            set_root_attribute(&self.declaration_xml, FORM_NS, local_name.as_bytes(), value)?;
        *self = parse_form_control_model(self.page, declaration, self.visual_xml.clone())?;
        Ok(())
    }

    /// Set or remove the common producer-visible label.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid text or malformed declaration XML.
    pub fn set_label(&mut self, value: Option<&str>) -> Result<()> {
        self.set_form_attribute("label", value)
    }

    /// Set or remove the common inert current value.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid text or malformed declaration XML.
    pub fn set_current_value(&mut self, value: Option<&str>) -> Result<()> {
        self.set_form_attribute("current-value", value)
    }
}

/// One styled span in a presentation paragraph.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Run {
    text: String,
    style_name: Option<String>,
    href: Option<String>,
}

impl Run {
    /// Create a plain text run.
    ///
    /// # Errors
    ///
    /// Returns an error when the text is not valid bounded XML character data.
    pub fn new(text: impl Into<String>) -> Result<Self> {
        let text_value = text.into();
        validate_text(&text_value)?;
        Ok(Self {
            text: text_value,
            style_name: None,
            href: None,
        })
    }

    /// Assign a named ODF text style dependency.
    ///
    /// # Errors
    ///
    /// Returns an error for an empty, oversized, or XML-invalid style name.
    pub fn with_style(mut self, name: impl Into<String>) -> Result<Self> {
        self.style_name = Some(validate_name(name.into(), "rich-text style")?);
        Ok(self)
    }

    /// Assign an inert hyperlink. The editor never follows or executes it.
    ///
    /// # Errors
    ///
    /// Returns an error for an empty or oversized reference.
    pub fn with_href(mut self, href: impl Into<String>) -> Result<Self> {
        let href_value = href.into();
        if href_value.is_empty() || href_value.len() > MAX_TEXT_BYTES {
            return invalid("ODP rich-text hyperlink is empty or oversized");
        }
        validate_text(&href_value)?;
        self.href = Some(href_value);
        Ok(self)
    }

    /// Borrow the run text.
    #[must_use]
    pub fn text(&self) -> &str {
        &self.text
    }

    /// Borrow the optional named text style.
    #[must_use]
    pub fn style_name(&self) -> Option<&str> {
        self.style_name.as_deref()
    }

    /// Borrow the optional inert hyperlink.
    #[must_use]
    pub fn href(&self) -> Option<&str> {
        self.href.as_deref()
    }

    fn byte_len(&self) -> usize {
        self.text.len()
    }
}

/// One rich-text paragraph.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Paragraph {
    runs: Vec<Run>,
    style_name: Option<String>,
}

impl Paragraph {
    /// Create a paragraph from checked runs.
    ///
    /// # Errors
    ///
    /// Returns an error when its aggregate text exceeds the bounded owner limit.
    pub fn new(runs: Vec<Run>) -> Result<Self> {
        validate_count(runs.len(), "rich-text run")?;
        validate_aggregate_text(runs.iter().map(Run::byte_len))?;
        Ok(Self {
            runs,
            style_name: None,
        })
    }

    /// Create a one-run plain paragraph.
    ///
    /// # Errors
    ///
    /// Returns an error when the text is invalid or oversized.
    pub fn plain(text: impl Into<String>) -> Result<Self> {
        Self::new(vec![Run::new(text)?])
    }

    /// Assign a named ODF paragraph style dependency.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid style name.
    pub fn with_style(mut self, name: impl Into<String>) -> Result<Self> {
        self.style_name = Some(validate_name(name.into(), "paragraph style")?);
        Ok(self)
    }

    /// Borrow the paragraph runs.
    #[must_use]
    pub fn runs(&self) -> &[Run] {
        &self.runs
    }

    /// Borrow the optional paragraph style name.
    #[must_use]
    pub fn style_name(&self) -> Option<&str> {
        self.style_name.as_deref()
    }

    fn xml(&self) -> Result<String> {
        let mut output = String::from("<text:p");
        optional_attribute(&mut output, "text:style-name", self.style_name())?;
        output.push('>');
        for run in self.runs() {
            if let Some(href) = run.href() {
                output.push_str("<text:a xlink:type=\"simple\" xlink:href=\"");
                output.push_str(&escape_xml(href));
                output.push('"');
                optional_attribute(&mut output, "text:style-name", run.style_name())?;
                output.push('>');
            } else if let Some(style) = run.style_name() {
                output.push_str("<text:span text:style-name=\"");
                output.push_str(&escape_xml(style));
                output.push_str("\">");
            }
            output.push_str(&escape_xml(run.text()));
            if run.href().is_some() {
                output.push_str("</text:a>");
            } else if run.style_name().is_some() {
                output.push_str("</text:span>");
            }
        }
        output.push_str("</text:p>");
        Ok(output)
    }
}

/// Common rich text used by presentation text boxes and table cells.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct RichText {
    paragraphs: Vec<Paragraph>,
}

impl RichText {
    /// Create checked rich text.
    ///
    /// # Errors
    ///
    /// Returns an error when the paragraph count or aggregate text is oversized.
    pub fn new(paragraphs: Vec<Paragraph>) -> Result<Self> {
        validate_count(paragraphs.len(), "rich-text paragraph")?;
        validate_aggregate_text(
            paragraphs
                .iter()
                .flat_map(Paragraph::runs)
                .map(Run::byte_len),
        )?;
        Ok(Self { paragraphs })
    }

    /// Create one plain paragraph.
    ///
    /// # Errors
    ///
    /// Returns an error when the text is invalid or oversized.
    pub fn plain(text: impl Into<String>) -> Result<Self> {
        Self::new(vec![Paragraph::plain(text)?])
    }

    /// Borrow paragraphs in document order.
    #[must_use]
    pub fn paragraphs(&self) -> &[Paragraph] {
        &self.paragraphs
    }

    pub(crate) fn xml(&self) -> Result<String> {
        let mut output = String::new();
        for paragraph in &self.paragraphs {
            output.push_str(&paragraph.xml()?);
        }
        Ok(output)
    }
}

/// A named rich-text box placed on a presentation page.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct TextBox {
    name: String,
    text: RichText,
    style_name: Option<String>,
}

impl TextBox {
    /// Create a named rich-text box.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid object name.
    pub fn new(name: impl Into<String>, text: RichText) -> Result<Self> {
        Ok(Self {
            name: validate_name(name.into(), "rich-text box")?,
            text,
            style_name: None,
        })
    }

    /// Assign a named drawing style dependency.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid style name.
    pub fn with_style(mut self, name: impl Into<String>) -> Result<Self> {
        self.style_name = Some(validate_name(name.into(), "text-box style")?);
        Ok(self)
    }

    /// Borrow the stable object name.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Borrow the rich text.
    #[must_use]
    pub fn text(&self) -> &RichText {
        &self.text
    }

    pub(crate) fn xml(&self) -> Result<String> {
        let mut output = format!(
            "<draw:frame xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" draw:name=\"{}\"",
            escape_xml(&self.name)
        );
        optional_attribute(&mut output, "draw:style-name", self.style_name.as_deref())?;
        output.push_str("><draw:text-box>");
        output.push_str(&self.text.xml()?);
        output.push_str("</draw:text-box></draw:frame>");
        Ok(output)
    }
}

/// One typed presentation table cell.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Cell {
    text: RichText,
    style_name: Option<String>,
}

impl Cell {
    /// Create a table cell from common rich text.
    #[must_use]
    pub fn new(text: RichText) -> Self {
        Self {
            text,
            style_name: None,
        }
    }

    /// Assign a named table-cell style dependency.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid style name.
    pub fn with_style(mut self, name: impl Into<String>) -> Result<Self> {
        self.style_name = Some(validate_name(name.into(), "table-cell style")?);
        Ok(self)
    }

    /// Borrow the cell rich text.
    #[must_use]
    pub fn text(&self) -> &RichText {
        &self.text
    }
}

/// A named rectangular presentation table.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Table {
    name: String,
    rows: Vec<Vec<Cell>>,
    style_name: Option<String>,
}

impl Table {
    /// Create a checked rectangular table.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid name, empty/ragged table, or resource limit.
    pub fn new(name: impl Into<String>, rows: Vec<Vec<Cell>>) -> Result<Self> {
        let table_name = validate_name(name.into(), "table")?;
        validate_count(rows.len(), "table row")?;
        let columns = rows.first().map_or(0, Vec::len);
        if columns == 0 || rows.iter().any(|row| row.len() != columns) {
            return invalid("ODP authored table must be non-empty and rectangular");
        }
        validate_count(columns, "table column")?;
        Ok(Self {
            name: table_name,
            rows,
            style_name: None,
        })
    }

    /// Assign a named table style dependency.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid style name.
    pub fn with_style(mut self, name: impl Into<String>) -> Result<Self> {
        self.style_name = Some(validate_name(name.into(), "table style")?);
        Ok(self)
    }

    /// Borrow the stable object name.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Borrow the rectangular rows.
    #[must_use]
    pub fn rows(&self) -> &[Vec<Cell>] {
        &self.rows
    }

    pub(crate) fn grid_xml(
        &self,
        column: &str,
        row_style: &str,
        width: usize,
        height: usize,
    ) -> Result<String> {
        let mut output = format!(
            "<draw:frame xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" svg:x=\"1cm\" svg:y=\"6cm\" svg:width=\"{width}cm\" svg:height=\"{height}cm\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" draw:name=\"{}\"><table:table table:name=\"{}\"",
            escape_xml(&self.name),
            escape_xml(&self.name)
        );
        optional_attribute(&mut output, "table:style-name", self.style_name.as_deref())?;
        output.push('>');
        for _ in 0..self.rows[0].len() {
            output.push_str(&format!(
                r#"<table:table-column table:style-name="{column}"/>"#
            ));
        }
        for row in &self.rows {
            output.push_str(&format!(
                r#"<table:table-row table:style-name="{row_style}">"#
            ));
            for cell in row {
                output.push_str("<table:table-cell office:value-type=\"string\"");
                optional_attribute(&mut output, "table:style-name", cell.style_name.as_deref())?;
                output.push('>');
                output.push_str(&cell.text.xml()?);
                output.push_str("</table:table-cell>");
            }
            output.push_str("</table:table-row>");
        }
        output.push_str("</table:table></draw:frame>");
        Ok(output)
    }
}

/// Inert form-control kind. No control behavior is executed by this crate.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum ControlKind {
    /// Push button.
    Button,
    /// Single-line text input.
    Text,
    /// Boolean checkbox.
    Checkbox,
}

impl ControlKind {
    fn element(self) -> &'static str {
        match self {
            Self::Button => "form:button",
            Self::Text => "form:text",
            Self::Checkbox => "form:checkbox",
        }
    }
}

/// One inert visual form control and its form declaration.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct FormControl {
    name: String,
    kind: ControlKind,
    label: Option<String>,
    value: Option<String>,
}

impl FormControl {
    /// Create a checked inert form control.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid control name.
    pub fn new(name: impl Into<String>, kind: ControlKind) -> Result<Self> {
        Ok(Self {
            name: validate_name(name.into(), "form control")?,
            kind,
            label: None,
            value: None,
        })
    }

    /// Set the producer-visible label.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid or oversized XML text.
    pub fn with_label(mut self, label: impl Into<String>) -> Result<Self> {
        let label_value = label.into();
        validate_text(&label_value)?;
        self.label = Some(label_value);
        Ok(self)
    }

    /// Set the inert current value.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid or oversized XML text.
    pub fn with_value(mut self, value: impl Into<String>) -> Result<Self> {
        let current_value = value.into();
        validate_text(&current_value)?;
        self.value = Some(current_value);
        Ok(self)
    }

    /// Borrow the stable control name.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Borrow the common inert control kind.
    #[must_use]
    pub const fn kind(&self) -> ControlKind {
        self.kind
    }

    /// Borrow the optional producer-visible label.
    #[must_use]
    pub fn label(&self) -> Option<&str> {
        self.label.as_deref()
    }

    /// Borrow the optional inert current value.
    #[must_use]
    pub fn value(&self) -> Option<&str> {
        self.value.as_deref()
    }

    pub(crate) fn declaration_xml(&self) -> Result<String> {
        let mut output = format!(
            "<{} form:id=\"{}\" form:name=\"{}\"",
            self.kind.element(),
            escape_xml(&self.name),
            escape_xml(&self.name)
        );
        optional_attribute(&mut output, "form:label", self.label.as_deref())?;
        optional_attribute(&mut output, "form:current-value", self.value.as_deref())?;
        output.push_str("/>");
        Ok(output)
    }

    pub(crate) fn visual_xml(&self) -> String {
        format!(
            "<draw:control xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" draw:name=\"{}\" draw:control=\"{}\"/>",
            escape_xml(&self.name),
            escape_xml(&self.name)
        )
    }
}

fn optional_attribute(output: &mut String, name: &str, value: Option<&str>) -> Result<()> {
    if let Some(attribute_value) = value {
        validate_text(attribute_value)?;
        output.push(' ');
        output.push_str(name);
        output.push_str("=\"");
        output.push_str(&escape_xml(attribute_value));
        output.push('"');
    }
    Ok(())
}

fn validate_name(value: String, kind: &str) -> Result<String> {
    if value.is_empty() || value.len() > MAX_NAME_BYTES {
        return invalid(format!("ODP {kind} name is empty or oversized"));
    }
    validate_text(&value)?;
    Ok(value)
}

fn validate_count(count: usize, kind: &str) -> Result<()> {
    if count > MAX_CHILDREN {
        return invalid(format!("ODP {kind} count exceeds {MAX_CHILDREN}"));
    }
    Ok(())
}

fn validate_aggregate_text(mut lengths: impl Iterator<Item = usize>) -> Result<()> {
    let aggregate = lengths.try_fold(0usize, |accumulated, length| {
        accumulated.checked_add(length)
    });
    if aggregate.is_none_or(|candidate| candidate > MAX_TEXT_BYTES) {
        return invalid("ODP rich text exceeds the 16 MiB limit");
    }
    Ok(())
}

fn validate_text(value: &str) -> Result<()> {
    if value.len() > MAX_TEXT_BYTES {
        return invalid("ODP authored text exceeds the 16 MiB limit");
    }
    if !litchi_core::xml::is_xml_text(value) {
        return invalid("ODP authored text contains a character forbidden by XML 1.0");
    }
    Ok(())
}

fn invalid<T>(message: impl Into<String>) -> Result<T> {
    Err(Error::InvalidFormat(message.into()))
}

pub(crate) fn inventory(source: &crate::core::OwnedPackage) -> Result<Inventory> {
    let content = package_xml(source, "content.xml")?;
    let pages = crate::charts::locate_pages(&content)?;
    let mut inventory = Inventory::default();
    for (page, span) in pages.into_iter().enumerate() {
        let closing_len = content
            .get(span.end..)
            .and_then(|tail| tail.find('>'))
            .and_then(|offset| offset.checked_add(1))
            .ok_or_else(|| Error::InvalidFormat("ODP inventory page end tag is missing".into()))?;
        let page_end = span
            .end
            .checked_add(closing_len)
            .ok_or_else(|| Error::InvalidFormat("ODP inventory page span overflow".into()))?;
        let source_page_xml = content
            .get(span.start..page_end)
            .ok_or_else(|| Error::InvalidFormat("invalid ODP inventory page span".into()))?;
        let page_xml = make_fragment_self_contained_at(source_page_xml, &content, span.start)?;
        let names = collect_attribute_values(&page_xml, DRAW_NS, b"name")?;
        for name in names {
            if span.name.as_deref() == Some(name.as_str()) {
                continue;
            }
            let Some(owner) = locate_named_drawing(&page_xml, &name)? else {
                continue;
            };
            let owner_xml = page_xml
                .get(owner.start..owner.end)
                .ok_or_else(|| Error::InvalidFormat("invalid ODP content-owner span".into()))?;
            let detached = make_fragment_self_contained_at(owner_xml, &page_xml, owner.start)?;
            if contains_element(&detached, DRAW_NS, b"text-box")? {
                inventory
                    .text_boxes
                    .push(parse_text_box_model(page, detached)?);
            } else if contains_element(&detached, TABLE_NS, b"table")? {
                inventory.tables.push(parse_table_model(page, detached)?);
            } else if contains_element(&detached, DRAW_NS, b"control")?
                && let Some(declaration) = locate_form_declaration(&content, &name)?
            {
                let declaration_xml =
                    content
                        .get(declaration.start..declaration.end)
                        .ok_or_else(|| {
                            Error::InvalidFormat("invalid ODP form declaration span".into())
                        })?;
                inventory.form_controls.push(parse_form_control_model(
                    page,
                    make_fragment_self_contained_at(declaration_xml, &content, declaration.start)?,
                    detached,
                )?);
            }
        }
    }
    Ok(inventory)
}

fn parse_text_box_model(page: usize, xml: String) -> Result<TextBoxModel> {
    if xml.len() > MAX_TEXT_BYTES {
        return invalid("ODP source-backed text-box XML exceeds 16 MiB");
    }
    let name = unique_object_name(&xml, ObjectKind::TextBox)?;
    Ok(TextBoxModel {
        page,
        name,
        paragraphs: count_elements(&xml, TEXT_NS, &[b"p".as_slice(), b"h".as_slice()])?,
        lists: count_elements(&xml, TEXT_NS, &[b"list".as_slice()])?,
        xml,
    })
}

fn parse_table_model(page: usize, xml: String) -> Result<TableModel> {
    if xml.len() > MAX_TEXT_BYTES {
        return invalid("ODP source-backed table XML exceeds 16 MiB");
    }
    let name = unique_object_name(&xml, ObjectKind::Table)?;
    Ok(TableModel {
        page,
        name,
        rows: count_elements(&xml, TABLE_NS, &[b"table-row".as_slice()])?,
        cells: count_elements(
            &xml,
            TABLE_NS,
            &[b"table-cell".as_slice(), b"covered-table-cell".as_slice()],
        )?,
        xml,
    })
}

fn parse_form_control_model(
    page: usize,
    declaration_xml: String,
    visual_xml: String,
) -> Result<FormControlModel> {
    if declaration_xml.len().saturating_add(visual_xml.len()) > MAX_TEXT_BYTES {
        return invalid("ODP source-backed form-control XML exceeds 16 MiB");
    }
    let declaration_names = collect_attribute_values(&declaration_xml, FORM_NS, b"id")?;
    let visual_names = collect_attribute_values(&visual_xml, DRAW_NS, b"control")?;
    let [name] = declaration_names.as_slice() else {
        return invalid("ODP form model requires one unique form:id");
    };
    if visual_names.len() != 1 || visual_names.first() != Some(name) {
        return invalid("ODP form model declaration and visual identities differ");
    }
    let element_name = first_element_local(&declaration_xml, FORM_NS)?.ok_or_else(|| {
        Error::InvalidFormat("ODP form model has no form declaration element".into())
    })?;
    Ok(FormControlModel {
        page,
        name: name.clone(),
        element_name,
        declaration_xml,
        visual_xml,
    })
}

fn unique_object_name(xml: &str, kind: ObjectKind) -> Result<String> {
    let names = collect_attribute_values(xml, DRAW_NS, b"name")?;
    let mut matching = Vec::new();
    for name in names {
        if locate_object(xml, kind, &name)?.is_some() {
            matching.push(name);
        }
    }
    let [name] = matching.as_slice() else {
        return invalid("ODP source-backed object requires one unique drawing name");
    };
    Ok(name.clone())
}

fn count_elements(xml: &str, namespace: &[u8], locals: &[&[u8]]) -> Result<usize> {
    let mut reader = NsReader::from_str(xml);
    let mut buffer = Vec::new();
    let mut count = 0usize;
    loop {
        let (resolved, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|cause| {
                Error::InvalidFormat(format!("invalid ODP source-backed owner XML: {cause}"))
            })?;
        let namespace_matches = resolved_namespace(&resolved) == Some(namespace);
        match event {
            Event::Start(element) | Event::Empty(element)
                if namespace_matches && locals.contains(&element.local_name().as_ref()) =>
            {
                count = count
                    .checked_add(1)
                    .ok_or_else(|| Error::InvalidFormat("ODP owner count overflow".into()))?;
                if count > MAX_CHILDREN {
                    return invalid("ODP source-backed owner exceeds the child limit");
                }
            },
            Event::DocType(_) => return invalid("DTDs are not allowed in ODP source models"),
            Event::Eof => return Ok(count),
            Event::Start(_)
            | Event::Empty(_)
            | Event::End(_)
            | Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::GeneralRef(_) => {},
        }
        buffer.clear();
    }
}

fn edit_selected_element(
    xml: &str,
    selector: &ElementSelector,
    replacement: Option<&str>,
) -> Result<String> {
    let namespace = selector.namespace.as_bytes();
    let local = selector.local_name.as_bytes();
    let spans = locate_matching_elements(xml, namespace, &[local])?;
    let selected = spans.get(selector.occurrence).ok_or_else(|| {
        Error::InvalidFormat("ODP element selector occurrence is out of bounds".into())
    })?;
    let replacement_xml = replacement.map_or_else(
        || Ok::<String, Error>(String::new()),
        |fragment| {
            validate_replacement_element(fragment, namespace, &[local])?;
            Ok(fragment.to_string())
        },
    )?;
    splice(xml, selected.start, selected.end, &replacement_xml)
}

fn replace_matching_element(
    xml: &str,
    namespace: &[u8],
    locals: &[&[u8]],
    occurrence: usize,
    replacement: &str,
) -> Result<String> {
    let spans = locate_matching_elements(xml, namespace, locals)?;
    let selected = spans.get(occurrence).ok_or_else(|| {
        Error::InvalidFormat("ODP semantic element occurrence is out of bounds".into())
    })?;
    splice(xml, selected.start, selected.end, replacement)
}

fn validate_replacement_element(
    replacement: &str,
    namespace: &[u8],
    locals: &[&[u8]],
) -> Result<()> {
    if replacement.is_empty()
        || replacement.len() > MAX_TEXT_BYTES
        || replacement.trim() != replacement
    {
        return invalid("ODP replacement element must be one bounded compact fragment");
    }
    let spans = locate_matching_elements(replacement, namespace, locals)?;
    if !spans
        .iter()
        .any(|span| span.start == 0 && span.end == replacement.len())
    {
        return invalid("ODP replacement fragment root does not match the selected owner");
    }
    Ok(())
}

fn locate_matching_elements(xml: &str, namespace: &[u8], locals: &[&[u8]]) -> Result<Vec<Span>> {
    let mut reader = NsReader::from_str(xml);
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut active = Vec::<(usize, usize, Vec<u8>)>::new();
    let mut spans = Vec::new();
    loop {
        let start = usize::try_from(reader.buffer_position()).map_err(|cause| {
            Error::InvalidFormat(format!("ODP element position does not fit usize: {cause}"))
        })?;
        let (resolved, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|cause| {
                Error::InvalidFormat(format!("invalid ODP granular-owner XML: {cause}"))
            })?;
        let matches_namespace = resolved_namespace(&resolved) == Some(namespace);
        drop(resolved);
        let end = usize::try_from(reader.buffer_position()).map_err(|cause| {
            Error::InvalidFormat(format!("ODP element position does not fit usize: {cause}"))
        })?;
        match event {
            Event::Start(element) => {
                if matches_namespace && locals.contains(&element.local_name().as_ref()) {
                    active.push((depth, start, element.name().as_ref().to_vec()));
                }
                depth = depth
                    .checked_add(1)
                    .ok_or_else(|| Error::InvalidFormat("ODP XML depth overflow".into()))?;
                if depth > MAX_XML_DEPTH {
                    return invalid("ODP granular-owner XML exceeds the depth limit");
                }
            },
            Event::Empty(element)
                if matches_namespace && locals.contains(&element.local_name().as_ref()) =>
            {
                spans.push(Span { start, end });
            },
            Event::End(element) => {
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| Error::InvalidFormat("ODP XML depth underflow".into()))?;
                if active.last().is_some_and(|(owner_depth, _, qualified)| {
                    *owner_depth == depth && qualified.as_slice() == element.name().as_ref()
                }) {
                    let (_, owner_start, _) = active.pop().ok_or_else(|| {
                        Error::InvalidFormat("ODP granular-owner scan state disappeared".into())
                    })?;
                    spans.push(Span {
                        start: owner_start,
                        end,
                    });
                }
            },
            Event::DocType(_) => return invalid("DTDs are not allowed in ODP granular-owner XML"),
            Event::Eof => break,
            Event::Empty(_)
            | Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::GeneralRef(_) => {},
        }
        buffer.clear();
    }
    if depth != 0 || !active.is_empty() {
        return invalid("unterminated ODP granular-owner XML");
    }
    spans.sort_unstable_by_key(|span| span.start);
    Ok(spans)
}

fn replace_element_content(
    xml: &str,
    namespace: &[u8],
    local: &[u8],
    occurrence: usize,
    content: &str,
) -> Result<String> {
    let spans = locate_matching_elements(xml, namespace, &[local])?;
    let selected = spans.get(occurrence).ok_or_else(|| {
        Error::InvalidFormat("ODP element-content occurrence is out of bounds".into())
    })?;
    let fragment = xml
        .get(selected.start..selected.end)
        .ok_or_else(|| Error::InvalidFormat("invalid ODP element-content span".into()))?;
    let opening_end = fragment
        .find('>')
        .ok_or_else(|| Error::InvalidFormat("ODP element start tag is incomplete".into()))?;
    let opening = fragment
        .get(..=opening_end)
        .ok_or_else(|| Error::InvalidFormat("invalid ODP element opening span".into()))?;
    let replacement = if opening.trim_end().ends_with("/>") {
        let slash = opening
            .rfind('/')
            .ok_or_else(|| Error::InvalidFormat("ODP empty element has no closing slash".into()))?;
        let qualified_end = fragment[1..]
            .find(|character: char| {
                character.is_ascii_whitespace() || character == '/' || character == '>'
            })
            .map_or(opening_end, |position| position + 1);
        let qualified = fragment.get(1..qualified_end).ok_or_else(|| {
            Error::InvalidFormat("invalid ODP element qualified-name span".into())
        })?;
        format!("{}>{content}</{qualified}>", &opening[..slash])
    } else {
        let closing_start = fragment.rfind("</").ok_or_else(|| {
            Error::InvalidFormat("ODP non-empty element has no closing tag".into())
        })?;
        format!(
            "{}{content}{}",
            &fragment[..=opening_end],
            &fragment[closing_start..]
        )
    };
    splice(xml, selected.start, selected.end, &replacement)
}

fn first_element_local(xml: &str, namespace: &[u8]) -> Result<Option<String>> {
    let mut reader = NsReader::from_str(xml);
    let mut buffer = Vec::new();
    loop {
        let (resolved, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|cause| {
                Error::InvalidFormat(format!("invalid ODP source-backed form XML: {cause}"))
            })?;
        match event {
            Event::Start(element) | Event::Empty(element)
                if resolved_namespace(&resolved) == Some(namespace) =>
            {
                return String::from_utf8(element.local_name().as_ref().to_vec())
                    .map(Some)
                    .map_err(|cause| {
                        Error::InvalidFormat(format!("ODP form element name is not UTF-8: {cause}"))
                    });
            },
            Event::DocType(_) => return invalid("DTDs are not allowed in ODP source models"),
            Event::Eof => return Ok(None),
            Event::Start(_)
            | Event::Empty(_)
            | Event::End(_)
            | Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::GeneralRef(_) => {},
        }
        buffer.clear();
    }
}

fn set_root_attribute(
    xml: &str,
    namespace: &[u8],
    local: &[u8],
    value: Option<&str>,
) -> Result<String> {
    let mut reader = NsReader::from_str(xml);
    let mut buffer = Vec::new();
    loop {
        let event = reader.read_event_into(&mut buffer).map_err(|cause| {
            Error::InvalidFormat(format!("invalid ODP form-attribute XML: {cause}"))
        })?;
        match event {
            Event::Start(element) | Event::Empty(element) => {
                let end = usize::try_from(reader.buffer_position()).map_err(|cause| {
                    Error::InvalidFormat(format!(
                        "ODP form-attribute position does not fit usize: {cause}"
                    ))
                })?;
                let mut qualified = None;
                for raw_attribute in element.attributes() {
                    let attribute = raw_attribute.map_err(|cause| {
                        Error::InvalidFormat(format!("invalid ODP form attribute: {cause}"))
                    })?;
                    let (resolved, attribute_local) =
                        reader.resolver().resolve_attribute(attribute.key);
                    if resolved_namespace(&resolved) == Some(namespace)
                        && attribute_local.as_ref() == local
                    {
                        qualified = Some(attribute.key.as_ref().to_vec());
                        break;
                    }
                }
                return rewrite_root_attribute_lexeme(xml, end, namespace, local, qualified, value);
            },
            Event::DocType(_) => return invalid("DTDs are not allowed in ODP form-attribute XML"),
            Event::Eof => return invalid("ODP form declaration has no root element"),
            Event::End(_)
            | Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::GeneralRef(_) => {},
        }
        buffer.clear();
    }
}

fn rewrite_root_attribute_lexeme(
    xml: &str,
    root_end: usize,
    namespace: &[u8],
    local: &[u8],
    qualified: Option<Vec<u8>>,
    value: Option<&str>,
) -> Result<String> {
    if let Some(qualified_name) = qualified {
        let (attribute_start, value_start, value_end, attribute_end) =
            locate_root_attribute_lexeme(xml, root_end, &qualified_name)?;
        return value.map_or_else(
            || splice(xml, attribute_start, attribute_end, ""),
            |attribute_value| splice(xml, value_start, value_end, &escape_xml(attribute_value)),
        );
    }
    let Some(attribute_value) = value else {
        return Ok(xml.to_string());
    };
    let namespace_uri = std::str::from_utf8(namespace).map_err(|cause| {
        Error::InvalidFormat(format!("ODP form namespace is not UTF-8: {cause}"))
    })?;
    let prefix = namespace_declarations(xml)?
        .into_iter()
        .find_map(|(name, uri)| {
            if uri == namespace_uri {
                name.strip_prefix("xmlns:").map(str::to_string)
            } else {
                None
            }
        })
        .ok_or_else(|| Error::InvalidFormat("ODP form namespace has no attribute prefix".into()))?;
    let local_name = std::str::from_utf8(local).map_err(|cause| {
        Error::InvalidFormat(format!("ODP form attribute local is not UTF-8: {cause}"))
    })?;
    let root = xml
        .get(..root_end)
        .ok_or_else(|| Error::InvalidFormat("invalid ODP form root span".into()))?;
    let closing = root.rfind('>').ok_or_else(|| {
        Error::InvalidFormat("ODP form root start tag has no closing delimiter".into())
    })?;
    let insertion = if root[..closing].trim_end().ends_with('/') {
        root[..closing]
            .rfind('/')
            .ok_or_else(|| Error::InvalidFormat("ODP empty form root lost its slash".into()))?
    } else {
        closing
    };
    splice(
        xml,
        insertion,
        insertion,
        &format!(" {prefix}:{local_name}=\"{}\"", escape_xml(attribute_value)),
    )
}

fn locate_root_attribute_lexeme(
    xml: &str,
    root_end: usize,
    qualified: &[u8],
) -> Result<(usize, usize, usize, usize)> {
    let bytes = xml
        .as_bytes()
        .get(..root_end)
        .ok_or_else(|| Error::InvalidFormat("invalid ODP form root attribute span".into()))?;
    let mut position = bytes
        .iter()
        .position(u8::is_ascii_whitespace)
        .ok_or_else(|| Error::InvalidFormat("ODP form root has no attributes".into()))?;
    while position < bytes.len() {
        let whitespace_start = position;
        while position < bytes.len() && bytes[position].is_ascii_whitespace() {
            position += 1;
        }
        if position >= bytes.len() || matches!(bytes[position], b'>' | b'/') {
            break;
        }
        let name_start = position;
        while position < bytes.len()
            && !bytes[position].is_ascii_whitespace()
            && bytes[position] != b'='
        {
            position += 1;
        }
        let name_end = position;
        while position < bytes.len() && bytes[position].is_ascii_whitespace() {
            position += 1;
        }
        if bytes.get(position) != Some(&b'=') {
            return invalid("ODP form attribute has no equals delimiter");
        }
        position += 1;
        while position < bytes.len() && bytes[position].is_ascii_whitespace() {
            position += 1;
        }
        let quote = *bytes
            .get(position)
            .ok_or_else(|| Error::InvalidFormat("ODP form attribute has no quote".into()))?;
        if !matches!(quote, b'\'' | b'"') {
            return invalid("ODP form attribute value is not quoted");
        }
        position += 1;
        let value_start = position;
        while position < bytes.len() && bytes[position] != quote {
            position += 1;
        }
        let value_end = position;
        position = position
            .checked_add(1)
            .ok_or_else(|| Error::InvalidFormat("ODP form attribute span overflow".into()))?;
        if bytes.get(name_start..name_end) == Some(qualified) {
            return Ok((whitespace_start, value_start, value_end, position));
        }
    }
    invalid("ODP resolved form attribute disappeared from its root start tag")
}

pub(crate) fn prepare_object_transfer(
    source: &crate::core::OwnedPackage,
    page: usize,
    kind: ObjectKind,
    source_name: &str,
    destination_name: String,
) -> Result<Operation> {
    validate_name(destination_name.clone(), "transferred content object")?;
    let content = package_xml(source, "content.xml")?;
    let span = locate_object(&content, kind, source_name)?.ok_or_else(|| {
        Error::InvalidFormat(format!(
            "ODP source content object '{source_name}' was not found"
        ))
    })?;
    let source_xml = content
        .get(span.start..span.end)
        .ok_or_else(|| Error::InvalidFormat("invalid ODP source object span".into()))?
        .to_string();
    let xml = make_fragment_self_contained_at(&source_xml, &content, span.start)?;
    let styles = collect_style_dependencies(source, &content, &xml)?;
    let mut dependency_xml = xml.clone();
    for style in &styles {
        dependency_xml.push_str(&style.xml);
    }
    let drawing_dependencies = collect_drawing_dependencies(source, &content, &dependency_xml)?;
    for dependency in &drawing_dependencies {
        dependency_xml.push_str(&dependency.xml);
    }
    let resources = collect_resource_dependencies(source, &dependency_xml, "content.xml")?;
    Ok(Operation::TransferObject(TransferObject {
        page,
        kind,
        source_name: source_name.to_string(),
        destination_name,
        xml,
        styles,
        drawing_dependencies,
        resources,
    }))
}

pub(crate) fn prepare_control_transfer(
    source: &crate::core::OwnedPackage,
    page: usize,
    source_name: &str,
    destination_name: String,
) -> Result<Operation> {
    validate_name(destination_name.clone(), "transferred form control")?;
    let content = package_xml(source, "content.xml")?;
    let visual = locate_named_drawing(&content, source_name)?.ok_or_else(|| {
        Error::InvalidFormat(format!(
            "ODP source form control '{source_name}' was not found"
        ))
    })?;
    let declaration = locate_form_declaration(&content, source_name)?.ok_or_else(|| {
        Error::InvalidFormat(format!(
            "ODP source form control declaration '{source_name}' was not found"
        ))
    })?;
    let source_visual_xml = content
        .get(visual.start..visual.end)
        .ok_or_else(|| Error::InvalidFormat("invalid ODP source form-control span".into()))?
        .to_string();
    let source_declaration_xml = content
        .get(declaration.start..declaration.end)
        .ok_or_else(|| Error::InvalidFormat("invalid ODP source form declaration span".into()))?
        .to_string();
    let visual_xml = make_fragment_self_contained_at(&source_visual_xml, &content, visual.start)?;
    let declaration_xml =
        make_fragment_self_contained_at(&source_declaration_xml, &content, declaration.start)?;
    let combined = format!("{declaration_xml}{visual_xml}");
    let styles = collect_style_dependencies(source, &content, &combined)?;
    let mut dependency_xml = combined;
    for style in &styles {
        dependency_xml.push_str(&style.xml);
    }
    let drawing_dependencies = collect_drawing_dependencies(source, &content, &dependency_xml)?;
    for dependency in &drawing_dependencies {
        dependency_xml.push_str(&dependency.xml);
    }
    let resources = collect_resource_dependencies(source, &dependency_xml, "content.xml")?;
    Ok(Operation::TransferControl(TransferControl {
        page,
        source_name: source_name.to_string(),
        destination_name,
        declaration_xml,
        visual_xml,
        styles,
        drawing_dependencies,
        resources,
    }))
}

pub(crate) fn prepare_resource_transfer(
    source: &crate::core::OwnedPackage,
    destination: &crate::core::OwnedPackage,
    xml: &str,
    source_base: &str,
    destination_base: &str,
) -> Result<(String, Operation)> {
    let dependencies = collect_resource_dependencies(source, xml, source_base)?;
    let remap = remap_resources(destination, xml, &dependencies, destination_base)?;
    Ok((
        remap.xml,
        Operation::AddResources {
            resources: remap.resources,
        },
    ))
}

pub(crate) fn resource_operation_is_empty(operation: &Operation) -> bool {
    matches!(operation, Operation::AddResources { resources } if resources.is_empty())
}

fn package_xml(source: &crate::core::OwnedPackage, path: &str) -> Result<String> {
    String::from_utf8(source.get_file(path)?).map_err(|cause| {
        Error::InvalidFormat(format!("ODP XML part '{path}' is not UTF-8: {cause}"))
    })
}

fn collect_style_dependencies(
    source: &crate::core::OwnedPackage,
    content: &str,
    object_xml: &str,
) -> Result<Vec<StyleDependency>> {
    let styles_xml = source
        .has_file("styles.xml")?
        .then(|| package_xml(source, "styles.xml"))
        .transpose()?;
    let mut pending = collect_style_attribute_values(object_xml)?;
    let mut visited = std::collections::BTreeSet::new();
    let mut dependencies = Vec::new();
    while let Some(name) = pending.pop() {
        if !visited.insert(name.clone()) {
            continue;
        }
        let mut located_fragment = locate_style_fragment(content, &name)?;
        let mut namespace_owner = content;
        if located_fragment.is_none()
            && let Some(package_styles) = styles_xml.as_deref()
        {
            located_fragment = locate_style_fragment(package_styles, &name)?;
            namespace_owner = package_styles;
        }
        let source_fragment = located_fragment.ok_or_else(|| {
            Error::InvalidFormat(format!(
                "ODP transferred object has dangling style dependency '{name}'"
            ))
        })?;
        for referenced in collect_style_attribute_values(&source_fragment)? {
            if referenced == name {
                continue;
            }
            if !visited.contains(&referenced) {
                pending.push(referenced);
            }
        }
        dependencies.push(StyleDependency {
            name,
            xml: make_fragment_self_contained(&source_fragment, namespace_owner)?,
        });
    }
    Ok(dependencies)
}

fn collect_drawing_dependencies(
    source: &crate::core::OwnedPackage,
    content: &str,
    owner_xml: &str,
) -> Result<Vec<DrawingDependency>> {
    let styles_xml = source
        .has_file("styles.xml")?
        .then(|| package_xml(source, "styles.xml"))
        .transpose()?;
    let mut pending = collect_drawing_references(owner_xml)?;
    let mut visited = std::collections::BTreeSet::new();
    let mut dependencies = Vec::new();
    while let Some((kind, name)) = pending.pop() {
        if !visited.insert((kind, name.clone())) {
            continue;
        }
        let mut located_fragment = locate_drawing_dependency(content, kind, &name)?;
        let mut namespace_owner = content;
        if located_fragment.is_none()
            && let Some(package_styles) = styles_xml.as_deref()
        {
            located_fragment = locate_drawing_dependency(package_styles, kind, &name)?;
            namespace_owner = package_styles;
        }
        let source_fragment = located_fragment.ok_or_else(|| {
            Error::InvalidFormat(format!(
                "ODP transferred object has dangling {kind:?} drawing dependency '{name}'"
            ))
        })?;
        for referenced in collect_drawing_references(&source_fragment)? {
            if !visited.contains(&referenced) {
                pending.push(referenced);
            }
        }
        dependencies.push(DrawingDependency {
            kind,
            name,
            xml: make_fragment_self_contained(&source_fragment, namespace_owner)?,
        });
    }
    Ok(dependencies)
}

fn collect_drawing_references(xml: &str) -> Result<Vec<(DrawingDependencyKind, String)>> {
    let mut references = Vec::new();
    for kind in [
        DrawingDependencyKind::FillImage,
        DrawingDependencyKind::Gradient,
        DrawingDependencyKind::Hatch,
        DrawingDependencyKind::Opacity,
        DrawingDependencyKind::StrokeDash,
        DrawingDependencyKind::Marker,
    ] {
        let values = collect_attributes(xml, |resolved, local| {
            resolved_namespace(resolved) == Some(DRAW_NS)
                && kind.reference_attributes().contains(&local)
        })?;
        references.extend(values.into_iter().map(|name| (kind, name)));
    }
    references.sort();
    references.dedup();
    Ok(references)
}

fn locate_drawing_dependency(
    xml: &str,
    kind: DrawingDependencyKind,
    name: &str,
) -> Result<Option<String>> {
    let Some(span) = locate_named_element_local(xml, DRAW_NS, kind.element_local(), b"name", name)?
    else {
        return Ok(None);
    };
    xml.get(span.start..span.end)
        .map(str::to_string)
        .ok_or_else(|| Error::InvalidFormat("invalid ODP drawing dependency span".into()))
        .map(Some)
}

fn locate_style_fragment(xml: &str, name: &str) -> Result<Option<String>> {
    let mut span = locate_named_element_local(xml, STYLE_NS, b"style", b"name", name)?;
    if span.is_none() {
        span = locate_named_element_with_attribute(xml, NUMBER_NS, STYLE_NS, b"name", name)?;
    }
    if span.is_none() {
        span = locate_named_element_local_with_attribute(
            xml,
            TEXT_NS,
            b"list-style",
            STYLE_NS,
            b"name",
            name,
        )?;
    }
    let Some(found_span) = span else {
        return Ok(None);
    };
    xml.get(found_span.start..found_span.end)
        .map(str::to_string)
        .ok_or_else(|| Error::InvalidFormat("invalid ODP style dependency span".into()))
        .map(Some)
}

fn make_fragment_self_contained(fragment: &str, owner_xml: &str) -> Result<String> {
    materialize_namespace_declarations(fragment, namespace_declarations(owner_xml)?)
}

fn make_fragment_self_contained_at(
    fragment: &str,
    owner_xml: &str,
    start: usize,
) -> Result<String> {
    materialize_namespace_declarations(fragment, namespace_declarations_at(owner_xml, start)?)
}

fn materialize_namespace_declarations(
    fragment: &str,
    namespace_values: Vec<(String, String)>,
) -> Result<String> {
    let Some(insertion) = fragment.find(|character: char| {
        character.is_ascii_whitespace() || character == '>' || character == '/'
    }) else {
        return invalid("ODP transferred fragment has no complete root element");
    };
    let root_end = fragment.find('>').unwrap_or(fragment.len());
    let root_start = fragment
        .get(..root_end)
        .ok_or_else(|| Error::InvalidFormat("invalid ODP transferred fragment root span".into()))?;
    let mut declarations = String::new();
    for (qualified_name, uri) in namespace_values {
        if !root_start.contains(&format!("{qualified_name}=")) {
            declarations.push(' ');
            declarations.push_str(&qualified_name);
            declarations.push_str("=\"");
            declarations.push_str(&escape_xml(&uri));
            declarations.push('"');
        }
    }
    let mut output = fragment.to_string();
    output.insert_str(insertion, &declarations);
    Ok(output)
}

fn namespace_declarations_at(xml: &str, target_start: usize) -> Result<Vec<(String, String)>> {
    let mut reader = NsReader::from_str(xml);
    let mut buffer = Vec::new();
    let mut active = Vec::<Vec<(String, String)>>::new();
    loop {
        let start = usize::try_from(reader.buffer_position()).map_err(|cause| {
            Error::InvalidFormat(format!(
                "ODP namespace position does not fit usize: {cause}"
            ))
        })?;
        let event = reader.read_event_into(&mut buffer).map_err(|cause| {
            Error::InvalidFormat(format!("invalid ODP namespace-owner XML: {cause}"))
        })?;
        match event {
            Event::Start(element) => {
                let local = element_namespace_declarations(&reader, &element)?;
                if start == target_start {
                    return Ok(merged_namespace_declarations(&active, &local));
                }
                active.push(local);
                if active.len() > MAX_XML_DEPTH {
                    return invalid("ODP namespace owner exceeds the depth limit");
                }
            },
            Event::Empty(element) => {
                let local = element_namespace_declarations(&reader, &element)?;
                if start == target_start {
                    return Ok(merged_namespace_declarations(&active, &local));
                }
            },
            Event::End(_) => {
                active.pop().ok_or_else(|| {
                    Error::InvalidFormat("ODP namespace-owner depth underflow".into())
                })?;
            },
            Event::DocType(_) => return invalid("DTDs are not allowed in ODP namespace-owner XML"),
            Event::Eof => return invalid("ODP namespace target was not found in its owner XML"),
            Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::GeneralRef(_) => {},
        }
        buffer.clear();
    }
}

fn merged_namespace_declarations(
    active: &[Vec<(String, String)>],
    local: &[(String, String)],
) -> Vec<(String, String)> {
    let mut merged = std::collections::BTreeMap::new();
    for scope in active {
        for (name, uri) in scope {
            merged.insert(name.clone(), uri.clone());
        }
    }
    for (name, uri) in local {
        merged.insert(name.clone(), uri.clone());
    }
    merged.into_iter().collect()
}

fn element_namespace_declarations(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
) -> Result<Vec<(String, String)>> {
    let mut declarations = Vec::new();
    for raw_attribute in element.attributes() {
        let attribute = raw_attribute.map_err(|cause| {
            Error::InvalidFormat(format!("invalid ODP namespace declaration: {cause}"))
        })?;
        let qualified_name = attribute.key.as_ref();
        if qualified_name == b"xmlns" || qualified_name.starts_with(b"xmlns:") {
            let uri = attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                .map_err(|cause| {
                    Error::InvalidFormat(format!(
                        "invalid ODP namespace declaration value: {cause}"
                    ))
                })?;
            declarations.push((
                String::from_utf8(qualified_name.to_vec()).map_err(|cause| {
                    Error::InvalidFormat(format!("ODP namespace name is not UTF-8: {cause}"))
                })?,
                uri.into_owned(),
            ));
        }
    }
    Ok(declarations)
}

fn namespace_declarations(xml: &str) -> Result<Vec<(String, String)>> {
    let mut reader = NsReader::from_str(xml);
    let mut buffer = Vec::new();
    loop {
        let event = reader.read_event_into(&mut buffer).map_err(|cause| {
            Error::InvalidFormat(format!("invalid ODP namespace-owner XML: {cause}"))
        })?;
        match event {
            Event::Start(element) | Event::Empty(element) => {
                return element_namespace_declarations(&reader, &element);
            },
            Event::DocType(_) => return invalid("DTDs are not allowed in ODP namespace-owner XML"),
            Event::Eof => return invalid("ODP namespace-owner XML has no root element"),
            Event::End(_)
            | Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::GeneralRef(_) => {},
        }
        buffer.clear();
    }
}

fn collect_resource_dependencies(
    source: &crate::core::OwnedPackage,
    xml: &str,
    base_path: &str,
) -> Result<Vec<ResourceDependency>> {
    let hrefs = collect_attribute_values(xml, XLINK_NS, b"href")?;
    let package = source.package()?;
    let mut resources = Vec::new();
    for href in hrefs {
        if is_external_href(&href) {
            continue;
        }
        let path = resolve_package_href(base_path, &href)?;
        if !package.has_file(&path) {
            return invalid(format!(
                "ODP transferred object has dangling package resource '{href}'"
            ));
        }
        let media_type = package
            .manifest()
            .get_entry(&path)
            .map_or_else(String::new, |entry| entry.media_type.clone());
        resources.push(ResourceDependency {
            href,
            bytes: package.get_file(&path)?,
            path,
            media_type,
        });
    }
    Ok(resources)
}

fn is_external_href(href: &str) -> bool {
    href.is_empty() || is_linked_href(href)
}

fn resolve_package_href(base_path: &str, href: &str) -> Result<String> {
    let combined = base_path.rsplit_once('/').map_or_else(
        || href.to_string(),
        |(parent, _)| format!("{parent}/{href}"),
    );
    resolve_package_path(&combined)
}

pub(crate) fn apply(source: &crate::core::OwnedPackage, operation: &Operation) -> Result<Vec<u8>> {
    if let Operation::SpliceScene { changes } = operation {
        return crate::scene::apply_changes(source, changes)
            .map(|bytes| bytes.unwrap_or_else(|| source.as_bytes().to_vec()));
    }
    if let Operation::SetMetadata { metadata } = operation {
        return crate::authoring::metadata::apply(source, metadata)
            .map(|bytes| bytes.unwrap_or_else(|| source.as_bytes().to_vec()));
    }
    if let Operation::ReplaceTextBoxModels { replacements } = operation {
        return apply_text_box_model_replacements(source, replacements)
            .map(|(bytes, _changed)| bytes.unwrap_or_else(|| source.as_bytes().to_vec()));
    }
    let content = String::from_utf8(source.get_file("content.xml")?)
        .map_err(|cause| Error::InvalidFormat(format!("ODP content.xml is not UTF-8: {cause}")))?;
    let (updated, resources) = match operation {
        Operation::PutTable { page, name, table } => {
            (table.place(source, &content, *page, name)?, Vec::new())
        },
        Operation::AddObject {
            page,
            kind,
            name,
            xml,
        } => (add_object(&content, *page, *kind, name, xml)?, Vec::new()),
        Operation::ReplaceObject {
            kind,
            name,
            new_name,
            xml,
        } => (
            replace_object(&content, *kind, name, new_name, xml)?,
            Vec::new(),
        ),
        Operation::ReplaceTextBoxModels { .. }
        | Operation::SpliceScene { .. }
        | Operation::SetMetadata { .. } => {
            return invalid("ODP content dispatch reached an invalid internal state");
        },
        Operation::RemoveObject { kind, name } => {
            (remove_object(&content, *kind, name)?, Vec::new())
        },
        Operation::AddControl { page, control } => {
            (add_control(&content, *page, control)?, Vec::new())
        },
        Operation::ReplaceControl { name, control } => {
            (replace_control(&content, name, control)?, Vec::new())
        },
        Operation::ReplaceControlModel {
            name,
            new_name,
            declaration_xml,
            visual_xml,
        } => (
            replace_control_fragments(&content, name, new_name, declaration_xml, visual_xml)?,
            Vec::new(),
        ),
        Operation::RemoveControl { name } => (remove_control(&content, name)?, Vec::new()),
        Operation::TransferObject(transfer) => apply_object_transfer(source, &content, transfer)?,
        Operation::TransferControl(transfer) => apply_control_transfer(source, &content, transfer)?,
        Operation::AddResources { resources } => (
            content,
            validate_resource_additions(source, resources.clone())?,
        ),
    };
    if resources.is_empty() {
        crate::authoring::edit::validate_raw_preserved_xml_parts(source, source)?;
        return replace_content_xml(source, &updated);
    }
    let additions = resources
        .into_iter()
        .map(|resource| litchi_odf_common::package::Addition {
            path: resource.path,
            bytes: resource.bytes,
            media_type: resource.media_type,
        })
        .collect();
    rebuild_package(
        source,
        &updated,
        additions,
        Vec::new(),
        Vec::new(),
        Vec::new(),
    )
}

/// Apply one bounded text-box batch while preserving every unrelated package member.
///
/// `None` means every selected owner was an exact semantic no-op and the caller
/// must retain its existing shared package allocation.
pub(crate) fn apply_text_box_model_replacements(
    source: &crate::core::OwnedPackage,
    replacements: &[OwnedTextBoxModelReplacement],
) -> Result<(Option<Vec<u8>>, usize)> {
    let source_part = XmlSourcePart::load(source, "content.xml")?;
    let content = std::str::from_utf8(source_part.bytes()).map_err(|source| {
        Error::InvalidFormat(format!("ODP content.xml is not UTF-8: {source}"))
    })?;
    let staged = stage_text_box_model_replacements(content, replacements)?;
    let Some(updated) = staged.updated else {
        return Ok((None, 0));
    };
    let mut publication = XmlSplicePublication::new(source_part.clone());
    for (span, replacement) in staged.edits {
        let expected = content
            .as_bytes()
            .get(span.start..span.end)
            .ok_or_else(|| Error::InvalidFormat("invalid ODP text-box splice span".into()))?;
        publication.replace(
            source_part.checked_range(span.start..span.end, expected)?,
            AuthoredXmlFragment::markup(replacement.into_bytes())?,
        )?;
    }
    crate::authoring::edit::validate_raw_preserved_xml_parts(source, source)?;
    Ok((
        Some(replace_content_xml_spliced(source, &updated, publication)?),
        staged.changed,
    ))
}

pub(crate) fn verify_text_box_model_replacements(
    source: &crate::core::OwnedPackage,
    replacements: &[OwnedTextBoxModelReplacement],
) -> Result<()> {
    let source_part = XmlSourcePart::load(source, "content.xml")?;
    let content = std::str::from_utf8(source_part.bytes()).map_err(|source| {
        Error::InvalidFormat(format!("ODP content.xml is not UTF-8: {source}"))
    })?;
    let wanted_names = replacements
        .iter()
        .map(|replacement| replacement.model.name.as_str())
        .collect::<OrderedSet<_>>();
    let scan = scan_text_box_batch(content, &wanted_names)?;
    for replacement in replacements {
        let page = resolve_page_from_scan(&scan, &replacement.page)?;
        let key = (page, replacement.model.name.clone());
        let owner = unique_batch_owner(&scan, &key, "readback")?;
        let source_fragment = content
            .get(owner.span.start..owner.span.end)
            .ok_or_else(|| Error::InvalidFormat("invalid ODP text-box readback span".into()))?;
        let detached =
            materialize_namespace_declarations(source_fragment, owner.namespaces.clone())?;
        let actual = parse_text_box_model(page, detached)?;
        if actual != replacement.model {
            return invalid("ODP text-box batch readback differs from the staged model");
        }
    }
    Ok(())
}

struct BatchOwner {
    page: usize,
    name: String,
    span: Span,
    namespaces: Vec<(String, String)>,
    root_local: Vec<u8>,
    direct_children: usize,
    direct_text_boxes: usize,
    text_boxes: usize,
    protected: bool,
    processing_instruction: bool,
}

struct ActiveBatchOwner {
    page: usize,
    name: String,
    start: usize,
    depth: usize,
    qualified: Vec<u8>,
    namespaces: Vec<(String, String)>,
    root_local: Vec<u8>,
    direct_children: usize,
    direct_text_boxes: usize,
    text_boxes: usize,
    protected: bool,
    processing_instruction: bool,
}

struct BatchScan {
    page_count: usize,
    page_names: OrderedMap<String, Option<usize>>,
    named: OrderedSet<(usize, String)>,
    owners: OrderedMap<(usize, String), Option<BatchOwner>>,
}

struct ResolvedTextBoxEdit<'a> {
    owner: &'a BatchOwner,
    replacement: &'a OwnedTextBoxModelReplacement,
}

struct PlannedTextBoxEdit<'a> {
    span: Span,
    replacement: &'a str,
    changed: bool,
}

struct StagedTextBoxBatch {
    updated: Option<String>,
    edits: Vec<(Span, String)>,
    changed: usize,
}

fn stage_text_box_model_replacements(
    content: &str,
    replacements: &[OwnedTextBoxModelReplacement],
) -> Result<StagedTextBoxBatch> {
    if replacements.is_empty() {
        return Ok(StagedTextBoxBatch {
            updated: None,
            edits: Vec::new(),
            changed: 0,
        });
    }
    if replacements.len() > MAX_TEXT_BOX_MODEL_REPLACEMENTS {
        return invalid(format!(
            "ODP text-box replacement count exceeds {MAX_TEXT_BOX_MODEL_REPLACEMENTS}"
        ));
    }
    let mut wanted_names = OrderedSet::new();
    let mut replacement_xml_bytes = 0usize;
    for replacement in replacements {
        validate_name(replacement.name.clone(), "text-box selector")?;
        validate_name(replacement.model.name.clone(), "text-box replacement")?;
        replacement_xml_bytes = replacement_xml_bytes
            .checked_add(replacement.model.xml.len())
            .ok_or_else(|| Error::InvalidFormat("ODP text-box batch size overflow".into()))?;
        if replacement_xml_bytes > MAX_CONTENT_XML_BYTES {
            return invalid("ODP text-box batch replacement XML exceeds 128 MiB");
        }
        wanted_names.insert(replacement.name.as_str());
        wanted_names.insert(replacement.model.name.as_str());
    }

    let scan = scan_text_box_batch(content, &wanted_names)?;
    let mut selected = OrderedSet::new();
    let mut destination_names = OrderedSet::new();
    let mut resolved = Vec::new();
    resolved
        .try_reserve_exact(replacements.len())
        .map_err(|source| Error::Allocation {
            resource: "ODP text-box batch edit plan",
            source,
        })?;

    for replacement in replacements {
        let page = resolve_page_from_scan(&scan, &replacement.page)?;
        if replacement.model.page != page {
            return invalid("ODP text-box replacement model belongs to a different page");
        }
        if !selected.insert((page, replacement.name.clone())) {
            return invalid("ODP text-box batch contains a duplicate selector");
        }
        if !destination_names.insert((page, replacement.model.name.clone())) {
            return invalid("ODP text-box batch contains duplicate destination names");
        }
        let key = (page, replacement.name.clone());
        let owner = unique_batch_owner(&scan, &key, "selector")?;
        resolved.push(ResolvedTextBoxEdit { owner, replacement });
    }

    for edit in &resolved {
        let page = edit.owner.page;
        let target = (page, edit.replacement.model.name.clone());
        if scan.named.contains(&target) && !selected.contains(&target) {
            return invalid(format!(
                "ODP text-box destination name '{}' collides on page {page}",
                edit.replacement.model.name
            ));
        }
    }

    resolved.sort_unstable_by_key(|edit| (edit.owner.span.start, edit.owner.span.end));
    for pair in resolved.windows(2) {
        if pair[0].owner.span.end > pair[1].owner.span.start {
            return invalid("ODP text-box batch selections overlap");
        }
    }

    let mut plans = Vec::new();
    plans
        .try_reserve_exact(replacements.len())
        .map_err(|source| Error::Allocation {
            resource: "ODP text-box batch validated plan",
            source,
        })?;
    for edit in resolved {
        let owner = edit.owner;
        let replacement = edit.replacement;
        let source_fragment = content
            .get(owner.span.start..owner.span.end)
            .ok_or_else(|| Error::InvalidFormat("invalid ODP text-box source span".into()))?;
        let detached =
            materialize_namespace_declarations(source_fragment, owner.namespaces.clone())?;
        let current = parse_text_box_model(owner.page, detached)?;
        let changed = current != replacement.model;
        if changed {
            if owner.root_local.as_slice() != b"frame"
                || owner.direct_children != 1
                || owner.direct_text_boxes != 1
                || owner.text_boxes != 1
            {
                return invalid("ODP text-box batch requires a canonical direct draw:frame owner");
            }
            let replacement_has_pi = validate_canonical_text_box_fragment(
                replacement.model.xml(),
                replacement.model.name(),
            )?;
            if owner.protected {
                return invalid("ODP text-box batch refuses a protected drawing owner");
            }
            if owner.processing_instruction || replacement_has_pi {
                return invalid(
                    "ODP text-box batch cannot prove lossless mutation around processing instructions",
                );
            }
        }
        plans.push(PlannedTextBoxEdit {
            span: owner.span,
            replacement: replacement.model.xml(),
            changed,
        });
    }
    let changed = plans.iter().filter(|plan| plan.changed).count();
    if changed == 0 {
        return Ok(StagedTextBoxBatch {
            updated: None,
            edits: Vec::new(),
            changed: 0,
        });
    }
    let updated = apply_text_box_plans(content, &plans)?;
    let edits = plans
        .into_iter()
        .filter(|plan| plan.changed)
        .map(|plan| (plan.span, plan.replacement.to_string()))
        .collect();
    Ok(StagedTextBoxBatch {
        updated: Some(updated),
        edits,
        changed,
    })
}

fn apply_text_box_plans(content: &str, plans: &[PlannedTextBoxEdit<'_>]) -> Result<String> {
    let mut removed = 0usize;
    let mut added = 0usize;
    for plan in plans.iter().filter(|plan| plan.changed) {
        removed = removed
            .checked_add(plan.span.end - plan.span.start)
            .ok_or_else(|| {
                Error::InvalidFormat("ODP text-box removed-byte count overflow".into())
            })?;
        added = added
            .checked_add(plan.replacement.len())
            .ok_or_else(|| Error::InvalidFormat("ODP text-box added-byte count overflow".into()))?;
    }
    let capacity = content
        .len()
        .checked_sub(removed)
        .and_then(|size| size.checked_add(added))
        .ok_or_else(|| Error::InvalidFormat("ODP text-box output size overflow".into()))?;
    if capacity > MAX_CONTENT_XML_BYTES {
        return invalid("ODP text-box batch output exceeds 128 MiB");
    }
    let mut output = String::new();
    output
        .try_reserve_exact(capacity)
        .map_err(|source| Error::Allocation {
            resource: "ODP text-box batch output",
            source,
        })?;
    let mut cursor = 0usize;
    for plan in plans.iter().filter(|plan| plan.changed) {
        if plan.span.start < cursor || plan.span.end > content.len() {
            return invalid("ODP text-box batch source range is invalid");
        }
        output.push_str(&content[cursor..plan.span.start]);
        output.push_str(plan.replacement);
        cursor = plan.span.end;
    }
    output.push_str(&content[cursor..]);
    debug_assert_eq!(output.len(), capacity);
    Ok(output)
}

fn resolve_page_from_scan(scan: &BatchScan, selector: &OwnedPageSelector) -> Result<usize> {
    match selector {
        OwnedPageSelector::Index(index) if *index < scan.page_count => Ok(*index),
        OwnedPageSelector::Index(_) => invalid("ODP text-box page index is out of bounds"),
        OwnedPageSelector::Name(name) => match scan.page_names.get(name) {
            Some(Some(index)) => Ok(*index),
            Some(None) => invalid("ODP text-box page name is ambiguous"),
            None => invalid("ODP text-box page name did not match"),
        },
    }
}

fn unique_batch_owner<'a>(
    scan: &'a BatchScan,
    key: &(usize, String),
    context: &str,
) -> Result<&'a BatchOwner> {
    match scan.owners.get(key) {
        Some(Some(owner)) => Ok(owner),
        Some(None) => invalid(format!(
            "ODP text-box batch {context} '{}' is ambiguous on page {}",
            key.1, key.0
        )),
        None => invalid(format!(
            "ODP text-box batch {context} '{}' did not match page {}",
            key.1, key.0
        )),
    }
}

fn scan_text_box_batch(content: &str, wanted_names: &OrderedSet<&str>) -> Result<BatchScan> {
    if content.len() > MAX_CONTENT_XML_BYTES {
        return invalid("ODP content.xml exceeds the 128 MiB text-box batch limit");
    }
    let mut reader = NsReader::from_str(content);
    reader.config_mut().check_end_names = true;
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut events = 0usize;
    let mut namespace_stack = Vec::<Vec<(String, String)>>::new();
    let mut protection_stack = Vec::<bool>::new();
    let mut page_count = 0usize;
    let mut page_names = OrderedMap::new();
    let mut named_owner_count = 0usize;
    let mut named = OrderedSet::new();
    let mut owners = OrderedMap::new();
    let mut current_page: Option<(usize, usize, Vec<u8>)> = None;
    let mut active = Vec::<ActiveBatchOwner>::new();

    loop {
        events = events
            .checked_add(1)
            .ok_or_else(|| Error::InvalidFormat("ODP text-box scan event overflow".into()))?;
        if events > MAX_SCAN_EVENTS {
            return invalid("ODP text-box scan exceeds one million XML events");
        }
        let start = usize::try_from(reader.buffer_position()).map_err(|source| {
            Error::InvalidFormat(format!(
                "ODP text-box position does not fit usize: {source}"
            ))
        })?;
        let (resolved, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|source| Error::InvalidFormat(format!("invalid ODP content XML: {source}")))?;
        let namespace = resolved_namespace(&resolved).map(<[u8]>::to_vec);
        drop(resolved);
        let end = usize::try_from(reader.buffer_position()).map_err(|source| {
            Error::InvalidFormat(format!(
                "ODP text-box position does not fit usize: {source}"
            ))
        })?;

        match event {
            Event::Start(element) => {
                let local = element.local_name().as_ref().to_vec();
                account_batch_child(&mut active, depth, namespace.as_deref(), &local)?;
                let local_namespaces = element_namespace_declarations(&reader, &element)?;
                let protected = effective_batch_protection(
                    &reader,
                    &element,
                    namespace.as_deref(),
                    protection_stack.last().copied().unwrap_or(false),
                )?;
                if namespace.as_deref() == Some(DRAW_NS) && local.as_slice() == b"page" {
                    if current_page.is_some() {
                        return invalid("ODP text-box batch found nested presentation pages");
                    }
                    if page_count >= MAX_CHILDREN {
                        return invalid("ODP text-box batch exceeds the page limit");
                    }
                    let page = page_count;
                    page_count += 1;
                    let name = read_attribute(&reader, &element, DRAW_NS, b"name")?;
                    record_batch_page_name(&mut page_names, name, page);
                    current_page = Some((page, depth, element.name().as_ref().to_vec()));
                } else if let Some((page, _, _)) = current_page.as_ref()
                    && namespace.as_deref() == Some(DRAW_NS)
                    && let Some(name) = read_attribute(&reader, &element, DRAW_NS, b"name")?
                {
                    if named_owner_count >= MAX_CHILDREN {
                        return invalid("ODP text-box batch exceeds the named-owner limit");
                    }
                    named_owner_count += 1;
                    named.insert((*page, name.clone()));
                    if wanted_names.contains(name.as_str()) {
                        active.push(ActiveBatchOwner {
                            page: *page,
                            name,
                            start,
                            depth,
                            qualified: element.name().as_ref().to_vec(),
                            namespaces: merged_namespace_declarations(
                                &namespace_stack,
                                &local_namespaces,
                            ),
                            root_local: local,
                            direct_children: 0,
                            direct_text_boxes: 0,
                            text_boxes: 0,
                            protected,
                            processing_instruction: false,
                        });
                    }
                }
                namespace_stack.push(local_namespaces);
                protection_stack.push(protected);
                depth = depth
                    .checked_add(1)
                    .ok_or_else(|| Error::InvalidFormat("ODP text-box depth overflow".into()))?;
                if depth > MAX_XML_DEPTH {
                    return invalid("ODP text-box batch exceeds the XML depth limit");
                }
            },
            Event::Empty(element) => {
                let local = element.local_name().as_ref().to_vec();
                account_batch_child(&mut active, depth, namespace.as_deref(), &local)?;
                let local_namespaces = element_namespace_declarations(&reader, &element)?;
                let protected = effective_batch_protection(
                    &reader,
                    &element,
                    namespace.as_deref(),
                    protection_stack.last().copied().unwrap_or(false),
                )?;
                if namespace.as_deref() == Some(DRAW_NS) && local.as_slice() == b"page" {
                    if current_page.is_some() {
                        return invalid("ODP text-box batch found nested presentation pages");
                    }
                    if page_count >= MAX_CHILDREN {
                        return invalid("ODP text-box batch exceeds the page limit");
                    }
                    let page = page_count;
                    page_count += 1;
                    let name = read_attribute(&reader, &element, DRAW_NS, b"name")?;
                    record_batch_page_name(&mut page_names, name, page);
                } else if let Some((page, _, _)) = current_page.as_ref()
                    && namespace.as_deref() == Some(DRAW_NS)
                    && let Some(name) = read_attribute(&reader, &element, DRAW_NS, b"name")?
                {
                    if named_owner_count >= MAX_CHILDREN {
                        return invalid("ODP text-box batch exceeds the named-owner limit");
                    }
                    named_owner_count += 1;
                    named.insert((*page, name.clone()));
                    if wanted_names.contains(name.as_str()) {
                        record_batch_owner(
                            &mut owners,
                            BatchOwner {
                                page: *page,
                                name,
                                span: Span { start, end },
                                namespaces: merged_namespace_declarations(
                                    &namespace_stack,
                                    &local_namespaces,
                                ),
                                root_local: local,
                                direct_children: 0,
                                direct_text_boxes: 0,
                                text_boxes: 0,
                                protected,
                                processing_instruction: false,
                            },
                        );
                    }
                }
            },
            Event::End(element) => {
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| Error::InvalidFormat("ODP text-box depth underflow".into()))?;
                while active.last().is_some_and(|owner| owner.depth == depth) {
                    let owner = active.pop().ok_or_else(|| {
                        Error::InvalidFormat("ODP text-box owner state disappeared".into())
                    })?;
                    if owner.qualified.as_slice() != element.name().as_ref() {
                        return invalid("ODP text-box owner end tag does not match");
                    }
                    record_batch_owner(
                        &mut owners,
                        BatchOwner {
                            page: owner.page,
                            name: owner.name,
                            span: Span {
                                start: owner.start,
                                end,
                            },
                            namespaces: owner.namespaces,
                            root_local: owner.root_local,
                            direct_children: owner.direct_children,
                            direct_text_boxes: owner.direct_text_boxes,
                            text_boxes: owner.text_boxes,
                            protected: owner.protected,
                            processing_instruction: owner.processing_instruction,
                        },
                    );
                }
                if current_page
                    .as_ref()
                    .is_some_and(|(_, page_depth, qualified)| {
                        *page_depth == depth && qualified.as_slice() == element.name().as_ref()
                    })
                {
                    current_page = None;
                }
                namespace_stack.pop().ok_or_else(|| {
                    Error::InvalidFormat("ODP text-box namespace depth underflow".into())
                })?;
                protection_stack.pop().ok_or_else(|| {
                    Error::InvalidFormat("ODP text-box protection depth underflow".into())
                })?;
            },
            Event::PI(_) => {
                for owner in &mut active {
                    owner.processing_instruction = true;
                }
            },
            Event::DocType(_) => return invalid("DTDs are not allowed in ODP text-box batches"),
            Event::Eof => break,
            Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::GeneralRef(_) => {},
        }
        buffer.clear();
    }
    if depth != 0
        || !namespace_stack.is_empty()
        || !protection_stack.is_empty()
        || current_page.is_some()
        || !active.is_empty()
    {
        return invalid("ODP text-box batch source XML is unterminated");
    }
    Ok(BatchScan {
        page_count,
        page_names,
        named,
        owners,
    })
}

fn effective_batch_protection(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    namespace: Option<&[u8]>,
    inherited: bool,
) -> Result<bool> {
    if inherited || namespace != Some(DRAW_NS) {
        return Ok(inherited);
    }
    Ok(read_attribute(reader, element, DRAW_NS, b"protect")?
        .is_some_and(|value| !value.trim().is_empty()))
}

fn record_batch_page_name(
    page_names: &mut OrderedMap<String, Option<usize>>,
    name: Option<String>,
    page: usize,
) {
    if let Some(name) = name {
        page_names
            .entry(name)
            .and_modify(|resolution| *resolution = None)
            .or_insert(Some(page));
    }
}

fn record_batch_owner(
    owners: &mut OrderedMap<(usize, String), Option<BatchOwner>>,
    owner: BatchOwner,
) {
    let key = (owner.page, owner.name.clone());
    owners
        .entry(key)
        .and_modify(|resolution| *resolution = None)
        .or_insert(Some(owner));
}

fn account_batch_child(
    active: &mut [ActiveBatchOwner],
    depth: usize,
    namespace: Option<&[u8]>,
    local: &[u8],
) -> Result<()> {
    for owner in active {
        if depth == owner.depth + 1 {
            owner.direct_children = owner
                .direct_children
                .checked_add(1)
                .ok_or_else(|| Error::InvalidFormat("ODP direct-child count overflow".into()))?;
            if namespace == Some(DRAW_NS) && local == b"text-box" {
                owner.direct_text_boxes =
                    owner.direct_text_boxes.checked_add(1).ok_or_else(|| {
                        Error::InvalidFormat("ODP direct text-box count overflow".into())
                    })?;
            }
        }
        if depth > owner.depth && namespace == Some(DRAW_NS) && local == b"text-box" {
            owner.text_boxes = owner
                .text_boxes
                .checked_add(1)
                .ok_or_else(|| Error::InvalidFormat("ODP text-box count overflow".into()))?;
        }
    }
    Ok(())
}

/// Where fragment validation stands relative to the replacement `draw:frame`.
///
/// ```text
/// Prolog --named draw:frame start tag--> Open
/// Open   --root end tag--> Closed
/// Closed --start tag--> error (one named draw:frame)
/// Prolog | Closed --non-whitespace text or CDATA--> error
/// ```
///
/// An empty element at depth zero and a DOCTYPE are refused in every phase;
/// a declaration, a comment, a processing instruction and an entity
/// reference are accepted in every phase. The end of input is accepted only
/// in `Closed`.
#[derive(Clone, Copy, PartialEq, Eq)]
enum FragmentRootPhase {
    Prolog,
    Open,
    Closed,
}

fn validate_canonical_text_box_fragment(xml: &str, expected_name: &str) -> Result<bool> {
    if xml.len() > MAX_TEXT_BYTES {
        return invalid("ODP source-backed text-box XML exceeds 16 MiB");
    }
    let mut reader = NsReader::from_str(xml);
    reader.config_mut().check_end_names = true;
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut phase = FragmentRootPhase::Prolog;
    let mut direct_children = 0usize;
    let mut direct_text_boxes = 0usize;
    let mut text_boxes = 0usize;
    let mut processing_instruction = false;
    loop {
        let (resolved, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|source| {
                Error::InvalidFormat(format!("invalid ODP text-box replacement XML: {source}"))
            })?;
        let namespace = resolved_namespace(&resolved).map(<[u8]>::to_vec);
        drop(resolved);
        match event {
            Event::Start(element) => {
                if depth == 0 {
                    if phase != FragmentRootPhase::Prolog
                        || namespace.as_deref() != Some(DRAW_NS)
                        || element.local_name().as_ref() != b"frame"
                        || read_attribute(&reader, &element, DRAW_NS, b"name")?.as_deref()
                            != Some(expected_name)
                    {
                        return invalid("ODP text-box replacement must be one named draw:frame");
                    }
                    phase = FragmentRootPhase::Open;
                } else {
                    if depth == 1 {
                        direct_children = direct_children.checked_add(1).ok_or_else(|| {
                            Error::InvalidFormat("ODP replacement child count overflow".into())
                        })?;
                        if namespace.as_deref() == Some(DRAW_NS)
                            && element.local_name().as_ref() == b"text-box"
                        {
                            direct_text_boxes += 1;
                        }
                    }
                    if namespace.as_deref() == Some(DRAW_NS)
                        && element.local_name().as_ref() == b"text-box"
                    {
                        text_boxes += 1;
                    }
                }
                depth = depth.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormat("ODP replacement XML depth overflow".into())
                })?;
                if depth > MAX_XML_DEPTH {
                    return invalid("ODP replacement XML exceeds the depth limit");
                }
            },
            Event::Empty(element) => {
                if depth == 0 {
                    return invalid("ODP text-box replacement frame cannot be empty");
                }
                if depth == 1 {
                    direct_children = direct_children.checked_add(1).ok_or_else(|| {
                        Error::InvalidFormat("ODP replacement child count overflow".into())
                    })?;
                    if namespace.as_deref() == Some(DRAW_NS)
                        && element.local_name().as_ref() == b"text-box"
                    {
                        direct_text_boxes += 1;
                    }
                }
                if namespace.as_deref() == Some(DRAW_NS)
                    && element.local_name().as_ref() == b"text-box"
                {
                    text_boxes += 1;
                }
            },
            Event::End(_) => {
                depth = depth.checked_sub(1).ok_or_else(|| {
                    Error::InvalidFormat("ODP replacement XML depth underflow".into())
                })?;
                if depth == 0 {
                    phase = FragmentRootPhase::Closed;
                }
            },
            Event::Text(value) if depth == 0 && !value.iter().all(u8::is_ascii_whitespace) => {
                return invalid("ODP text-box replacement has text outside its root");
            },
            Event::CData(_) if depth == 0 => {
                return invalid("ODP text-box replacement has CDATA outside its root");
            },
            Event::PI(_) => processing_instruction = true,
            Event::DocType(_) => return invalid("DTDs are not allowed in ODP text-box models"),
            Event::Eof => break,
            Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::GeneralRef(_) => {},
        }
        buffer.clear();
    }
    let root_complete = match phase {
        FragmentRootPhase::Prolog | FragmentRootPhase::Open => false,
        FragmentRootPhase::Closed => true,
    };
    if !root_complete
        || depth != 0
        || direct_children != 1
        || direct_text_boxes != 1
        || text_boxes != 1
    {
        return invalid("ODP text-box replacement is not a canonical direct text box");
    }
    Ok(processing_instruction)
}

fn apply_object_transfer(
    destination: &crate::core::OwnedPackage,
    content: &str,
    transfer: &TransferObject,
) -> Result<(String, Vec<ResourceDependency>)> {
    if locate_named_drawing(content, &transfer.destination_name)?.is_some() {
        return invalid(format!(
            "ODP destination content object name '{}' already exists",
            transfer.destination_name
        ));
    }
    let style_names = plan_style_names(destination, content, &transfer.styles)?;
    let drawing_names = plan_drawing_names(destination, content, &transfer.drawing_dependencies)?;
    let mut object_xml = rewrite_known_attributes(
        &transfer.xml,
        &[(
            transfer.source_name.clone(),
            transfer.destination_name.clone(),
        )],
        &["draw:name", "table:name"],
    );
    object_xml = rewrite_known_attributes(
        &object_xml,
        &style_names,
        &[
            "draw:style-name",
            "draw:text-style-name",
            "text:style-name",
            "table:style-name",
            "table:default-cell-style-name",
            "presentation:style-name",
        ],
    );
    object_xml = rewrite_drawing_references(&object_xml, &drawing_names);
    let resource_remap =
        remap_resources(destination, &object_xml, &transfer.resources, "content.xml")?;
    object_xml = resource_remap.xml;
    let mut dependency_fragments = rewrite_style_fragments(
        &transfer.styles,
        &style_names,
        &drawing_names,
        &resource_remap.values,
    );
    dependency_fragments.push_str(&rewrite_drawing_fragments(
        &transfer.drawing_dependencies,
        &drawing_names,
        &resource_remap.values,
    ));
    let styled_content = inject_automatic_styles(content, &dependency_fragments)?;
    let updated = add_object(
        &styled_content,
        transfer.page,
        transfer.kind,
        &transfer.destination_name,
        &object_xml,
    )?;
    Ok((updated, resource_remap.resources))
}

fn apply_control_transfer(
    destination: &crate::core::OwnedPackage,
    content: &str,
    transfer: &TransferControl,
) -> Result<(String, Vec<ResourceDependency>)> {
    if locate_named_drawing(content, &transfer.destination_name)?.is_some()
        || locate_form_declaration(content, &transfer.destination_name)?.is_some()
    {
        return invalid(format!(
            "ODP destination form control name '{}' already exists",
            transfer.destination_name
        ));
    }
    let names = [(
        transfer.source_name.clone(),
        transfer.destination_name.clone(),
    )];
    let style_names = plan_style_names(destination, content, &transfer.styles)?;
    let drawing_names = plan_drawing_names(destination, content, &transfer.drawing_dependencies)?;
    let visual_xml = rewrite_drawing_references(
        &rewrite_known_attributes(
            &rewrite_known_attributes(&transfer.visual_xml, &names, &["draw:name", "draw:control"]),
            &style_names,
            &[
                "draw:style-name",
                "draw:text-style-name",
                "text:style-name",
                "table:style-name",
                "table:default-cell-style-name",
                "presentation:style-name",
            ],
        ),
        &drawing_names,
    );
    let declaration_xml =
        rewrite_known_attributes(&transfer.declaration_xml, &names, &["form:id", "form:name"]);
    let combined = format!("{declaration_xml}{visual_xml}");
    let remap = remap_resources(destination, &combined, &transfer.resources, "content.xml")?;
    let remapped_declaration =
        rewrite_known_attributes(&declaration_xml, &remap.values, &["xlink:href"]);
    let remapped_visual = rewrite_known_attributes(&visual_xml, &remap.values, &["xlink:href"]);
    let mut dependency_fragments = rewrite_style_fragments(
        &transfer.styles,
        &style_names,
        &drawing_names,
        &remap.values,
    );
    dependency_fragments.push_str(&rewrite_drawing_fragments(
        &transfer.drawing_dependencies,
        &drawing_names,
        &remap.values,
    ));
    let styled_content = inject_automatic_styles(content, &dependency_fragments)?;
    let updated = add_control_fragments(
        &styled_content,
        transfer.page,
        &transfer.destination_name,
        &remapped_declaration,
        &remapped_visual,
    )?;
    Ok((updated, remap.resources))
}

fn plan_style_names(
    destination: &crate::core::OwnedPackage,
    content: &str,
    dependencies: &[StyleDependency],
) -> Result<Vec<(String, String)>> {
    let styles_xml = destination
        .has_file("styles.xml")?
        .then(|| package_xml(destination, "styles.xml"))
        .transpose()?;
    let mut reserved_names = std::collections::BTreeSet::new();
    let mut names = Vec::new();
    for dependency in dependencies {
        let exists_in_styles = styles_xml
            .as_deref()
            .map(|package_styles| locate_style_fragment(package_styles, &dependency.name))
            .transpose()?
            .flatten()
            .is_some();
        let destination_name = if locate_style_fragment(content, &dependency.name)?.is_some()
            || exists_in_styles
            || reserved_names.contains(&dependency.name)
        {
            fresh_style_name(
                content,
                styles_xml.as_deref(),
                &dependency.name,
                &reserved_names,
            )?
        } else {
            dependency.name.clone()
        };
        reserved_names.insert(destination_name.clone());
        names.push((dependency.name.clone(), destination_name));
    }
    Ok(names)
}

fn rewrite_style_fragments(
    dependencies: &[StyleDependency],
    style_names: &[(String, String)],
    drawing_names: &[(DrawingDependencyKind, String, String)],
    resource_names: &[(String, String)],
) -> String {
    let mut fragments = String::new();
    for dependency in dependencies {
        let mut fragment = rewrite_known_attributes(
            &dependency.xml,
            style_names,
            &[
                "style:name",
                "style:parent-style-name",
                "style:next-style-name",
                "style:data-style-name",
                "style:list-style-name",
                "style:percentage-data-style-name",
                "draw:style-name",
                "draw:text-style-name",
                "text:style-name",
                "table:style-name",
                "table:default-cell-style-name",
                "presentation:style-name",
            ],
        );
        fragment = rewrite_drawing_references(&fragment, drawing_names);
        fragment = rewrite_known_attributes(&fragment, resource_names, &["xlink:href"]);
        fragments.push_str(&fragment);
    }
    fragments
}

fn plan_drawing_names(
    destination: &crate::core::OwnedPackage,
    content: &str,
    dependencies: &[DrawingDependency],
) -> Result<Vec<(DrawingDependencyKind, String, String)>> {
    let styles_xml = destination
        .has_file("styles.xml")?
        .then(|| package_xml(destination, "styles.xml"))
        .transpose()?;
    let mut reserved = std::collections::BTreeSet::new();
    let mut names = Vec::new();
    for dependency in dependencies {
        let exists_in_styles = styles_xml
            .as_deref()
            .map(|package_styles| {
                locate_drawing_dependency(package_styles, dependency.kind, &dependency.name)
            })
            .transpose()?
            .flatten()
            .is_some();
        let destination_name =
            if locate_drawing_dependency(content, dependency.kind, &dependency.name)?.is_some()
                || exists_in_styles
                || reserved.contains(&(dependency.kind, dependency.name.clone()))
            {
                fresh_drawing_name(
                    content,
                    styles_xml.as_deref(),
                    dependency.kind,
                    &dependency.name,
                    &reserved,
                )?
            } else {
                dependency.name.clone()
            };
        reserved.insert((dependency.kind, destination_name.clone()));
        names.push((dependency.kind, dependency.name.clone(), destination_name));
    }
    Ok(names)
}

fn fresh_drawing_name(
    content: &str,
    styles_xml: Option<&str>,
    kind: DrawingDependencyKind,
    requested: &str,
    reserved: &std::collections::BTreeSet<(DrawingDependencyKind, String)>,
) -> Result<String> {
    for index in 1..=100_000usize {
        let candidate = format!("{requested}_litchi_{index}");
        let exists_in_styles = styles_xml
            .map(|package_styles| locate_drawing_dependency(package_styles, kind, &candidate))
            .transpose()?
            .flatten()
            .is_some();
        if !reserved.contains(&(kind, candidate.clone()))
            && locate_drawing_dependency(content, kind, &candidate)?.is_none()
            && !exists_in_styles
        {
            return Ok(candidate);
        }
    }
    invalid("ODP drawing-resource collision remapping exhausted its bounded namespace")
}

fn rewrite_drawing_references(
    xml: &str,
    names: &[(DrawingDependencyKind, String, String)],
) -> String {
    let mut output = xml.to_string();
    for (kind, source, destination) in names {
        output = rewrite_known_attributes(
            &output,
            &[(source.clone(), destination.clone())],
            kind.qualified_reference_attributes(),
        );
    }
    output
}

fn rewrite_drawing_fragments(
    dependencies: &[DrawingDependency],
    names: &[(DrawingDependencyKind, String, String)],
    resource_names: &[(String, String)],
) -> String {
    let mut fragments = String::new();
    for dependency in dependencies {
        let own_name = names
            .iter()
            .filter(|(kind, _, _)| *kind == dependency.kind)
            .map(|(_, source, destination)| (source.clone(), destination.clone()))
            .collect::<Vec<_>>();
        let mut fragment = rewrite_known_attributes(&dependency.xml, &own_name, &["draw:name"]);
        fragment = rewrite_drawing_references(&fragment, names);
        fragment = rewrite_known_attributes(&fragment, resource_names, &["xlink:href"]);
        fragments.push_str(&fragment);
    }
    fragments
}

fn add_object(
    content: &str,
    page: usize,
    kind: ObjectKind,
    name: &str,
    xml: &str,
) -> Result<String> {
    if locate_object(content, kind, name)?.is_some()
        || locate_named_drawing(content, name)?.is_some()
    {
        return invalid(format!("ODP content object name '{name}' already exists"));
    }
    let pages = crate::charts::locate_pages(content)?;
    let selected_page = pages
        .get(page)
        .ok_or_else(|| Error::InvalidFormat("ODP content page selector is out of bounds".into()))?;
    splice(content, selected_page.end, selected_page.end, xml)
}

fn replace_object(
    content: &str,
    kind: ObjectKind,
    name: &str,
    new_name: &str,
    xml: &str,
) -> Result<String> {
    let span = locate_object(content, kind, name)?.ok_or_else(|| {
        Error::InvalidFormat(format!("ODP content object '{name}' was not found"))
    })?;
    if name != new_name && locate_named_drawing(content, new_name)?.is_some() {
        return invalid(format!(
            "ODP replacement content object name '{new_name}' already exists"
        ));
    }
    splice(content, span.start, span.end, xml)
}

fn remove_object(content: &str, kind: ObjectKind, name: &str) -> Result<String> {
    let span = locate_object(content, kind, name)?.ok_or_else(|| {
        Error::InvalidFormat(format!("ODP content object '{name}' was not found"))
    })?;
    splice(content, span.start, span.end, "")
}

fn add_control(content: &str, page: usize, control: &FormControl) -> Result<String> {
    if locate_named_drawing(content, control.name())?.is_some()
        || locate_form_declaration(content, control.name())?.is_some()
    {
        return invalid(format!(
            "ODP form control name '{}' already exists",
            control.name()
        ));
    }
    let pages = crate::charts::locate_pages(content)?;
    let page_site = pages
        .get(page)
        .ok_or_else(|| Error::InvalidFormat("ODP form page selector is out of bounds".into()))?
        .end;
    let form_xml = format!(
        "<form:form xmlns:form=\"urn:oasis:names:tc:opendocument:xmlns:form:1.0\" form:name=\"{}-form\">{}</form:form>",
        escape_xml(control.name()),
        control.declaration_xml()?
    );
    let mut edits = vec![(page_site, page_site, control.visual_xml())];
    match locate_forms_site(content)? {
        FormsSite::Content(end) => edits.push((end, end, form_xml)),
        FormsSite::Empty {
            start,
            end,
            name_end,
        } => edits.push((
            start,
            end,
            format!("{}>{}</office:forms>", &content[start..name_end], form_xml),
        )),
        FormsSite::Missing(position) => edits.push((
            position,
            position,
            format!("<office:forms>{form_xml}</office:forms>"),
        )),
    }
    apply_edits(content, edits)
}

fn add_control_fragments(
    content: &str,
    page: usize,
    name: &str,
    declaration_xml: &str,
    visual_xml: &str,
) -> Result<String> {
    let pages = crate::charts::locate_pages(content)?;
    let page_site = pages
        .get(page)
        .ok_or_else(|| Error::InvalidFormat("ODP form page selector is out of bounds".into()))?
        .end;
    let form_xml = format!(
        "<form:form xmlns:form=\"urn:oasis:names:tc:opendocument:xmlns:form:1.0\" form:name=\"{}-form\">{declaration_xml}</form:form>",
        escape_xml(name)
    );
    let mut edits = vec![(page_site, page_site, visual_xml.to_string())];
    match locate_forms_site(content)? {
        FormsSite::Content(end) => edits.push((end, end, form_xml)),
        FormsSite::Empty {
            start,
            end,
            name_end,
        } => edits.push((
            start,
            end,
            format!("{}>{}</office:forms>", &content[start..name_end], form_xml),
        )),
        FormsSite::Missing(position) => edits.push((
            position,
            position,
            format!("<office:forms>{form_xml}</office:forms>"),
        )),
    }
    apply_edits(content, edits)
}

fn fresh_style_name(
    content: &str,
    styles_xml: Option<&str>,
    requested: &str,
    reserved: &std::collections::BTreeSet<String>,
) -> Result<String> {
    for index in 1..=100_000usize {
        let candidate = format!("{requested}_litchi_{index}");
        let exists_in_styles = styles_xml
            .map(|package_styles| locate_style_fragment(package_styles, &candidate))
            .transpose()?
            .flatten()
            .is_some();
        if !reserved.contains(&candidate)
            && locate_style_fragment(content, &candidate)?.is_none()
            && !exists_in_styles
        {
            return Ok(candidate);
        }
    }
    invalid("ODP style collision remapping exhausted its bounded namespace")
}

fn remap_resources(
    destination: &crate::core::OwnedPackage,
    xml: &str,
    dependencies: &[ResourceDependency],
    destination_base: &str,
) -> Result<ResourceRemap> {
    let package = destination.package()?;
    let mut reserved = destination
        .files()?
        .into_iter()
        .collect::<std::collections::BTreeSet<_>>();
    let mut assigned_paths = std::collections::BTreeMap::<String, String>::new();
    let mut values = Vec::new();
    let mut resources = Vec::new();
    for dependency in dependencies {
        if let Some(destination_path) = assigned_paths.get(&dependency.path) {
            values.push((
                dependency.href.clone(),
                relative_package_href(destination_base, destination_path),
            ));
            continue;
        }
        let mut destination_path = dependency.path.clone();
        if package.has_file(&destination_path) {
            if package.get_file(&destination_path)? == dependency.bytes {
                values.push((
                    dependency.href.clone(),
                    relative_package_href(destination_base, &destination_path),
                ));
                assigned_paths.insert(dependency.path.clone(), destination_path);
                continue;
            }
            destination_path = fresh_resource_path(&dependency.path, &reserved)?;
        }
        reserved.insert(destination_path.clone());
        assigned_paths.insert(dependency.path.clone(), destination_path.clone());
        values.push((
            dependency.href.clone(),
            relative_package_href(destination_base, &destination_path),
        ));
        resources.push(ResourceDependency {
            href: dependency.href.clone(),
            path: destination_path,
            bytes: dependency.bytes.clone(),
            media_type: dependency.media_type.clone(),
        });
    }
    Ok(ResourceRemap {
        xml: rewrite_known_attributes(xml, &values, &["xlink:href"]),
        resources,
        values,
    })
}

fn validate_resource_additions(
    destination: &crate::core::OwnedPackage,
    resources: Vec<ResourceDependency>,
) -> Result<Vec<ResourceDependency>> {
    let package = destination.package()?;
    let mut additions = Vec::new();
    for resource in resources {
        if package.has_file(&resource.path) {
            if package.get_file(&resource.path)? != resource.bytes {
                return invalid(format!(
                    "ODP transferred resource path '{}' collided during replay",
                    resource.path
                ));
            }
            continue;
        }
        additions.push(resource);
    }
    Ok(additions)
}

fn fresh_resource_path(
    requested: &str,
    reserved: &std::collections::BTreeSet<String>,
) -> Result<String> {
    let (parent, file_name) = requested.rsplit_once('/').unwrap_or(("", requested));
    let (stem, extension) = file_name.rsplit_once('.').unwrap_or((file_name, ""));
    for index in 1..=100_000usize {
        let remapped_file = if extension.is_empty() {
            format!("{stem}_litchi_{index}")
        } else {
            format!("{stem}_litchi_{index}.{extension}")
        };
        let candidate = if parent.is_empty() {
            remapped_file
        } else {
            format!("{parent}/{remapped_file}")
        };
        if !reserved.contains(&candidate) {
            return Ok(candidate);
        }
    }
    invalid("ODP resource collision remapping exhausted its bounded namespace")
}

fn relative_package_href(base_path: &str, target_path: &str) -> String {
    let base_depth = base_path
        .rsplit_once('/')
        .map_or(0, |(parent, _)| parent.split('/').count());
    let mut output = "../".repeat(base_depth);
    output.push_str(target_path);
    output
}

fn inject_automatic_styles(content: &str, fragments: &str) -> Result<String> {
    if fragments.is_empty() {
        return Ok(content.to_string());
    }
    if let Some(position) = content.rfind("</office:automatic-styles>") {
        return splice(content, position, position, fragments);
    }
    if let Some(position) = content.find("<office:automatic-styles/>") {
        let end = position + "<office:automatic-styles/>".len();
        return splice(
            content,
            position,
            end,
            &format!("<office:automatic-styles>{fragments}</office:automatic-styles>"),
        );
    }
    Err(Error::Refused(litchi_core::edit::Refusal::new(
        litchi_core::edit::RefusalKind::UnsupportedOperation,
        "odp.content",
        "ODP content has no transferable automatic-style owner",
    )))
}

fn rewrite_known_attributes(
    xml: &str,
    replacements: &[(String, String)],
    qualified_names: &[&str],
) -> String {
    let mut output = xml.to_string();
    for (source, destination) in replacements {
        let escaped_source = escape_xml(source);
        let escaped_destination = escape_xml(destination);
        for qualified_name in qualified_names {
            for quote in ['"', '\''] {
                let needle = format!("{qualified_name}={quote}{escaped_source}{quote}");
                let replacement = format!("{qualified_name}={quote}{escaped_destination}{quote}");
                output = output.replace(&needle, &replacement);
            }
        }
    }
    output
}

fn replace_control(content: &str, name: &str, control: &FormControl) -> Result<String> {
    if name != control.name()
        && (locate_named_drawing(content, control.name())?.is_some()
            || locate_form_declaration(content, control.name())?.is_some())
    {
        return invalid(format!(
            "ODP replacement form control name '{}' already exists",
            control.name()
        ));
    }
    let visual = locate_named_drawing(content, name)?
        .ok_or_else(|| Error::InvalidFormat(format!("ODP form control '{name}' was not found")))?;
    let declaration = locate_form_declaration(content, name)?.ok_or_else(|| {
        Error::InvalidFormat(format!(
            "ODP form control declaration '{name}' was not found"
        ))
    })?;
    apply_edits(
        content,
        vec![
            (visual.start, visual.end, control.visual_xml()),
            (
                declaration.start,
                declaration.end,
                control.declaration_xml()?,
            ),
        ],
    )
}

fn replace_control_fragments(
    content: &str,
    name: &str,
    new_name: &str,
    declaration_xml: &str,
    visual_xml: &str,
) -> Result<String> {
    if name != new_name
        && (locate_named_drawing(content, new_name)?.is_some()
            || locate_form_declaration(content, new_name)?.is_some())
    {
        return invalid(format!(
            "ODP replacement form control name '{new_name}' already exists"
        ));
    }
    let visual = locate_named_drawing(content, name)?
        .ok_or_else(|| Error::InvalidFormat(format!("ODP form control '{name}' was not found")))?;
    let declaration = locate_form_declaration(content, name)?.ok_or_else(|| {
        Error::InvalidFormat(format!(
            "ODP form control declaration '{name}' was not found"
        ))
    })?;
    apply_edits(
        content,
        vec![
            (visual.start, visual.end, visual_xml.to_string()),
            (
                declaration.start,
                declaration.end,
                declaration_xml.to_string(),
            ),
        ],
    )
}

fn remove_control(content: &str, name: &str) -> Result<String> {
    let visual = locate_named_drawing(content, name)?
        .ok_or_else(|| Error::InvalidFormat(format!("ODP form control '{name}' was not found")))?;
    let declaration = locate_form_declaration(content, name)?.ok_or_else(|| {
        Error::InvalidFormat(format!(
            "ODP form control declaration '{name}' was not found"
        ))
    })?;
    apply_edits(
        content,
        vec![
            (visual.start, visual.end, String::new()),
            (declaration.start, declaration.end, String::new()),
        ],
    )
}

fn apply_edits(content: &str, mut edits: Vec<(usize, usize, String)>) -> Result<String> {
    edits.sort_unstable_by_key(|edit| Reverse(edit.0));
    let mut output = content.to_string();
    for (start, end, replacement) in edits {
        output = splice(&output, start, end, &replacement)?;
    }
    Ok(output)
}

fn locate_object(content: &str, kind: ObjectKind, name: &str) -> Result<Option<Span>> {
    let Some(frame) = locate_named_drawing(content, name)? else {
        return Ok(None);
    };
    let source_fragment = content
        .get(frame.start..frame.end)
        .ok_or_else(|| Error::InvalidFormat("invalid ODP content object span".into()))?;
    let fragment = make_fragment_self_contained_at(source_fragment, content, frame.start)?;
    let (namespace, local) = match kind {
        ObjectKind::TextBox => (DRAW_NS, b"text-box".as_slice()),
        ObjectKind::Table => (
            b"urn:oasis:names:tc:opendocument:xmlns:table:1.0".as_slice(),
            b"table".as_slice(),
        ),
    };
    Ok(contains_element(&fragment, namespace, local)?.then_some(frame))
}

fn contains_element(content: &str, namespace: &[u8], local: &[u8]) -> Result<bool> {
    let mut reader = NsReader::from_str(content);
    let mut buffer = Vec::new();
    loop {
        let (resolved, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|error| Error::InvalidFormat(format!("invalid ODP object XML: {error}")))?;
        let matches = resolved_namespace(&resolved) == Some(namespace);
        match event {
            Event::Start(element) | Event::Empty(element)
                if matches && element.local_name().as_ref() == local =>
            {
                return Ok(true);
            },
            Event::DocType(_) => return invalid("DTDs are not allowed in ODP object XML"),
            Event::Eof => return Ok(false),
            Event::Start(_)
            | Event::Empty(_)
            | Event::End(_)
            | Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::GeneralRef(_) => {},
        }
        buffer.clear();
    }
}

fn locate_named_drawing(content: &str, name: &str) -> Result<Option<Span>> {
    locate_named_element(content, DRAW_NS, b"name", name)
}

fn locate_form_declaration(content: &str, name: &str) -> Result<Option<Span>> {
    locate_named_element(content, FORM_NS, b"id", name)
}

fn locate_named_element(
    content: &str,
    namespace: &[u8],
    attribute: &[u8],
    expected: &str,
) -> Result<Option<Span>> {
    locate_named_element_impl(content, namespace, None, namespace, attribute, expected)
}

fn locate_named_element_local(
    content: &str,
    namespace: &[u8],
    element_local: &[u8],
    attribute: &[u8],
    expected: &str,
) -> Result<Option<Span>> {
    locate_named_element_impl(
        content,
        namespace,
        Some(element_local),
        namespace,
        attribute,
        expected,
    )
}

fn locate_named_element_with_attribute(
    content: &str,
    element_namespace: &[u8],
    attribute_namespace: &[u8],
    attribute: &[u8],
    expected: &str,
) -> Result<Option<Span>> {
    locate_named_element_impl(
        content,
        element_namespace,
        None,
        attribute_namespace,
        attribute,
        expected,
    )
}

fn locate_named_element_local_with_attribute(
    content: &str,
    element_namespace: &[u8],
    element_local: &[u8],
    attribute_namespace: &[u8],
    attribute: &[u8],
    expected: &str,
) -> Result<Option<Span>> {
    locate_named_element_impl(
        content,
        element_namespace,
        Some(element_local),
        attribute_namespace,
        attribute,
        expected,
    )
}

fn locate_named_element_impl(
    content: &str,
    element_namespace: &[u8],
    element_local: Option<&[u8]>,
    attribute_namespace: &[u8],
    attribute: &[u8],
    expected: &str,
) -> Result<Option<Span>> {
    let mut reader = NsReader::from_str(content);
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut active: Option<(usize, usize, Vec<u8>)> = None;
    let mut found = None;
    loop {
        let start = usize::try_from(reader.buffer_position()).map_err(|error| {
            Error::InvalidFormat(format!("ODP XML position does not fit usize: {error}"))
        })?;
        let (resolved, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|error| Error::InvalidFormat(format!("invalid ODP content XML: {error}")))?;
        let namespace_matches = resolved_namespace(&resolved) == Some(element_namespace);
        drop(resolved);
        let end = usize::try_from(reader.buffer_position()).map_err(|error| {
            Error::InvalidFormat(format!("ODP XML position does not fit usize: {error}"))
        })?;
        match event {
            Event::Start(element) => {
                if namespace_matches
                    && element_local.is_none_or(|local| element.local_name().as_ref() == local)
                    && read_attribute(&reader, &element, attribute_namespace, attribute)?.as_deref()
                        == Some(expected)
                {
                    if active.is_some() || found.is_some() {
                        return invalid(format!("ODP object selector '{expected}' is ambiguous"));
                    }
                    active = Some((depth, start, element.name().as_ref().to_vec()));
                }
                depth = depth
                    .checked_add(1)
                    .ok_or_else(|| Error::InvalidFormat("ODP XML depth overflow".into()))?;
                if depth > MAX_XML_DEPTH {
                    return invalid("ODP content XML exceeds the depth limit");
                }
            },
            Event::Empty(element) => {
                if namespace_matches
                    && element_local.is_none_or(|local| element.local_name().as_ref() == local)
                    && read_attribute(&reader, &element, attribute_namespace, attribute)?.as_deref()
                        == Some(expected)
                {
                    if active.is_some() || found.is_some() {
                        return invalid(format!("ODP object selector '{expected}' is ambiguous"));
                    }
                    found = Some(Span { start, end });
                }
            },
            Event::End(element) => {
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| Error::InvalidFormat("ODP XML depth underflow".into()))?;
                if active.as_ref().is_some_and(|(active_depth, _, qualified)| {
                    *active_depth == depth && qualified.as_slice() == element.name().as_ref()
                }) {
                    let (_, active_start, _) = active.take().ok_or_else(|| {
                        Error::InvalidFormat("ODP object scan state disappeared".into())
                    })?;
                    found = Some(Span {
                        start: active_start,
                        end,
                    });
                }
            },
            Event::DocType(_) => return invalid("DTDs are not allowed in ODP content XML"),
            Event::Eof => break,
            Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::GeneralRef(_) => {},
        }
        buffer.clear();
    }
    if active.is_some() || depth != 0 {
        return invalid(format!(
            "unterminated ODP content XML while selecting '{expected}' (depth {depth}, active {})",
            active.is_some()
        ));
    }
    Ok(found)
}

fn locate_forms_site(content: &str) -> Result<FormsSite> {
    let mut reader = NsReader::from_str(content);
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut forms_depth = None;
    let mut presentation_start = None;
    loop {
        let start = usize::try_from(reader.buffer_position()).map_err(|error| {
            Error::InvalidFormat(format!("ODP XML position does not fit usize: {error}"))
        })?;
        let (resolved, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|error| Error::InvalidFormat(format!("invalid ODP content XML: {error}")))?;
        let namespace = resolved_namespace(&resolved).map(<[u8]>::to_vec);
        drop(resolved);
        let end = usize::try_from(reader.buffer_position()).map_err(|error| {
            Error::InvalidFormat(format!("ODP XML position does not fit usize: {error}"))
        })?;
        match event {
            Event::Start(element) => {
                if namespace.as_deref() == Some(OFFICE_NS)
                    && element.local_name().as_ref() == b"presentation"
                {
                    presentation_start = Some(end);
                } else if namespace.as_deref() == Some(OFFICE_NS)
                    && element.local_name().as_ref() == b"forms"
                {
                    if forms_depth.is_some() {
                        return invalid("ODP content contains nested office:forms");
                    }
                    forms_depth = Some(depth);
                }
                depth = depth
                    .checked_add(1)
                    .ok_or_else(|| Error::InvalidFormat("ODP XML depth overflow".into()))?;
            },
            Event::Empty(element)
                if namespace.as_deref() == Some(OFFICE_NS)
                    && element.local_name().as_ref() == b"forms" =>
            {
                let name_end = start
                    .checked_add(element.name().as_ref().len())
                    .and_then(|value| value.checked_add(1))
                    .ok_or_else(|| Error::InvalidFormat("ODP forms span overflow".into()))?;
                return Ok(FormsSite::Empty {
                    start,
                    end,
                    name_end,
                });
            },
            Event::End(element) => {
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| Error::InvalidFormat("ODP XML depth underflow".into()))?;
                if namespace.as_deref() == Some(OFFICE_NS)
                    && element.local_name().as_ref() == b"forms"
                    && forms_depth == Some(depth)
                {
                    return Ok(FormsSite::Content(start));
                }
            },
            Event::DocType(_) => return invalid("DTDs are not allowed in ODP content XML"),
            Event::Eof => break,
            Event::Empty(_)
            | Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::GeneralRef(_) => {},
        }
        if depth > MAX_XML_DEPTH {
            return invalid("ODP content XML exceeds the depth limit");
        }
        buffer.clear();
    }
    presentation_start
        .map(FormsSite::Missing)
        .ok_or_else(|| Error::InvalidFormat("ODP content has no office:presentation".into()))
}

fn collect_attribute_values(xml: &str, namespace: &[u8], local_name: &[u8]) -> Result<Vec<String>> {
    collect_attributes(xml, |resolved, local| {
        resolved_namespace(resolved) == Some(namespace) && local == local_name
    })
}

fn collect_style_attribute_values(xml: &str) -> Result<Vec<String>> {
    collect_attributes(xml, |_resolved, local| local.ends_with(b"style-name"))
}

fn collect_attributes(
    xml: &str,
    mut selected: impl FnMut(&ResolveResult<'_>, &[u8]) -> bool,
) -> Result<Vec<String>> {
    let mut reader = NsReader::from_str(xml);
    let mut buffer = Vec::new();
    let mut values = Vec::new();
    loop {
        let (_, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|cause| {
                Error::InvalidFormat(format!("invalid ODP dependency XML: {cause}"))
            })?;
        match event {
            Event::Start(element) | Event::Empty(element) => {
                for raw_attribute in element.attributes() {
                    let attribute = raw_attribute.map_err(|cause| {
                        Error::InvalidFormat(format!("invalid ODP dependency attribute: {cause}"))
                    })?;
                    let (resolved, local) = reader.resolver().resolve_attribute(attribute.key);
                    if selected(&resolved, local.as_ref()) {
                        let value = attribute
                            .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                            .map_err(|cause| {
                                Error::InvalidFormat(format!(
                                    "invalid ODP dependency attribute value: {cause}"
                                ))
                            })?;
                        values.push(value.into_owned());
                    }
                }
            },
            Event::DocType(_) => return invalid("DTDs are not allowed in ODP dependency XML"),
            Event::Eof => break,
            Event::End(_)
            | Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::GeneralRef(_) => {},
        }
        buffer.clear();
    }
    values.sort();
    values.dedup();
    Ok(values)
}

fn read_attribute(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    namespace: &[u8],
    local_name: &[u8],
) -> Result<Option<String>> {
    for attribute_result in element.attributes() {
        let parsed_attribute = attribute_result
            .map_err(|error| Error::InvalidFormat(format!("invalid ODP XML attribute: {error}")))?;
        let (resolved, local) = reader.resolver().resolve_attribute(parsed_attribute.key);
        if resolved_namespace(&resolved) == Some(namespace) && local.as_ref() == local_name {
            let decoded_value = parsed_attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                .map_err(|error| {
                    Error::InvalidFormat(format!("invalid escaped ODP attribute: {error}"))
                })?;
            return Ok(Some(decoded_value.into_owned()));
        }
    }
    Ok(None)
}

fn resolved_namespace<'a>(resolved: &'a ResolveResult<'a>) -> Option<&'a [u8]> {
    match resolved {
        ResolveResult::Bound(Namespace(namespace)) => Some(*namespace),
        ResolveResult::Unbound | ResolveResult::Unknown(_) => None,
    }
}

#[cfg(test)]
mod envelope_matrix_tests {
    use super::*;

    /// Runs `run` over the XML envelope orderings built around one root element
    /// and compares each `label => outcome` line with the frozen expectation.
    fn assert_envelope_matrix(
        open: &str,
        close: &str,
        empty: &str,
        expected: &[&str],
        run: impl Fn(&str) -> String,
    ) {
        const DECL: &str = r#"<?xml version="1.0" encoding="UTF-8"?>"#;
        let doc = format!("{open}{close}");
        let rows = [
            ("empty input", String::new()),
            ("whitespace only", " \n".to_owned()),
            ("declaration only", DECL.to_owned()),
            ("empty-element root", empty.to_owned()),
            ("start and end root", doc.clone()),
            ("declaration then root", format!("{DECL}{doc}")),
            ("declaration, whitespace, root", format!("{DECL}\n{doc}")),
            ("root then whitespace", format!("{doc}\n ")),
            ("root then comment", format!("{doc}<!--c-->")),
            ("root then PI", format!("{doc}<?pi x?>")),
            ("root then text", format!("{doc}text")),
            ("root then second root", format!("{doc}{doc}")),
            (
                "root then foreign start",
                format!("{doc}<foreign></foreign>"),
            ),
            ("root then foreign empty", format!("{doc}<foreign/>")),
            (
                "empty-element root then second root",
                format!("{empty}{doc}"),
            ),
            ("empty-element root then text", format!("{empty}text")),
            ("declaration after root", format!("{doc}{DECL}")),
            ("two declarations", format!("{DECL}{DECL}{doc}")),
            ("comment before declaration", format!("<!--c-->{DECL}{doc}")),
            ("comment before root", format!("<!--c-->{doc}")),
            ("PI before root", format!("<?pi x?>{doc}")),
            ("text before root", format!("text{doc}")),
            ("whitespace before declaration", format!(" {DECL}{doc}")),
            ("unterminated root", open.to_owned()),
            ("stray end tag", format!("{doc}</stray>")),
            ("DOCTYPE", format!("{DECL}<!DOCTYPE r>{doc}")),
            ("DOCTYPE after root", format!("{doc}<!DOCTYPE r>")),
            ("top-level CDATA", format!("<![CDATA[x]]>{doc}")),
            ("CDATA after root", format!("{doc}<![CDATA[x]]>")),
            ("entity reference before root", format!("&amp;{doc}")),
            ("entity reference after root", format!("{doc}&amp;")),
        ];
        let actual: Vec<String> = rows
            .iter()
            .map(|(label, xml)| format!("{label} => {}", run(xml)))
            .collect();
        let listing: Vec<String> = actual.iter().map(|line| format!("{line:?},")).collect();
        assert!(
            actual
                .iter()
                .map(String::as_str)
                .eq(expected.iter().copied()),
            "actual envelope matrix:\n{}",
            listing.join("\n")
        );
    }

    #[test]
    fn text_box_fragment_envelope_matrix() {
        let root = "draw:frame xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" draw:name=\"n\"";
        assert_envelope_matrix(
            &format!("<{root}><draw:text-box></draw:text-box>"),
            "</draw:frame>",
            &format!("<{root}/>"),
            &[
                "empty input => InvalidFormat(\"ODP text-box replacement is not a canonical direct text box\")",
                "whitespace only => InvalidFormat(\"ODP text-box replacement is not a canonical direct text box\")",
                "declaration only => InvalidFormat(\"ODP text-box replacement is not a canonical direct text box\")",
                "empty-element root => InvalidFormat(\"ODP text-box replacement frame cannot be empty\")",
                "start and end root => Ok(processing_instruction=false)",
                "declaration then root => Ok(processing_instruction=false)",
                "declaration, whitespace, root => Ok(processing_instruction=false)",
                "root then whitespace => Ok(processing_instruction=false)",
                "root then comment => Ok(processing_instruction=false)",
                "root then PI => Ok(processing_instruction=true)",
                "root then text => InvalidFormat(\"ODP text-box replacement has text outside its root\")",
                "root then second root => InvalidFormat(\"ODP text-box replacement must be one named draw:frame\")",
                "root then foreign start => InvalidFormat(\"ODP text-box replacement must be one named draw:frame\")",
                "root then foreign empty => InvalidFormat(\"ODP text-box replacement frame cannot be empty\")",
                "empty-element root then second root => InvalidFormat(\"ODP text-box replacement frame cannot be empty\")",
                "empty-element root then text => InvalidFormat(\"ODP text-box replacement frame cannot be empty\")",
                "declaration after root => Ok(processing_instruction=false)",
                "two declarations => Ok(processing_instruction=false)",
                "comment before declaration => Ok(processing_instruction=false)",
                "comment before root => Ok(processing_instruction=false)",
                "PI before root => Ok(processing_instruction=true)",
                "text before root => InvalidFormat(\"ODP text-box replacement has text outside its root\")",
                "whitespace before declaration => Ok(processing_instruction=false)",
                "unterminated root => InvalidFormat(\"ODP text-box replacement is not a canonical direct text box\")",
                "stray end tag => InvalidFormat(\"invalid ODP text-box replacement XML: ill-formed document: close tag `</stray>` does not match any open tag\")",
                "DOCTYPE => InvalidFormat(\"DTDs are not allowed in ODP text-box models\")",
                "DOCTYPE after root => InvalidFormat(\"DTDs are not allowed in ODP text-box models\")",
                "top-level CDATA => InvalidFormat(\"ODP text-box replacement has CDATA outside its root\")",
                "CDATA after root => InvalidFormat(\"ODP text-box replacement has CDATA outside its root\")",
                "entity reference before root => Ok(processing_instruction=false)",
                "entity reference after root => Ok(processing_instruction=false)",
            ],
            |xml| match validate_canonical_text_box_fragment(xml, "n") {
                Ok(value) => format!("Ok(processing_instruction={value})"),
                Err(error) => format!("{error:?}"),
            },
        );
    }
}
