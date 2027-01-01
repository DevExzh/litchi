//! Publishing a Word composition as an OpenDocument Text package.

mod body;
mod equations;
mod fields;
mod lists;
mod meta;
mod sections;
mod styles;
mod tables;

use std::collections::{BTreeSet, HashMap, HashSet};
use std::fmt::Write as _;

use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder, Story};
use crate::shared::odf::names::{AutoStyles, Names};
use crate::shared::odf::package::{self, Kind, StylesXml};
use crate::shared::odf::xml::{escaped, push_escaped};
use crate::word::loss::Ledger;
use crate::word::model::*;
use litchi_core::FileFormat;

pub(in crate::word) fn write(
    doc: &Document,
    extra: &CompositionResources,
    rec: &mut Recorder<'_>,
) -> Result<Vec<u8>> {
    let bytes = package_bytes(doc, extra, rec)?;
    super::audit::verify(doc, &bytes, rec)?;
    Ok(bytes)
}

fn package_bytes(
    doc: &Document,
    extra: &CompositionResources,
    rec: &mut Recorder<'_>,
) -> Result<Vec<u8>> {
    let mut w = Writer::new(doc, extra, rec);
    let mut shell = StylesXml::default();
    w.prepare_media()?;
    w.named_styles(&mut shell.styles)?;
    w.list_styles(&mut shell.styles)?;
    w.master_pages(&mut shell)?;
    // Master-page styles belong to styles.xml. Body styles belong to content.xml.
    shell.automatic_styles.push_str(&w.automatic_xml());
    w.auto = AutoStyles::new("A");
    let mut body = String::new();
    w.main_story(&mut body)?;
    w.check_references()?;
    w.lost.report(w.rec)?;
    w.prepend_changes(&mut body, doc.settings.track_revisions);
    if extra.latent_styles.is_some() {
        w.rec.degraded(
            Category::Styles,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    let mut faces = std::collections::BTreeMap::new();
    for face in extra.font_faces.iter() {
        if face.panose().is_some() || face.alt().is_some() || face.charset().is_some() {
            w.rec.degraded(
                Category::Fonts,
                Location::Document,
                Reason::NotRepresentable,
            )?;
        }
        w.fonts.insert(face.name().to_owned());
        faces.insert(face.name(), face);
    }
    for font in &w.fonts {
        use litchi_docx::font::{Family, Pitch};
        let mut hints = String::new();
        if let Some(face) = faces.get(font.as_str()) {
            if let Some(family) = match face.family() {
                Some(Family::Roman) => Some("roman"),
                Some(Family::Modern) => Some("modern"),
                Some(Family::Swiss) => Some("swiss"),
                Some(Family::Script) => Some("script"),
                Some(Family::Decorative) => Some("decorative"),
                _ => None,
            } {
                attr(&mut hints, "style:font-family-generic", family);
            }
            match face.pitch() {
                Some(Pitch::Fixed) => attr(&mut hints, "style:font-pitch", "fixed"),
                Some(Pitch::Variable) => attr(&mut hints, "style:font-pitch", "variable"),
                _ => {},
            }
        }
        if symbol_font(font)
            || faces.get(font.as_str()).is_some_and(
                |face| matches!(face.charset(), Some(charset) if charset.legacy_code() == 2),
            )
        {
            attr(&mut hints, "style:font-charset", "x-symbol");
        }
        let font = escaped(font);
        let _ = write!(
            shell.font_faces,
            "<style:font-face style:name=\"{font}\" svg:font-family=\"{font}\"{hints}/>"
        );
    }
    let content = package::content_xml(Kind::Text, &shell.font_faces, &w.automatic_xml(), &body);
    drop(body);
    let metadata = meta::document_meta(doc, w.rec)?;
    let options = w.rec.options();
    package::write(Kind::Text, options, |pkg| {
        pkg.add_xml("content.xml", content.as_bytes())?;
        pkg.add_xml("styles.xml", shell.to_xml().as_bytes())?;
        pkg.add_xml("meta.xml", metadata.as_bytes())?;
        if !doc.endnotes.is_empty() {
            pkg.add_xml("settings.xml", ENDNOTE_SETTINGS.as_bytes())?;
        }
        for (i, math) in w.equations.iter().enumerate() {
            let path = format!("Formula{}/", i + 1);
            pkg.writer()
                .add_manifest_directory(&path, litchi_odf_common::constants::ODF_FORMULA)
                .map_err(|e| crate::Error::write(FileFormat::Odt, e))?;
            pkg.add_xml(&format!("{path}content.xml"), math.as_bytes())?;
        }
        for (index, image) in w.media.iter().enumerate() {
            if let Some(image) = image {
                pkg.add_media(
                    &image.path(extra.picture_crops.media_index(index)),
                    &image.bytes,
                    image.mime,
                )?;
            }
        }
        Ok(())
    })
}

/// Word sets endnotes directly after the text; LibreOffice otherwise gives
/// them pages of their own. The setting is application-specific, so other
/// consumers ignore it; the configuration set name is a QName in the `ooo`
/// namespace.
const ENDNOTE_SETTINGS: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8"?>"#,
    r#"<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
    r#"xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" "#,
    r#"xmlns:ooo="http://openoffice.org/2004/office" office:version="1.3">"#,
    r#"<office:settings><config:config-item-set config:name="ooo:configuration-settings">"#,
    r#"<config:config-item config:name="ContinuousEndnotes" config:type="boolean">true</config:config-item>"#,
    r#"</config:config-item-set></office:settings></office:document-settings>"#,
);

struct Media<'d> {
    ext: &'static str,
    mime: &'static str,
    bytes: std::borrow::Cow<'d, [u8]>,
}

impl Media<'_> {
    fn path(&self, index: usize) -> String {
        format!("Pictures/Image{}.{}", index + 1, self.ext)
    }
}

#[derive(Clone, Hash, Eq, PartialEq)]
struct Automatic {
    family: &'static str,
    attrs: String,
    properties: String,
}

struct Writer<'d, 'r, 'o> {
    doc: &'d Document,
    extra: &'d CompositionResources,
    rec: &'r mut Recorder<'o>,
    names: Names,
    named: Vec<String>,
    default_paragraph: Option<usize>,
    list_names: Vec<String>,
    masters: Vec<String>,
    auto: AutoStyles<Automatic>,
    fonts: BTreeSet<String>,
    media: Vec<Option<Media<'d>>>,
    image_sizes: HashMap<usize, Option<[f64; 2]>>,
    /// Open bookmarks by id; `None` for a repeated copy left unwritten.
    bookmarks: HashMap<u32, Option<String>>,
    bookmark_names: HashSet<String>,
    notes: HashSet<(Story, usize)>,
    comments: HashSet<usize>,
    /// Annotations written with a range still to close.
    open_annotations: HashSet<usize>,
    equations: Vec<String>,
    changes: String,
    change_id: usize,
    list_id: usize,
    /// The last list written for each instance. The next one in the same
    /// story continues its numbers, also from one table cell to another.
    lists: HashMap<(Story, usize), usize>,
    /// Formatting ODF does not hold.
    lost: Ledger,
    table_id: usize,
    toc_id: usize,
    paragraph_counts: HashMap<Story, usize>,
}

impl<'d, 'r, 'o> Writer<'d, 'r, 'o> {
    fn new(doc: &'d Document, extra: &'d CompositionResources, rec: &'r mut Recorder<'o>) -> Self {
        let mut names = Names::new();
        let named = doc.styles.iter().map(|s| names.named(&s.id)).collect();
        let list_names = doc
            .numbering
            .instances
            .iter()
            .map(|_| names.automatic("List"))
            .collect();
        let masters = doc
            .sections
            .iter()
            .map(|_| names.automatic("Master"))
            .collect();
        Self {
            doc,
            extra,
            rec,
            names,
            named,
            default_paragraph: doc
                .styles
                .iter()
                .position(|s| s.is_default && s.kind == StyleKind::Paragraph),
            list_names,
            masters,
            auto: AutoStyles::new("A"),
            fonts: BTreeSet::new(),
            media: Vec::new(),
            image_sizes: HashMap::new(),
            bookmarks: HashMap::new(),
            bookmark_names: HashSet::new(),
            notes: HashSet::new(),
            comments: HashSet::new(),
            open_annotations: HashSet::new(),
            equations: Vec::new(),
            changes: String::new(),
            change_id: 0,
            list_id: 0,
            lists: HashMap::new(),
            lost: Ledger::default(),
            table_id: 0,
            toc_id: 0,
            paragraph_counts: HashMap::new(),
        }
    }

    fn optional_style(
        &mut self,
        family: &'static str,
        parent: Option<usize>,
        mut attrs: String,
        properties: String,
    ) -> String {
        let parent_name = parent.and_then(|i| self.named.get(i));
        if attrs.is_empty() && properties.is_empty() {
            return parent_name.cloned().unwrap_or_default();
        }
        if let Some(parent) = parent_name {
            attr(&mut attrs, "style:parent-style-name", parent);
        }
        self.auto
            .name(
                &Automatic {
                    family,
                    attrs,
                    properties,
                },
                &mut self.names,
            )
            .to_owned()
    }

    fn automatic_xml(&self) -> String {
        let mut xml = String::new();
        for (style, name) in self.auto.iter() {
            let _ = write!(
                xml,
                "<style:style style:name=\"{name}\" style:family=\"{}\"{}>{}</style:style>",
                style.family, style.attrs, style.properties
            );
        }
        xml
    }

    fn loss(&mut self, category: Category, loc: Location) -> Result<()> {
        self.rec.degraded(category, loc, Reason::Approximated)
    }

    /// Repeated story references can expand one source header into many page
    /// masters. Stop assembling a part as soon as it exceeds its reopen limit.
    fn check_part_size(&self, length: usize) -> Result<()> {
        let maximum = self
            .rec
            .options()
            .reopen_limits
            .max_entry_bytes
            .min(litchi_odf_common::SourceLimits::MAXIMUM.max_entry_bytes());
        let observed = length as u64;
        if observed > maximum {
            return Err(crate::Error::write(
                FileFormat::Odt,
                litchi_odf_common::Error::Limit {
                    kind: litchi_odf_common::SourceLimitKind::EntryBytes.into(),
                    observed,
                    maximum,
                },
            ));
        }
        Ok(())
    }

    fn prepend_changes(&mut self, xml: &mut String, tracking: bool) {
        if tracking || !self.changes.is_empty() {
            let changes = std::mem::take(&mut self.changes);
            xml.insert_str(0,&format!("<text:tracked-changes text:track-changes=\"{tracking}\">{changes}</text:tracked-changes>"));
        }
    }

    fn prepare_media(&mut self) -> Result<()> {
        for (index, image) in self.doc.images.iter().enumerate() {
            if self.extra.picture_crops.resolve(index).0 != index {
                self.media.push(None);
                continue;
            }
            let location = Location::Image { index };
            let info = match image.kind {
                ImageKind::Png => ("png", "image/png"),
                ImageKind::Jpeg => ("jpg", "image/jpeg"),
                ImageKind::Gif => ("gif", "image/gif"),
                ImageKind::Bmp => ("bmp", "image/bmp"),
                ImageKind::Tiff => ("tif", "image/tiff"),
                ImageKind::Emf => ("emf", "image/x-emf"),
                ImageKind::Wmf => ("wmf", "image/x-wmf"),
                ImageKind::Svg => ("svg", "image/svg+xml"),
                ImageKind::Pict | ImageKind::Other => {
                    let prepared = crate::shared::image::prepare(
                        &image.bytes,
                        crate::word::bridge::report_kind(image.kind),
                        FileFormat::Odt,
                        location,
                        self.rec,
                    )?;
                    self.media.push(prepared.map(|p| Media {
                        ext: "png",
                        mime: "image/png",
                        bytes: p.bytes,
                    }));
                    continue;
                },
            };
            if image.bytes.is_empty() {
                self.rec
                    .dropped(Category::Images, location, Reason::UnreadableSource)?;
                self.media.push(None);
            } else {
                self.media.push(Some(Media {
                    ext: info.0,
                    mime: info.1,
                    bytes: (&image.bytes[..]).into(),
                }));
            }
        }
        Ok(())
    }
}

// Attribute values all pass through XML 1.0 escaping.
fn attr(out: &mut String, name: &str, value: &str) {
    let _ = write!(out, " {name}=\"");
    push_escaped(out, value);
    out.push('"');
}

// The callers of these need not make or drop the string themselves.
#[inline(never)]
fn attr_string(out: &mut String, name: &str, value: String) {
    attr(out, name, &value);
}

#[inline(never)]
fn attr_format(out: &mut String, name: &str, value: std::fmt::Arguments<'_>) {
    attr(out, name, &value.to_string());
}

/// A whitespace-only scalar is significant character data. References preserve
/// it in compact XML even for elements whose schema does not admit xml:space.
fn literal(out: &mut String, text: &str) -> bool {
    if text
        .bytes()
        .all(|b| matches!(b, b' ' | b'\t' | b'\r' | b'\n'))
    {
        for b in text.bytes() {
            let _ = write!(out, "&#{b};");
        }
        false
    } else {
        push_escaped(out, text)
    }
}

/// Fonts whose characters are symbol codes instead of Unicode text. Readers
/// draw their private-use characters only if the face says so.
fn symbol_font(name: &str) -> bool {
    [
        "Symbol",
        "Webdings",
        "Wingdings",
        "Wingdings 2",
        "Wingdings 3",
        "ZapfDingbats",
    ]
    .iter()
    .any(|font| name.eq_ignore_ascii_case(font))
}

fn element(name: &str, attrs: &str, children: &str) -> String {
    if children.is_empty() {
        format!("<{name}{attrs}/>")
    } else if children.as_bytes()[0].is_ascii_whitespace()
        && children.bytes().all(|b| b.is_ascii_whitespace())
    {
        let mut out = format!("<{name}{attrs}>");
        literal(&mut out, children);
        let _ = write!(out, "</{name}>");
        out
    } else {
        format!("<{name}{attrs}>{children}</{name}>")
    }
}

fn properties(name: &str, attrs: &str, children: &str) -> String {
    if attrs.is_empty() && children.is_empty() {
        String::new()
    } else {
        element(name, attrs, children)
    }
}

fn styled(out: &mut String, tag: &str, attr_name: &str, style: &str) {
    out.push('<');
    out.push_str(tag);
    if !style.is_empty() {
        attr(out, attr_name, style);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn whitespace_only_revision_author_is_preserved() {
        let revision = Revision {
            kind: RevisionKind::Inserted,
            author: " ".into(),
            date: None,
        };
        let doc = Document {
            body: vec![Block::Paragraph(Paragraph {
                inlines: vec![Inline::Text {
                    text: "inserted".into(),
                    props: RunProps {
                        revision: Some(revision),
                        ..Default::default()
                    },
                }],
                ..Default::default()
            })],
            ..Default::default()
        };
        let options = crate::Options::new();
        let bytes = write(&doc, &Default::default(), &mut Recorder::new(&options)).unwrap();
        let pkg = litchi_odf_common::core::OwnedPackage::from_bytes(bytes).unwrap();
        let content = String::from_utf8(pkg.get_file("content.xml").unwrap()).unwrap();
        assert!(content.contains("<dc:creator>&#32;</dc:creator>"));
    }
}
