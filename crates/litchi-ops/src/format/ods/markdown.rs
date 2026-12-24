//! Read tab visibility and frame placeholders from the workbook's XML parts.
//! Worksheet values and merge geometry come from the native content index.
use std::collections::{HashMap, HashSet};

use litchi_odf_common::namespace::{DRAWNS, OFFICENS, STYLENS, SVGNS, TABLENS, XLINKNS};
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;

use super::{Ods, OdsOwner};
use crate::markdown::workbook::Book;
use crate::{Code, Error, Result};

#[derive(Default)]
struct Sheet {
    objects: Vec<Object>,
    hidden: bool,
}

enum Object {
    Image(usize),
    Chart,
    Embedded(Option<String>, String),
}

#[derive(Default)]
struct Styles {
    // An optional parent and the table's own display flag.
    tables: HashMap<String, (Option<String>, Option<bool>)>,
}

impl Styles {
    fn hidden<'a>(&'a self, mut style: Option<&'a str>) -> bool {
        for _ in 0..self.tables.len() {
            let Some((parent, display)) = style.and_then(|name| self.tables.get(name)) else {
                break;
            };
            if let Some(display) = display {
                return !display;
            }
            style = parent.as_deref();
        }
        false
    }
}

fn attribute(
    reader: &NsReader<&[u8]>,
    tag: &BytesStart<'_>,
    ns: &str,
    name: &[u8],
) -> Result<Option<String>> {
    for attr in tag.attributes().with_checks(false) {
        let attr = attr.map_err(|_| invalid_xml())?;
        let (uri, local) = reader.resolver().resolve_attribute(attr.key);
        if local.as_ref() == name && uri == ResolveResult::Bound(Namespace(ns.as_bytes())) {
            return attr
                .decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, reader.decoder())
                .map(|v| Some(v.into_owned()))
                .map_err(|_| invalid_xml());
        }
    }
    Ok(None)
}

fn invalid_xml() -> Error {
    Error::new(Code::CorruptFile, "invalid ODS worksheet or style XML")
}

#[derive(Default)]
struct Frames {
    picture_text: bool,
    cell_text: bool,
}

fn scan(xml: &[u8], styles: &mut Styles, tabs: &mut HashMap<String, Sheet>) -> Result<Frames> {
    let mut reader = NsReader::from_reader(xml);
    reader.config_mut().expand_empty_elements = true;
    let mut depth = 0usize;
    let mut spreadsheet = None;
    let mut sheet: Option<(usize, String)> = None;
    let mut style: Option<(usize, String)> = None;
    let mut frame = None;
    let mut image_index = 0;
    let mut labels = [String::new(), String::new()];
    let mut label = None;
    let mut cell = None;
    let mut frame_text = false;
    let mut frames = Frames::default();
    loop {
        let (uri, event) = reader.read_resolved_event().map_err(|_| invalid_xml())?;
        match event {
            Event::Start(tag) => {
                depth += 1;
                let name = tag.local_name();
                if frame.as_ref().is_some_and(|(d, _)| *d + 1 == depth)
                    && matches!(name.as_ref(), b"title" | b"desc")
                    && uri == ResolveResult::Bound(Namespace(SVGNS.as_bytes()))
                {
                    label = Some((depth, usize::from(name.as_ref() == b"desc")));
                    frame_text = true;
                } else if frame.is_some()
                    && name.as_ref() == b"binary-data"
                    && uri == ResolveResult::Bound(Namespace(OFFICENS.as_bytes()))
                {
                    frame_text = true;
                }
                let uri = [OFFICENS, TABLENS, STYLENS, DRAWNS]
                    .into_iter()
                    .find(|name| uri == ResolveResult::Bound(Namespace(name.as_bytes())));
                let Some(uri) = uri else { continue };
                if uri == TABLENS && name.as_ref() == b"table-cell" && cell.is_none() {
                    cell = Some(depth);
                }
                if uri == DRAWNS && name.as_ref() == b"image" {
                    image_index += 1;
                }
                if uri == OFFICENS && name.as_ref() == b"spreadsheet" && spreadsheet.is_none() {
                    spreadsheet = Some(depth);
                } else if uri == TABLENS
                    && name.as_ref() == b"table"
                    && spreadsheet == Some(depth - 1)
                {
                    if let Some(name) = attribute(&reader, &tag, TABLENS, b"name")? {
                        let tab = tabs.entry(name.clone()).or_default();
                        tab.hidden = attribute(&reader, &tag, TABLENS, b"display")?
                            .is_some_and(|v| matches!(v.as_str(), "0" | "false"));
                        sheet = Some((depth, name));
                    }
                } else if uri == STYLENS
                    && name.as_ref() == b"style"
                    && attribute(&reader, &tag, STYLENS, b"family")?.as_deref() == Some("table")
                {
                    if let Some(name) = attribute(&reader, &tag, STYLENS, b"name")? {
                        styles.tables.insert(
                            name.clone(),
                            (
                                attribute(&reader, &tag, STYLENS, b"parent-style-name")?,
                                None,
                            ),
                        );
                        style = Some((depth, name));
                    }
                } else if uri == STYLENS && name.as_ref() == b"table-properties" {
                    if let Some((d, name)) = &style
                        && *d == depth - 1
                        && let Some(entry) = styles.tables.get_mut(name)
                    {
                        entry.1 = attribute(&reader, &tag, TABLENS, b"display")?
                            .map(|v| !matches!(v.as_str(), "0" | "false"));
                    }
                } else if uri == OFFICENS
                    && name.as_ref() == b"chart"
                    && let Some((_, kind)) = &mut frame
                {
                    *kind = Some(Object::Chart);
                } else if sheet.is_some() && uri == DRAWNS {
                    match name.as_ref() {
                        b"frame" if frame.is_none() => frame = Some((depth, None)),
                        b"object" | b"object-ole" => {
                            if let Some((d, kind)) = &mut frame
                                && *d == depth - 1
                            {
                                let href =
                                    attribute(&reader, &tag, XLINKNS, b"href")?.filter(|href| {
                                        !litchi_odf_common::package::is_linked_href(href)
                                    });
                                *kind = Some(Object::Embedded(href, String::new()));
                            }
                        },
                        b"image" => {
                            if let Some((d, kind)) = &mut frame
                                && *d == depth - 1
                            {
                                kind.get_or_insert(Object::Image(image_index - 1));
                            }
                        },
                        _ => {},
                    }
                }
            },
            Event::Text(t) => {
                if let Some((_, i)) = label {
                    labels[i].push_str(&t.decode().map_err(|_| invalid_xml())?);
                }
            },
            Event::CData(t) => {
                if let Some((_, i)) = label {
                    labels[i].push_str(&t.decode().map_err(|_| invalid_xml())?);
                }
            },
            Event::GeneralRef(r) => {
                if let Some((_, i)) = label {
                    litchi_odf_common::core::xml::push_reference(&mut labels[i], &r)
                        .map_err(|_| invalid_xml())?;
                }
            },
            Event::End(_) => {
                if label.is_some_and(|(d, _)| d == depth) {
                    label = None;
                }
                if cell == Some(depth) {
                    cell = None;
                }
                if frame.as_ref().is_some_and(|(d, _)| *d == depth) {
                    let [title, description] = std::mem::take(&mut labels);
                    if let Some((_, Some(mut kind))) = frame.take()
                        && let Some((_, name)) = &sheet
                        && let Some(tab) = tabs.get_mut(name)
                    {
                        if let Object::Embedded(_, alt) = &mut kind {
                            *alt = if description.trim().is_empty() {
                                title
                            } else {
                                description
                            };
                        }
                        frames.picture_text |= frame_text && matches!(kind, Object::Image(_));
                        frames.cell_text |= frame_text && cell.is_some();
                        tab.objects.push(kind);
                    }
                    frame_text = false;
                }
                if sheet.as_ref().is_some_and(|(d, _)| *d == depth) {
                    sheet = None;
                }
                if style.as_ref().is_some_and(|(d, _)| *d == depth) {
                    style = None;
                }
                if spreadsheet == Some(depth) {
                    spreadsheet = None;
                }
                depth = depth.checked_sub(1).ok_or_else(invalid_xml)?;
            },
            Event::Eof => return Ok(frames),
            _ => {},
        }
    }
}

impl Ods {
    pub(crate) fn write_markdown(&self, book: &mut Book<'_>) -> Result<()> {
        let mut styles = Styles::default();
        let mut tabs = HashMap::new();
        let (content, named_styles) = match self.owner() {
            OdsOwner::Eager { workbook, .. } => {
                (workbook.content_xml().as_bytes(), workbook.styles_xml())
            },
            #[cfg(any(unix, windows))]
            OdsOwner::Source { spreadsheet, .. } => (
                spreadsheet.content_xml()?.as_bytes(),
                spreadsheet.styles_xml()?,
            ),
            OdsOwner::Flat(flat) => (flat.as_bytes(), None),
        };
        if let Some(xml) = named_styles {
            scan(xml.as_bytes(), &mut styles, &mut tabs)?;
        }
        let frames = scan(content, &mut styles, &mut tabs)?;
        let mut chart_links = HashSet::new();
        if self.flat_bytes().is_none()
            && tabs
                .values()
                .flat_map(|tab| &tab.objects)
                .any(|o| matches!(o, Object::Embedded(Some(_), _)))
        {
            // The native inventory identifies chart subdocuments by their
            // manifest media type without interpreting a chart's series.
            for object in self.materialized()?.workbook()?.embedded_objects()? {
                if let litchi_ods::embedded::Source::PackageSubdocument {
                    href,
                    manifest_media_type: Some(mime),
                    ..
                } = object.source
                    && matches!(
                        mime.as_str(),
                        "application/vnd.oasis.opendocument.chart"
                            | "application/vnd.oasis.opendocument.chart-template"
                    )
                {
                    chart_links.insert(href);
                }
            }
        }
        let sheets = self.worksheets()?;
        // Flat sheets with only unlabelled file references have no media
        // to load. They retain the normal placeholder policy.
        let inventory = if book.exporting_images()
            && (frames.picture_text || self.flat_bytes().is_none())
            && tabs
                .values()
                .flat_map(|tab| &tab.objects)
                .any(|o| matches!(o, Object::Image(_)))
        {
            self.materialized()
                .ok()
                .and_then(|m| m.workbook().ok())
                .and_then(|workbook| workbook.images().ok().map(|images| (workbook, images)))
        } else {
            None
        };
        // Cell text also contains inline drawing metadata and binary data.
        // Reproject only when it would be printed alongside a frame.
        let display = if frames.cell_text {
            std::str::from_utf8(content).ok().and_then(|xml| {
                litchi_ods::worksheet::display_sheets(xml, self.odf_options().xml_limits_value())
                    .ok()
            })
        } else {
            None
        };
        for (pos, sheet) in sheets.iter().enumerate() {
            let tab = tabs.remove(&sheet.name).unwrap_or_default();
            book.heading(
                &sheet.name,
                tab.hidden || styles.hidden(sheet.style_name.as_deref()),
            )?;
            let index = self.cache().sheet(self, sheets, pos)?;
            let mut grid = book.grid();
            let sheet = display
                .as_ref()
                .and_then(|v| v.get(pos))
                .filter(|shown| shown.name == sheet.name)
                .unwrap_or(sheet);
            for entry in index.cells() {
                if let Some(cell) = entry.cell(sheet) {
                    grid.cell(entry.row, entry.column, &cell.text)?;
                }
            }
            for m in index.merges() {
                grid.merge(m.row, m.column, m.last_row, m.last_column)?;
            }
            book.table(grid)?;
            for object in tab.objects {
                book.placeholder(match object {
                    Object::Image(index) if book.exporting_images() => {
                        let image = (|| {
                            let (workbook, images) = inventory.as_ref()?;
                            let image = images.get(index)?;
                            let alt = image
                                .frame
                                .as_ref()
                                .and_then(|f| {
                                    f.description
                                        .as_deref()
                                        .filter(|s| !s.trim().is_empty())
                                        .or(f.title.as_deref())
                                })
                                .unwrap_or_default();
                            Some((
                                image.package_path().unwrap_or_default(),
                                workbook
                                    .image_bytes(image)
                                    .ok()
                                    .flatten()
                                    .unwrap_or_default(),
                                alt,
                            ))
                        })();
                        let (name, data, alt) = image.unwrap_or_default();
                        book.picture(name, &data, alt)?;
                        continue;
                    },
                    Object::Image(_) => "Image",
                    Object::Chart => "Chart",
                    Object::Embedded(Some(href), _) if chart_links.contains(&href) => "Chart",
                    Object::Embedded(_, alt) if !alt.trim().is_empty() => {
                        book.object_label(alt)?;
                        continue;
                    },
                    Object::Embedded(..) => "Embedded object",
                })?;
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn embedded_frame_uses_description_then_title() {
        use litchi_markdown::ToMarkdown;
        let xml = format!(
            r#"<o:document xmlns:o="{OFFICENS}" xmlns:t="{TABLENS}" xmlns:d="{DRAWNS}" xmlns:s="{SVGNS}" o:mimetype="application/vnd.oasis.opendocument.spreadsheet" o:version="1.3">
            <o:body><o:spreadsheet><t:table t:name="Data"><t:shapes>
            <d:frame><s:title>Title</s:title><d:object/><s:desc>A &amp; B</s:desc></d:frame>
            <d:frame><d:object-ole/><s:title>Diagram</s:title></d:frame>
            </t:shapes></t:table></o:spreadsheet></o:body></o:document>"#
        );
        let file = crate::open_bytes(xml.into_bytes()).unwrap();
        let output = file.to_markdown().unwrap();
        assert!(
            output.contains("![A &amp; B]") || output.contains("![A & B]"),
            "{output}"
        );
        assert!(output.contains("![Diagram]"), "{output}");
    }

    #[test]
    fn frame_content_takes_precedence_over_its_preview() -> Result<()> {
        let xml = format!(
            r#"<o:document xmlns:o="{OFFICENS}" xmlns:t="{TABLENS}" xmlns:d="{DRAWNS}">
            <o:body><o:spreadsheet><t:table t:name="Plots"><t:shapes>
            <d:frame><d:object><o:document><o:body><o:chart/></o:body></o:document></d:object><d:image/></d:frame>
            <d:frame><d:image/></d:frame></t:shapes></t:table></o:spreadsheet></o:body></o:document>"#
        );
        let mut tabs = HashMap::new();
        assert!(!scan(xml.as_bytes(), &mut Styles::default(), &mut tabs)?.picture_text);
        assert!(matches!(
            tabs["Plots"].objects.as_slice(),
            [Object::Chart, Object::Image(1)]
        ));
        Ok(())
    }
}
