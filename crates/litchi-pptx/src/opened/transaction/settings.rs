//! Sparse presentation edits. Keep the physical XML around the selected
//! attributes, including producer extensions and custom slide-show choices.

use std::ops::Range;

use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::xml::unqualified_attribute_value;
use litchi_opc::{BlobPart, PackURI, Part};
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;

use super::{Edit, invalid};
use crate::opened::xml;
use crate::presentation_properties as pp;
use crate::{Package, Result};

/// Presentation attributes, canvas dimensions in EMUs, and print and show
/// preferences. Absent fields are left unchanged when editing.
#[non_exhaustive]
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct PresentationSettings {
    pub width: Option<i64>,
    pub height: Option<i64>,
    pub slide_type: Option<pp::SlideSizeType>,
    pub first_slide_number: Option<u32>,
    pub right_to_left: Option<bool>,
    pub compatibility_mode: Option<bool>,
    pub remove_personal_info_on_save: Option<bool>,
    pub print_output: Option<pp::PrintOutput>,
    pub color_mode: Option<pp::PrintColorMode>,
    pub frame_slides: Option<bool>,
    pub hidden_slides: Option<bool>,
    pub scale_to_fit_paper: Option<bool>,
    pub loop_show: Option<bool>,
    pub show_narration: Option<bool>,
    pub show_animation: Option<bool>,
    pub use_timings: Option<bool>,
}

type Fields<'a> = &'a [(&'static str, Option<&'a str>)];

fn flag(value: Option<bool>) -> Option<&'static str> {
    value.map(|b| if b { "1" } else { "0" })
}

// ECMA-376 §19.2.1.39, §19.2.1.28 and §19.2.1.30. Only direct children
// participate. A missing child goes before the following schema group.
struct Tags<'a> {
    ns: &'static str,
    // Slots are the root, sldSz or prnPr, and showPr, in that order.
    tags: [Option<(Range<usize>, BytesStart<'a>)>; 3],
    insert: [usize; 3],
    wrapped: bool,
}

fn check_size(observed: usize, maximum: usize) -> Result<()> {
    if observed > maximum {
        return Err(crate::Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::XmlBytes),
            observed,
            maximum,
        });
    }
    Ok(())
}

enum Scan {
    ReadRoot,
    EditRoot,
    Properties,
}

impl<'a> Tags<'a> {
    fn scan(data: &'a [u8], scan: Scan) -> Result<Self> {
        let (root, max): (&[u8], _) = match scan {
            Scan::ReadRoot | Scan::EditRoot => {
                (b"presentation", crate::notes::MAX_PRESENTATION_XML)
            },
            Scan::Properties => (b"presentationPr", pp::Limits::DEFAULT.max_input_bytes()),
        };
        check_size(data.len(), max)?;
        let mut reader = NsReader::from_reader(data);
        let origin = ReaderOrigin::of(data);
        let mut depth = 0usize;
        let mut ns = "";
        let mut tags = [None, None, None];
        let mut insert = [data.len(); 3];
        let mut nodes = 0;
        let mut wrapped = false;
        let mut alternate = false;
        loop {
            // Root reads need only the root attributes and the first direct
            // sldSz. Edits still need the entire tree for duplicate detection,
            // alternate representations and insertion positions.
            if matches!(scan, Scan::ReadRoot) && depth == 1 && tags[1].is_some() {
                return Ok(Self {
                    ns,
                    tags,
                    insert,
                    wrapped,
                });
            }
            let start = xml::position(&reader, origin)?;
            let event = crate::namespace::reader::identity_event(&mut reader)?;
            let end = xml::position(&reader, origin)?;
            let (resolved, event) = reader.resolver().resolve_event(event);
            let opens = matches!(event, Event::Start(_));
            match event {
                Event::Start(e) | Event::Empty(e) => {
                    xml::bump(&mut nodes)?;
                    let local = e.local_name();
                    let name = local.as_ref();
                    let uri = match resolved {
                        ResolveResult::Bound(Namespace(uri)) => uri,
                        _ => b"",
                    };
                    if depth == 1 {
                        alternate = name == b"AlternateContent"
                            && uri
                                == b"http://schemas.openxmlformats.org/markup-compatibility/2006";
                    }
                    if depth == 0 {
                        if name != root || tags[0].is_some() {
                            return Err(invalid("invalid presentation settings root"));
                        }
                        ns = match uri {
                            crate::namespace::PRESENTATIONML_NAMESPACE => pp::P_NS,
                            crate::namespace::STRICT_PRESENTATIONML_NAMESPACE => pp::P_STRICT,
                            _ => return Err(invalid("invalid presentation settings namespace")),
                        };
                        tags[0] = Some((start..end, e));
                        if !opens {
                            insert.fill(end - 2);
                        }
                    } else if uri == ns.as_bytes() && (depth == 1 || alternate) {
                        let index = match (root, name) {
                            (b"presentation", b"sldSz") | (b"presentationPr", b"prnPr") => 1,
                            (b"presentationPr", b"showPr") => 2,
                            (
                                b"presentation",
                                b"sldMasterIdLst"
                                | b"notesMasterIdLst"
                                | b"handoutMasterIdLst"
                                | b"sldIdLst",
                            )
                            | (b"presentationPr", b"htmlPubPr" | b"webPr") => 0,
                            _ => 3,
                        };
                        if depth > 1 {
                            wrapped |= (1..=2).contains(&index);
                            depth += usize::from(opens);
                            continue;
                        }
                        for at in &mut insert[..index] {
                            *at = (*at).min(start);
                        }
                        if (1..=2).contains(&index)
                            && tags[index].replace((start..end, e)).is_some()
                        {
                            return Err(invalid("duplicate presentation setting element"));
                        }
                    }
                    depth += usize::from(opens);
                },
                Event::End(_) => {
                    depth = depth
                        .checked_sub(1)
                        .ok_or_else(|| invalid("unexpected settings end"))?;
                    if depth == 0 {
                        for at in &mut insert {
                            *at = (*at).min(start);
                        }
                    }
                },
                Event::DocType(_) => {
                    return Err(invalid("unexpected presentation settings document type"));
                },
                Event::Eof => break,
                _ => {},
            }
        }
        if tags[0].is_none() || depth != 0 {
            return Err(invalid("incomplete settings root"));
        }
        Ok(Self {
            ns,
            tags,
            insert,
            wrapped,
        })
    }

    fn attr(&self, index: usize, key: &str) -> Result<Option<String>> {
        let Some((_, tag)) = &self.tags[index] else {
            return Ok(None);
        };
        Ok(unqualified_attribute_value(
            tag,
            key.as_bytes(),
            tag.decoder(),
        )?)
    }

    fn boolean(&self, index: usize, key: &str) -> Result<Option<bool>> {
        Ok(match self.attr(index, key)?.as_deref() {
            Some("1" | "true") => Some(true),
            Some("0" | "false") => Some(false),
            _ => None,
        })
    }

    fn rewrite(&self, data: &[u8], groups: &[(&str, Fields<'_>)]) -> Result<Vec<u8>> {
        // All replacements come from booleans, integers or validated enum tokens.
        // Keep the original quotes and spacing, including on unrelated attributes.
        let (root_range, root) = self.tags[0]
            .as_ref()
            .ok_or_else(|| invalid("missing settings root"))?;
        let qname = root.name();
        let root_name = std::str::from_utf8(qname.as_ref())
            .map_err(|_| invalid("invalid settings root name"))?;
        let prefix = &root_name[..root_name.len() - root.local_name().as_ref().len()];
        // At most nine settings per part. Keep coincident insertions in
        // schema order, including prnPr and showPr in an empty root.
        let mut edits: Vec<(Range<usize>, String)> = Vec::new();
        let mut queue = |span: Range<usize>, text| {
            let index = edits.partition_point(|(r, _)| r.start <= span.start);
            edits.insert(index, (span, text));
        };
        for (index, (name, fields)) in groups.iter().enumerate() {
            let mut extra = String::new();
            for &(key, value) in *fields {
                let Some(value) = value else { continue };
                if index != 0 && self.wrapped {
                    return Err(invalid(
                        "cannot update settings with alternate representations",
                    ));
                }
                if let Some((range, _)) = &self.tags[index]
                    && let Some(old) = self.attr(index, key)?
                {
                    if old != value
                        && !matches!((old.as_str(), value), ("true", "1") | ("false", "0"))
                    {
                        let span = crate::opened::geometry::raw_attribute_value_span(
                            &data[range.clone()],
                            key.as_bytes(),
                        )?;
                        queue(
                            range.start + span.start..range.start + span.end,
                            value.to_owned(),
                        );
                    }
                } else {
                    extra.push_str(&format!(r#" {key}="{value}""#));
                }
            }
            if extra.is_empty() {
                continue;
            }
            if let Some((range, tag)) = &self.tags[index] {
                let at = range.start + 1 + tag.name().as_ref().len();
                queue(at..at, extra);
            } else {
                let at = self.insert[index];
                queue(at..at, format!("<{prefix}{name}{extra}/>"));
            }
        }
        let at = root_range.end - 2;
        if data[root_range.clone()].ends_with(b"/>")
            && let Some(index) = edits.iter().position(|(r, _)| r.start == at)
        {
            edits.insert(index, (at..at, ">".into()));
            edits.push((at..root_range.end, format!("</{root_name}>")));
        }
        let mut out = Vec::with_capacity(data.len());
        let mut pos = 0;
        for (r, value) in edits {
            out.extend_from_slice(&data[pos..r.start]);
            out.extend_from_slice(value.as_bytes());
            pos = r.end;
        }
        out.extend_from_slice(&data[pos..]);
        Ok(out)
    }
}

impl PresentationSettings {
    pub(crate) fn read(root: &dyn Part) -> Result<Self> {
        let t = Tags::scan(root.blob(), Scan::ReadRoot)?;
        Ok(Self {
            compatibility_mode: t.boolean(0, "compatMode")?,
            first_slide_number: t.attr(0, "firstSlideNum")?.and_then(|s| s.parse().ok()),
            right_to_left: t.boolean(0, "rtl")?,
            remove_personal_info_on_save: t.boolean(0, "removePersonalInfoOnSave")?,
            slide_type: t.attr(1, "type")?.map(|v| {
                pp::SlideSizeType::from_xml_token(&v).unwrap_or(pp::SlideSizeType::Custom)
            }),
            width: t.attr(1, "cx")?.and_then(|s| s.parse().ok()),
            height: t.attr(1, "cy")?.and_then(|s| s.parse().ok()),
            ..Self::default()
        })
    }

    pub(crate) fn read_preferences(&mut self, part: &dyn Part) -> Result<()> {
        let t = Tags::scan(part.blob(), Scan::Properties)?;
        // Publish the optional part only after all its attributes decoded.
        *self = Self {
            print_output: t
                .attr(1, "prnWhat")?
                .as_deref()
                .and_then(pp::PrintOutput::from_xml_token),
            color_mode: t
                .attr(1, "clrMode")?
                .as_deref()
                .and_then(pp::PrintColorMode::from_xml_token),
            frame_slides: t.boolean(1, "frameSlides")?,
            hidden_slides: t.boolean(1, "hiddenSlides")?,
            scale_to_fit_paper: t.boolean(1, "scaleToFitPaper")?,
            loop_show: t.boolean(2, "loop")?,
            show_narration: t.boolean(2, "showNarration")?,
            show_animation: t.boolean(2, "showAnimation")?,
            use_timings: t.boolean(2, "useTimings")?,
            ..*self
        };
        Ok(())
    }
}

impl Package {
    /// The first slide master's minor Latin typeface. Pass the result of
    /// [`Self::theme`] from this package to reuse a shared theme.
    ///
    /// # Errors
    /// Returns an error for a malformed master or theme.
    pub fn default_font<'a>(
        &self,
        cached: impl Into<crate::shape::theme::ThemeRead<'a>>,
    ) -> Result<Option<String>> {
        let opc = self.opc()?;
        let Some(uri) = crate::shape::theme::package::first_master_theme(opc)? else {
            return Ok(None);
        };
        crate::shape::theme::package::master_font(
            opc.main_document_part()?,
            &uri,
            cached.into(),
            || crate::shape::theme::load(opc, uri.as_str()),
        )
    }

    /// Read the authored presentation, print and show settings.
    ///
    /// # Errors
    /// Returns an error for invalid settings parts or relationships.
    pub fn presentation_settings(&self) -> Result<PresentationSettings> {
        let mut settings = self.presentation_attributes()?;
        self.read_print_and_show_settings(&mut settings)?;
        Ok(settings)
    }

    /// Read the canvas and attributes of the main presentation part.
    ///
    /// # Errors
    /// Returns an error for a missing or invalid presentation.
    pub fn presentation_attributes(&self) -> Result<PresentationSettings> {
        PresentationSettings::read(self.opc()?.main_document_part()?)
    }

    /// Fill the print and show fields from the optional properties part.
    ///
    /// # Errors
    /// Invalid parts or relationships leave the supplied settings unchanged.
    pub fn read_print_and_show_settings(&self, settings: &mut PresentationSettings) -> Result<()> {
        let opc = self.opc()?;
        if let Some(uri) = pp::find_properties_part(opc)? {
            settings.read_preferences(opc.get_part(&uri)?)?;
        }
        Ok(())
    }
}

impl Edit {
    /// Update the presentation settings without rescaling or moving shapes.
    /// The privacy flag requests removal on save by the host application.
    /// It does not itself erase personal information.
    ///
    /// # Errors
    /// Returns an error for invalid dimensions, tokens, XML or relationships.
    pub fn set_presentation_settings(&mut self, s: &PresentationSettings) -> Result<()> {
        self.ensure_ready()?;
        // ECMA-376 §19.2.1.39, ST_SlideSizeCoordinate and ST_SlideSizeType.
        // [MS-OI29500] §2.1.1108 limits firstSlideNum to 0 through 9999.
        if [s.width, s.height]
            .into_iter()
            .flatten()
            .any(|v| !(914_400..=51_206_400).contains(&v))
            || s.first_slide_number.is_some_and(|v| v > 9999)
        {
            return Err(invalid("invalid presentation size or first slide number"));
        }
        let mut candidate = self.working.clone();
        let main = candidate.main_document_part()?;
        let name = main.partname().clone();
        let t = Tags::scan(main.blob(), Scan::EditRoot)?;
        let ns = t.ns;
        let resize = s.width.is_some() || s.height.is_some() || s.slide_type.is_some();
        let output = t.rewrite(
            main.blob(),
            &[
                (
                    "presentation",
                    &[
                        (
                            "firstSlideNum",
                            s.first_slide_number.map(|v| v.to_string()).as_deref(),
                        ),
                        ("compatMode", flag(s.compatibility_mode)),
                        ("rtl", flag(s.right_to_left)),
                        (
                            "removePersonalInfoOnSave",
                            flag(s.remove_personal_info_on_save),
                        ),
                    ],
                ),
                (
                    "sldSz",
                    &[
                        ("cx", s.width.map(|v| v.to_string()).as_deref()),
                        ("cy", s.height.map(|v| v.to_string()).as_deref()),
                        ("type", s.slide_type.map(pp::SlideSizeType::xml_token)),
                    ],
                ),
            ],
        )?;
        if output != main.blob() {
            let maximum =
                usize::try_from(candidate.read_limits().max_part_bytes()).unwrap_or(usize::MAX);
            check_size(
                output.len(),
                maximum.min(crate::notes::MAX_PRESENTATION_XML),
            )?;
            crate::source_limits::validate_xml_limits(&output, candidate.read_limits())?;
            candidate.get_part_mut(&name)?.set_blob(output);
            if resize {
                crate::parts::PresentationPart::from_part(candidate.main_document_part()?)?
                    .slide_size()?;
            }
        }
        let print: Fields<'_> = &[
            ("prnWhat", s.print_output.map(pp::PrintOutput::xml_token)),
            ("clrMode", s.color_mode.map(pp::PrintColorMode::xml_token)),
            ("frameSlides", flag(s.frame_slides)),
            ("hiddenSlides", flag(s.hidden_slides)),
            ("scaleToFitPaper", flag(s.scale_to_fit_paper)),
        ];
        let show: Fields<'_> = &[
            ("loop", flag(s.loop_show)),
            ("showNarration", flag(s.show_narration)),
            ("showAnimation", flag(s.show_animation)),
            ("useTimings", flag(s.use_timings)),
        ];
        if print.iter().chain(show).any(|(_, v)| v.is_some()) {
            let uri = pp::find_properties_part(&candidate)?;
            let template;
            let data = if let Some(uri) = &uri {
                candidate.get_part(uri)?.blob()
            } else {
                template = format!(r#"<p:presentationPr xmlns:p="{ns}"></p:presentationPr>"#);
                template.as_bytes()
            };
            let t = Tags::scan(data, Scan::Properties)?;
            let output = t.rewrite(
                data,
                &[("presentationPr", &[]), ("prnPr", print), ("showPr", show)],
            )?;
            check_size(
                output.len(),
                pp::Limits::from_source_limits(candidate.read_limits()).max_output_bytes(),
            )?;
            crate::source_limits::validate_xml_limits(&output, candidate.read_limits())?;
            if let Some(uri) = uri {
                if output != data {
                    candidate.get_part_mut(&uri)?.set_blob(output);
                }
            } else {
                let mut uri = PackURI::new("/ppt/presProps.xml").map_err(crate::Error::Uri)?;
                if candidate.part_metadata(&uri).is_some() {
                    uri = candidate.next_partname("/ppt/presProps%d.xml")?;
                }
                candidate.try_add_part(Box::new(BlobPart::new(
                    uri.clone(),
                    pp::CONTENT_TYPE.to_owned(),
                    output,
                )))?;
                let rel = if ns == pp::P_STRICT {
                    pp::STRICT_REL
                } else {
                    pp::REL
                };
                candidate
                    .get_part_mut(&name)?
                    .relate_to(&uri.relative_ref(name.base_uri()), rel);
            }
        }
        self.working = candidate;
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn settings_create_missing_part_and_preserve_unknown_markup() {
        let mut opc = Package::new().unwrap().opc().unwrap().clone();
        let uri = pp::find_properties_part(&opc).unwrap().unwrap();
        let main = opc.main_document_part().unwrap();
        let name = main.partname().clone();
        let id = main
            .rels()
            .iter()
            .find(|r| r.reltype() == pp::REL)
            .unwrap()
            .r_id()
            .to_owned();
        opc.get_part_mut(&name).unwrap().rels_mut().remove(&id);
        assert!(opc.remove_part(&uri));
        let source = Package::from_opc_package(opc).unwrap();
        let mut edit = source.edit().unwrap();
        edit.set_presentation_settings(&PresentationSettings {
            loop_show: Some(true),
            print_output: Some(pp::PrintOutput::Notes),
            ..Default::default()
        })
        .unwrap();
        let after = edit.commit().unwrap().into_package();
        let mut opc = after.opc().unwrap().clone();
        let uri = pp::find_properties_part(&opc).unwrap().unwrap();
        let read = pp::load_from_package(&opc, pp::Limits::DEFAULT)
            .unwrap()
            .unwrap();
        assert_eq!(read.print.unwrap().output, Some(pp::PrintOutput::Notes));
        assert_eq!(read.show.unwrap().loop_show, Some(true));
        let xml = format!(
            r#"<q:presentationPr xmlns:q="{}" xmlns:z="urn:other"><z:prnPr/><q:showPr loop='true' z:loop="1"><q:kiosk/><q:extLst><q:ext uri="opaque"><z:info/></q:ext></q:extLst></q:showPr></q:presentationPr>"#,
            pp::P_NS
        );
        opc.get_part_mut(&uri)
            .unwrap()
            .set_blob(xml.as_bytes().to_vec());
        let source = Package::from_opc_package(opc).unwrap();
        let mut edit = source.edit().unwrap();
        edit.set_presentation_settings(&PresentationSettings {
            loop_show: Some(false),
            frame_slides: Some(true),
            ..Default::default()
        })
        .unwrap();
        let after = edit.commit().unwrap().into_package();
        let expected = xml
            .replace("loop='true'", "loop='0'")
            .replace("<q:showPr", r#"<q:prnPr frameSlides="1"/><q:showPr"#);
        assert_eq!(
            after.opc().unwrap().get_part(&uri).unwrap().blob(),
            expected.as_bytes()
        );
    }

    #[test]
    fn only_root_settings_reads_stop_after_the_direct_slide_size() {
        for size in [
            r#"<p:sldSz type="A4"/>"#,
            r#"<p:sldSz type="A4"></p:sldSz>"#,
        ] {
            let xml = format!(
                r#"<p:presentation xmlns:p="{}" rtl="1"><p:sldIdLst><p:sldSz/></p:sldIdLst>{size}<p:notesSz/><p:sldSz/></p:presentation>"#,
                pp::P_NS
            );
            let tags = Tags::scan(xml.as_bytes(), Scan::ReadRoot).unwrap();
            assert_eq!(tags.boolean(0, "rtl").unwrap(), Some(true));
            assert_eq!(tags.attr(1, "type").unwrap().as_deref(), Some("A4"));
            assert!(Tags::scan(xml.as_bytes(), Scan::EditRoot).is_err());
        }
    }

    #[test]
    fn settings_expand_empty_strict_root_in_schema_order() {
        let xml = format!("\u{feff}<q:presentationPr xmlns:q='{}'/>", pp::P_STRICT);
        let bytes = xml.as_bytes();
        let output = Tags::scan(bytes, Scan::Properties)
            .unwrap()
            .rewrite(
                bytes,
                &[
                    ("presentationPr", &[]),
                    ("prnPr", &[("hiddenSlides", flag(Some(true)))]),
                    ("showPr", &[("useTimings", flag(Some(false)))]),
                ],
            )
            .unwrap();
        let read = pp::Properties::parse_strict(&output, pp::Limits::DEFAULT).unwrap();
        assert_eq!(read.print.unwrap().hidden_slides, Some(true));
        assert_eq!(read.show.unwrap().use_timings, Some(false));
    }
}
