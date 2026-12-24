//! Endpoints and cached routes of lines and connectors.
use super::{
    Fragment, Object, ObjectKind, Planner, Result, Scene, StartTag, Story, invalid, unsupported,
};
use crate::scene::parts::{property_value, reserved_ids};
use litchi_odf_common::value::parse_length;

const AXES: [&str; 4] = ["x1", "y1", "x2", "y2"];

/// A connector insertion or changes to one existing connector.
#[derive(Default, Debug, Clone, PartialEq, Eq)]
pub struct Connector {
    /// ODF route type, one of `line`, `standard`, `lines`, or `curve`.
    pub route: Option<&'static str>,
    /// Absolute SVG start and end coordinates as ODF lengths.
    pub points: Option<[String; 4]>,
    /// Top-level object index on this page and ODF glue point at each changed end.
    pub ends: [Option<(usize, u32)>; 2],
    /// Detach these ends without removing their stored coordinates.
    pub clear: [bool; 2],
    /// Plain label. None preserves existing text.
    pub text: Option<String>,
    /// Name of a new drawing.
    pub name: Option<String>,
}

impl Scene {
    /// Start and end coordinates in drawing order, including reversed lines.
    #[must_use]
    pub fn connector_points<'a>(
        &self,
        xml: &'a str,
        object: &Object,
    ) -> Option<[std::borrow::Cow<'a, str>; 4]> {
        let tag = xml.get(object.start_tag.clone())?;
        let svg = self.prefixes.svg.as_deref()?;
        let [a, b, c, d] = AXES.map(|key| property_value(tag, svg, key));
        Some([a?, b?, c?, d?])
    }

    /// Whether the target's existing drawing ID can be used as an XML IDREF.
    #[must_use]
    #[inline(never)]
    pub fn can_attach_connector(&self, xml: &str, target: &Object) -> bool {
        let Some(id) = target.id() else { return true };
        xml.get(target.start_tag.clone()).is_some_and(|tag| {
            property_value(tag, "xml", "id").is_none_or(|value| value == id)
                && crate::model::media::validate_ncname(id, "connector target").is_ok()
        })
    }

    /// Whether the root declares the namespaces needed to place a connector.
    #[must_use]
    pub fn can_route_connector(&self) -> bool {
        self.prefixes.draw.is_some() && self.prefixes.svg.is_some()
    }

    /// Whether automatic drawing styles can be written for this connector.
    /// Flat publication preserves the document's set of top-level elements.
    #[must_use]
    pub fn can_style_connector(&self, flat: bool) -> bool {
        self.prefixes.style.is_some()
            && self.can_route_connector()
            && (!flat
                || !matches!(
                    self.styles_insertion,
                    crate::scene::styles::StylesInsertion::Create(_)
                ))
    }

    /// Whether a plain label can replace the connector's paragraph content.
    #[must_use]
    pub fn can_label_connector(&self, object: Option<&Object>) -> bool {
        self.prefixes.text.is_some()
            && object
                .and_then(Object::story)
                .is_none_or(|s| s.replaceable && s.paragraphs.iter().all(|p| p.objects.is_empty()))
    }
}

// Share one qualified-attribute encoder for both endpoints and their route.
#[inline(never)]
fn attribute(
    attrs: &mut Vec<(String, Option<String>)>,
    prefix: &str,
    local: &str,
    value: Option<String>,
) {
    attrs.push((format!("{prefix}:{local}"), value));
}

impl Planner<'_> {
    // Decoding the actual endpoint also covers single quotes and numeric
    // character references that a literal search for an ID cannot see.
    pub(super) fn connected(&self, objects: &[Object], id: &str) -> bool {
        objects.iter().any(|o| match o.kind() {
            ObjectKind::Group => self.connected(o.children(), id),
            ObjectKind::Connector => ["start-shape", "end-shape"]
                .iter()
                .any(|key| self.scene.connector_attribute(self.xml, o, key).as_deref() == Some(id)),
            _ => false,
        })
    }

    fn endpoint_id(&mut self, page: usize, index: usize, draw: &str) -> Result<String> {
        let target = self
            .page(page)?
            .objects
            .get(index)
            .ok_or_else(|| invalid("missing connector target"))?;
        let tag = &self.xml[target.start_tag.clone()];
        let id = if let Some(id) = target.id() {
            if !self.scene.can_attach_connector(self.xml, target) {
                return Err(unsupported("inconsistent drawing IDs"));
            }
            if property_value(tag, "xml", "id").is_some() {
                return Ok(id.to_owned());
            }
            id.to_owned()
        } else {
            if self.connector_ids.is_none() {
                self.connector_ids = Some(reserved_ids(self.xml)?);
            }
            let ids = self
                .connector_ids
                .as_ref()
                .expect("indexed connector targets");
            let mut id = format!("lc{page}_{index}");
            let mut suffix = 0;
            while ids.contains(&id) {
                suffix += 1;
                id = format!("lc{page}_{index}_{suffix}");
            }
            self.tag(&target.start_tag, format!("{draw}:id"), Some(id.clone()));
            id
        };
        self.tag(&target.start_tag, "xml:id".into(), Some(id.clone()));
        Ok(id)
    }

    pub(super) fn connector(
        &mut self,
        page: usize,
        object: Option<&Object>,
        edit: &Connector,
        style: Option<&str>,
    ) -> Result<()> {
        let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
        if object.is_none() && edit.points.is_none() {
            return Err(invalid("a new connector requires both endpoints"));
        }
        let is_line = object.is_none_or(|o| o.kind() == ObjectKind::Line)
            && edit.ends == [None; 2]
            && matches!(edit.route, None | Some("line"));
        let mut attrs = Vec::with_capacity(14);
        if let Some(name) = &edit.name {
            attribute(&mut attrs, draw, "name", Some(name.clone()));
        }
        if let Some(name) = style {
            attribute(&mut attrs, draw, "style-name", Some(name.to_owned()));
        }
        let mut route = edit.route;
        if !is_line {
            if object.is_some_and(|o| o.kind() == ObjectKind::Line) {
                route.get_or_insert("line");
            }
            if let Some(kind) = route {
                if !matches!(kind, "line" | "standard" | "lines" | "curve") {
                    return Err(invalid("invalid connector type"));
                }
                attribute(&mut attrs, draw, "type", Some(kind.to_owned()));
            }
            for (i, target) in edit.ends.iter().enumerate() {
                let (id, site) = if let Some((index, site)) = *target {
                    (
                        Some(self.endpoint_id(page, index, draw)?),
                        Some(site.to_string()),
                    )
                } else if edit.clear[i] {
                    (None, None)
                } else {
                    continue;
                };
                attribute(&mut attrs, draw, ["start-shape", "end-shape"][i], id);
                attribute(
                    &mut attrs,
                    draw,
                    ["start-glue-point", "end-glue-point"][i],
                    site,
                );
            }
        }
        if let Some(points) = &edit.points {
            let svg = self.prefix(self.scene.prefixes.svg.as_ref(), "SVG")?;
            let mut coords = [0i64; 4];
            for (i, value) in points.iter().enumerate() {
                let length =
                    parse_length(value).map_err(|_| invalid("invalid connector coordinate"))?;
                // Impress records paths in hundredths of a millimetre.
                coords[i] = length.to_pixels(2540)?.value().round() as i64;
                attribute(&mut attrs, svg, AXES[i], Some(value.clone()));
            }
            if !is_line {
                let old = object.and_then(|o| self.scene.connector_attribute(self.xml, o, "type"));
                let [x, y, u, v] = coords;
                let mid = x.midpoint(u);
                let path = match route.or(old.as_deref()) {
                    Some("line") => format!("M{x} {y}L{u} {v}"),
                    Some("curve") => format!(
                        "M{x} {y}C{} {y} {} {v} {u} {v}",
                        mid.midpoint(u),
                        mid.midpoint(x)
                    ),
                    _ => format!("M{x} {y}H{mid}V{v}H{u}"),
                };
                attribute(&mut attrs, svg, "d", Some(path));
                let view = format!(
                    "0 0 {} {}",
                    x.abs_diff(u).saturating_add(1),
                    y.abs_diff(v).saturating_add(1)
                );
                attribute(&mut attrs, svg, "viewBox", Some(view));
                attribute(&mut attrs, draw, "line-skew", None);
            }
        }
        let local = if is_line { "line" } else { "connector" };
        let name = format!("{draw}:{local}");
        let old = object
            .map(|o| &self.xml[o.start_tag.clone()])
            .unwrap_or("<line/>");
        let mut tag = StartTag::parse(old)?;
        let rename = object.is_some_and(|o| o.kind() == ObjectKind::Line) && !is_line;
        if object.is_none() || rename {
            tag.name = &name;
        }
        let mut markup = tag.write(&attrs, false, false);
        let label = if let Some(text) = &edit.text {
            let blank = Story {
                range: 0..0,
                paragraphs: Vec::new(),
                replaceable: true,
                insertion: 0,
                empty: None,
            };
            let story = object.and_then(Object::story).unwrap_or(&blank);
            if !self.scene.can_label_connector(object) {
                return Err(unsupported("cannot replace mixed connector text"));
            }
            self.story_markup(story, text, None)?
        } else {
            String::new()
        };
        let close = format!("</{}>", tag.name);
        // Existing children are producer XML. Audit only the markup we author.
        if let Some(o) = object.filter(|o| !o.empty) {
            let end = self.xml[o.range.clone()]
                .rfind("</")
                .ok_or_else(|| invalid("missing connector end tag"))?
                + o.range.start;
            if !attrs.is_empty() {
                self.push(o.start_tag.clone(), Fragment::StartTag(markup));
            }
            if !label.is_empty() {
                self.push(
                    o.story().map_or(end..end, Story::range),
                    Fragment::Markup(label),
                );
            }
            if rename {
                self.push(end..o.range.end, Fragment::EndTag(close));
            }
            return Ok(());
        }
        markup.push_str(&label);
        markup.push_str(&close);
        if let Some(o) = object {
            self.push(o.range.clone(), Fragment::Markup(markup));
        } else {
            let page = self.page(page)?;
            if page.empty {
                return self.expand(page.range.clone(), &markup);
            }
            let at = page
                .insertion
                .ok_or_else(|| unsupported("this ODP page has no insertion point"))?;
            self.push(at..at, Fragment::Markup(markup));
        }
        Ok(())
    }
}
