//! Endpoints and cached routes of lines and connectors.
use super::{
    Fragment, Object, ObjectKind, Planner, Result, Scene, StartTag, Story, invalid, unsupported,
};
use crate::scene::parts::property_value;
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

    /// Whether a plain label can replace the connector's paragraph content.
    #[must_use]
    pub fn can_label_connector(&self, object: &Object) -> bool {
        self.prefixes.text.is_some()
            && object
                .story()
                .is_none_or(|s| s.replaceable && s.paragraphs.iter().all(|p| p.objects.is_empty()))
    }
}

impl Planner<'_> {
    fn endpoint_id(&mut self, page: usize, index: usize, draw: &str) -> Result<String> {
        let target = self
            .page(page)?
            .objects
            .get(index)
            .ok_or_else(|| invalid("missing connector target"))?;
        let tag = &self.xml[target.start_tag.clone()];
        let id = if let Some(id) = target.id() {
            if let Some(xml_id) = property_value(tag, "xml", "id") {
                if xml_id != id {
                    return Err(unsupported("inconsistent drawing IDs"));
                }
                return Ok(id.to_owned());
            }
            id.to_owned()
        } else {
            let mut id = format!("lc{page}_{index}");
            while self.xml.contains(&id) {
                id.push('_');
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
        let is_line = object.is_none_or(|o| o.kind() == ObjectKind::Line)
            && edit.ends == [None; 2]
            && matches!(edit.route, None | Some("line"));
        let mut attrs = Vec::new();
        if let Some(name) = &edit.name {
            attrs.push((format!("{draw}:name"), Some(name.clone())))
        }
        if let Some(name) = style {
            attrs.push((format!("{draw}:style-name"), Some(name.to_owned())))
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
                attrs.push((format!("{draw}:type"), Some(kind.to_owned())));
            }
            for (side, target) in ["start", "end"].into_iter().zip(edit.ends) {
                if let Some((index, site)) = target {
                    attrs.push((
                        format!("{draw}:{side}-shape"),
                        Some(self.endpoint_id(page, index, draw)?),
                    ));
                    attrs.push((format!("{draw}:{side}-glue-point"), Some(site.to_string())));
                }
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
                attrs.push((format!("{svg}:{}", AXES[i]), Some(value.clone())));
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
                attrs.push((format!("{svg}:d"), Some(path)));
                attrs.push((
                    format!("{svg}:viewBox"),
                    Some(format!(
                        "0 0 {} {}",
                        x.abs_diff(u).saturating_add(1),
                        y.abs_diff(v).saturating_add(1)
                    )),
                ));
                attrs.push((format!("{draw}:line-skew"), None));
            }
        }
        let local = if is_line { "line" } else { "connector" };
        let name = format!("{draw}:{local}");
        let old = object
            .map(|o| &self.xml[o.start_tag.clone()])
            .unwrap_or("<line/>");
        let mut tag = StartTag::parse(old)?;
        tag.name = &name;
        let mut markup = tag.write(&attrs, false, false);
        let body = object
            .filter(|o| !o.empty)
            .map_or("", |o| &self.xml[o.start_tag.end..o.range.end]);
        let inner = body.rsplit_once("</").map_or("", |(s, _)| s);
        if let Some(text) = &edit.text {
            let blank = Story {
                range: 0..0,
                paragraphs: Vec::new(),
                replaceable: true,
                insertion: 0,
                empty: None,
            };
            let (before, story, after) = if let Some(o) = object
                && let Some(story) = o.story()
            {
                if !self.scene.can_label_connector(o) {
                    return Err(unsupported("cannot replace mixed connector text"));
                }
                let start = o.start_tag.end;
                (
                    &inner[..story.range.start - start],
                    story,
                    &inner[story.range.end - start..],
                )
            } else {
                (inner, &blank, "")
            };
            markup.push_str(before);
            markup.push_str(&self.story_markup(story, text, None)?);
            markup.push_str(after);
        } else {
            markup.push_str(inner)
        }
        markup.push_str(&format!("</{name}>"));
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
