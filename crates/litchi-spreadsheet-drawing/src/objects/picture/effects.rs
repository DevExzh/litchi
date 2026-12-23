//! Direct shape paint and effect-list entries, shared with pictures.
use super::{
    DAG, DML, Edits, FIRST_EFFECT, LINE, LIST_FX, OTHER, PAINT, PROPS, Result, SCENE, Tag,
    ambiguous,
};
use litchi_drawingml::{
    chart::edit::formatting::{Color, Fill},
    color::{Base, Transform, Value},
    fill, lexical,
};
use quick_xml::{
    NsReader,
    events::{BytesStart, Event},
    name::ResolveResult,
};

/// Linear gradient stops, optional positions in thousandths of a percent and angle in degrees.
pub type Gradient = (Vec<Color>, Vec<u32>, u16);

/// Direct drawing properties. An absent assignment keeps the existing markup.
/// An explicit inner `None` clears just the corresponding property.
#[derive(Debug, Default, PartialEq, Eq, Clone)]
#[non_exhaustive]
pub struct Effects {
    /// Linear shape fill.
    pub gradient: Option<Option<Gradient>>,
    /// Glow color, radius in EMU and opacity in thousandths of a percent.
    pub glow: Option<Option<(Color, u32, u32)>>,
    /// Outer shadow.
    pub shadow: Option<Option<fill::Shadow>>,
    /// Reflection end position in thousandths of a percent.
    pub reflection: Option<Option<u32>>,
    /// Soft edge radius in EMU.
    pub soft_edge: Option<Option<u32>>,
}

fn color(value: &Value) -> Option<(Color, Option<u32>)> {
    let mut alpha = None;
    let base = match value {
        Value::Rgb(v) => Color::Rgb(*v),
        Value::Scheme(v) => Color::Scheme(*v),
        Value::System(v) => Color::Rgb(v.last_rgb()?),
        Value::Transformed(t) => {
            let [Transform::Alpha(a)] = t.transforms() else {
                return None;
            };
            alpha = Some(a.value());
            match t.base() {
                Base::Rgb(v) => Color::Rgb(*v),
                Base::Scheme(v) => Color::Scheme(*v),
                Base::System(v) => Color::Rgb(v.last_rgb()?),
                _ => return None,
            }
        },
        _ => return None,
    };
    Some((base, alpha))
}

impl Effects {
    pub(super) fn read(
        &mut self,
        tag: &BytesStart<'_>,
        reader: &NsReader<&[u8]>,
        empty: bool,
    ) -> Option<()> {
        let mut r = reader.clone();
        r.config_mut().expand_empty_elements = true;
        let attr = |k: &[u8]| lexical::attribute(tag, k, tag.decoder()).ok().flatten();
        let num = |k: &[u8]| attr(k).as_deref().unwrap_or("0").parse::<u32>().ok();
        match tag.local_name().as_ref() {
            b"gradFill" if !empty => {
                fill::only_attributes(tag, &[])?;
                let mut stops = Vec::new();
                let Fill::Linear(colors, angle) =
                    Fill::read_linear(&mut r, Some((&mut stops, color)))?
                else {
                    return None;
                };
                if stops.iter().any(|(_, a)| a.is_some_and(|a| a != 100_000)) {
                    return None;
                }
                let positions = if stops
                    .iter()
                    .enumerate()
                    .all(|(i, (pos, _))| *pos as usize == i * 100_000 / (stops.len() - 1))
                {
                    Vec::new()
                } else {
                    stops.into_iter().map(|(pos, _)| pos).collect()
                };
                self.gradient = Some(Some((colors, positions, angle)));
            },
            b"glow" if !empty => {
                fill::only_attributes(tag, &[b"rad"])?;
                let (c, a) = color(&fill::read_color(&mut r)?)?;
                self.glow = Some(Some((c, num(b"rad")?, a.unwrap_or(100_000))));
            },
            b"outerShdw" if !empty => {
                fill::only_attributes(tag, &[b"blurRad", b"dist", b"dir", b"rotWithShape"])?;
                let angle = num(b"dir")?;
                if angle >= 21_600_000 || lexical::boolean(&attr(b"rotWithShape")?)? {
                    return None;
                }
                let (c, a) = color(&fill::read_color(&mut r)?)?;
                self.shadow = Some(Some((
                    c,
                    num(b"blurRad")?,
                    num(b"dist")?,
                    angle,
                    a.unwrap_or(100_000),
                )));
            },
            b"softEdge" => {
                fill::only_attributes(tag, &[b"rad"])?;
                if !empty {
                    fill::end(&mut r)?;
                }
                self.soft_edge = Some(Some(attr(b"rad")?.parse().ok()?));
            },
            b"reflection" => {
                fill::only_attributes(
                    tag,
                    &[
                        b"blurRad",
                        b"stA",
                        b"endPos",
                        b"dist",
                        b"dir",
                        b"sy",
                        b"algn",
                        b"rotWithShape",
                    ],
                )?;
                if !empty {
                    fill::end(&mut r)?;
                }
                let percent = |k: &[u8]| lexical::percentage(&attr(k)?).ok();
                let end = percent(b"endPos")?;
                if !matches!(end, 50_000 | 75_000 | 100_000)
                    || num(b"blurRad")? != 6350
                    || num(b"dir")? != 5_400_000
                    || num(b"dist")? != 0
                    || percent(b"stA")? != 50_000
                    || percent(b"sy")? != -100_000
                    || attr(b"algn")? != "bl"
                    || lexical::boolean(&attr(b"rotWithShape")?)?
                {
                    return None;
                }
                self.reflection = Some(Some(end as u32));
            },
            _ => return None,
        }
        Some(())
    }
}

pub(super) fn slot(parent: usize, name: &[u8]) -> usize {
    match (parent, name) {
        (
            PROPS,
            b"solidFill" | b"noFill" | b"gradFill" | b"pattFill" | b"grpFill" | b"blipFill",
        ) => PAINT,
        (PROPS, b"ln") => LINE,
        (PROPS, b"effectLst") => LIST_FX,
        (PROPS, b"effectDag") => DAG,
        (PROPS, b"scene3d") => SCENE,
        (PROPS, b"sp3d") => SCENE + 1,
        (PROPS, b"extLst") => SCENE + 2,
        (LIST_FX, _) => fill::EFFECT_ORDER
            .split_ascii_whitespace()
            .position(|v| v.as_bytes() == name)
            .map_or(OTHER, |i| FIRST_EFFECT + i),
        _ => OTHER,
    }
}

// The inventory marks only anchors with possible paints. Resolve their names
// in one walk of the part, including declarations inherited from wsDr.
pub(in crate::objects) fn project<C>(xml: &[u8], elements: &mut [crate::objects::Element<C>]) {
    if !elements.iter().any(|e| e.effects.is_some()) {
        return;
    }
    let mut r = NsReader::from_reader(xml);
    let mut stack = Vec::new();
    let mut iter = elements.iter_mut();
    let mut current = None;
    let mut strict = false;
    while let Ok((ns, event)) = r.read_resolved_event() {
        let empty = matches!(event, Event::Empty(_));
        let tag = match event {
            Event::Start(t) | Event::Empty(t) => t,
            Event::End(_) => {
                stack.pop();
                continue;
            },
            Event::Eof => break,
            _ => continue,
        };
        let uri = match ns {
            ResolveResult::Bound(n) => n.into_inner(),
            _ => b"".as_slice(),
        };
        let local = tag.local_name();
        let name = local.as_ref();
        if stack.is_empty() {
            strict = uri == super::STRICT_XDR.as_bytes();
        }
        let xdr = if strict {
            super::STRICT_XDR
        } else {
            super::XDR
        };
        let dml = if strict { super::STRICT_DML } else { DML };
        let parent = stack.last().copied().unwrap_or(OTHER);
        let id = match stack.len() {
            1 => {
                current = iter.next().and_then(|v| v.effects.as_deref_mut());
                OTHER
            },
            2 if matches!(name, b"pic" | b"sp") && uri == xdr.as_bytes() => super::PIC,
            3 if parent == super::PIC && name == b"spPr" && uri == xdr.as_bytes() => PROPS,
            4 | 5 if uri == dml.as_bytes() => slot(parent, name),
            _ => OTHER,
        };
        if (id == PAINT || (FIRST_EFFECT..OTHER).contains(&id))
            && let Some(fx) = current.as_deref_mut()
        {
            fx.read(&tag, &r, empty);
        }
        if !empty {
            stack.push(id);
        }
    }
}

fn bind(mut xml: String, dml: &str) -> String {
    if let Some(at) = xml.find([' ', '/', '>']) {
        xml.insert_str(at, &format!(r#" xmlns:a="{dml}""#));
    }
    xml
}

impl Effects {
    pub(super) fn edit(
        &self,
        old: &Self,
        slots: &[Option<Tag<'_>>],
        dml: &str,
        edits: &mut Edits,
    ) -> Result<()> {
        let strict = dml != DML;
        let first = edits.len();
        let props = slots[PROPS].as_ref().ok_or_else(ambiguous)?;
        let at = |start, end| {
            slots[start..end]
                .iter()
                .flatten()
                .next()
                .map_or(props.close, |t| t.start)
        };
        let mut add = String::new();
        if let Some(g) = &self.gradient
            && self.gradient != old.gradient
        {
            if let Some((colors, pos, angle)) = g {
                let xml = bind(
                    fill::linear_xml(b"a", colors, pos, *angle, strict, false)?,
                    dml,
                );
                if let Some(t) = &slots[PAINT] {
                    edits.push((t.start..t.end, xml));
                } else {
                    add = xml;
                }
            } else if let Some(t) = &slots[PAINT]
                && t.tag.local_name().as_ref() == b"gradFill"
            {
                edits.push((t.start..t.end, String::new()));
            }
        }
        if !add.is_empty() && props.close != props.end {
            props.insert(edits, at(LINE, FIRST_EFFECT), std::mem::take(&mut add))?;
        }
        let list = slots[LIST_FX].as_ref();
        if slots[DAG].is_some()
            && (self.glow.is_some()
                || self.shadow.is_some()
                || self.soft_edge.is_some()
                || self.reflection.is_some())
        {
            return Err(crate::Error::UnsupportedEffect);
        }
        let mut children = String::new();
        let mut replace = |name: &str, xml: Option<String>| {
            let i = slot(LIST_FX, name.as_bytes());
            if let Some(tag) = &slots[i] {
                edits.push((
                    tag.start..tag.end,
                    xml.map_or_else(String::new, |v| bind(v, dml)),
                ));
            } else if let Some(xml) = xml {
                if let Some(t) = list
                    && t.close != t.end
                {
                    let pos = slots[i + 1..]
                        .iter()
                        .flatten()
                        .next()
                        .map_or(t.close, |n| n.start);
                    edits.push((pos..pos, bind(xml, dml)));
                } else if list.is_some() {
                    children.push_str(&bind(xml, dml));
                } else {
                    children.push_str(&xml);
                }
            }
        };
        if let Some(v) = self.glow
            && self.glow != old.glow
        {
            replace(
                "glow",
                if let Some((c, r, n)) = v {
                    Some(format!(
                        r#"<a:glow rad="{r}">{}</a:glow>"#,
                        fill::effect_color(b"a", c, n, strict)?
                    ))
                } else {
                    None
                },
            );
        }
        if let Some(v) = self.shadow
            && self.shadow != old.shadow
        {
            replace(
                "outerShdw",
                v.map(|s| fill::shadow_xml(b"a", s, false, strict))
                    .transpose()?,
            );
        }
        if let Some(v) = self.reflection
            && self.reflection != old.reflection
        {
            if v.is_some_and(|n| !matches!(n, 50000 | 75000 | 100000)) {
                return Err(ambiguous());
            }
            let pct = |v: i32| {
                if strict {
                    format!("{}%", v / 1000)
                } else {
                    v.to_string()
                }
            };
            replace("reflection", v.map(|n| {
                let start=pct(50_000);
                let end=pct(n as i32);
                let sy=pct(-100_000);
                format!(r#"<a:reflection blurRad="6350" stA="{start}" endPos="{end}" dist="0" dir="5400000" sy="{sy}" algn="bl" rotWithShape="0"/>"#)
            }));
        }
        if let Some(v) = self.soft_edge
            && self.soft_edge != old.soft_edge
        {
            replace("softEdge", v.map(|r| format!(r#"<a:softEdge rad="{r}"/>"#)));
        }
        if !children.is_empty() {
            if let Some(t) = list {
                t.insert(edits, t.open, children)?;
            } else {
                let xml = format!(r#"<a:effectLst xmlns:a="{dml}">{children}</a:effectLst>"#);
                if props.close == props.end {
                    add.push_str(&xml);
                } else {
                    let pos = at(SCENE, FIRST_EFFECT);
                    edits.push((pos..pos, xml));
                }
            }
        }
        if !add.is_empty() {
            props.insert(edits, at(LINE, FIRST_EFFECT), add)?;
        }
        for t in slots[PAINT..].iter().flatten().filter(|t| t.foreign) {
            if edits[first..]
                .iter()
                .any(|(range, _)| range.start == t.start && !range.is_empty())
            {
                return Err(super::invalid(
                    "the selected drawing property contains extension markup",
                ));
            }
        }
        Ok(())
    }
}
