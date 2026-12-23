//! ODF 1.3 Part 3 §20.186 defines fo:clip as a rectangle in source-image lengths. Its wire order
//! starts at the top, while the unified crop shorthand starts at the left.
use super::node::Node;
use crate::{Code, Error, Result, format::odf_units::odf_length, node::Value, value::Length};
use litchi_odf_common::drawing::GraphicAttribute as Attr;
use std::borrow::Cow;

pub(super) static KEYS: &[&str] = &["crop", "cropLeft", "cropTop", "cropRight", "cropBottom"];

fn parse(raw: &str) -> Option<[&str; 4]> {
    let mut parts = raw.split(',');
    let [a, b, c, d] = std::array::from_fn(|_| parts.next().map(str::trim));
    let edges = [a?, b?, c?, d?];
    (parts.next().is_none()
        && edges
            .iter()
            .all(|s| *s == "auto" || Length::parse(s).is_ok()))
    .then_some(edges)
}

fn rectangle(raw: &str) -> Option<[&str; 4]> {
    if raw == "auto" {
        return Some(["auto"; 4]);
    }
    let [t, r, b, l] = parse(raw.strip_prefix("rect(")?.strip_suffix(')')?)?;
    Some([l, t, r, b])
}

pub(super) fn read(raw: &str, index: usize) -> Option<Value<'static>> {
    let edges = rectangle(raw)?;
    let text = if index == 0 {
        edges.join(",")
    } else {
        edges[index - 1].to_owned()
    };
    Some(Value::Text(Cow::Owned(text)))
}

#[derive(Default)]
pub(super) struct Crop {
    edges: [Option<String>; 4],
    aggregate: bool,
}

impl Crop {
    pub(super) fn set(&mut self, index: usize, value: &str) -> Result<()> {
        if self.aggregate || index == 0 && self.edges.iter().any(Option::is_some) {
            return Err(Error::new(
                Code::InvalidArgument,
                "crop conflicts with individual crop edges",
            ));
        }
        if index == 0 {
            self.edges = parse(value)
                .ok_or_else(|| {
                    Error::new(
                        Code::InvalidValue,
                        "crop takes four lengths in left, top, right, bottom order",
                    )
                })?
                .map(|v| Some(v.to_owned()));
            self.aggregate = true;
        } else {
            self.edges[index - 1] = Some(value.to_owned());
        }
        Ok(())
    }

    pub(super) fn apply(
        self,
        target: Option<&Node<'_>>,
        graphic: &mut Vec<(Attr, String)>,
    ) -> Result<()> {
        if self.edges.iter().all(Option::is_none) {
            return Ok(());
        }
        let raw = if let Some(node) = target
            && let Some(object) = node.object()
        {
            let file = node.file();
            node.scene()
                .graphic_properties(file.content_xml()?, file.automatic_styles()?, object)
                .and_then(|s| s.get(Attr::Clip))
        } else {
            None
        };
        let mut current = rectangle(raw.as_deref().unwrap_or("rect(0cm,0cm,0cm,0cm)"))
            .ok_or_else(|| {
                Error::new(
                    Code::UnsupportedCapability,
                    "unrecognised picture clipping rectangle",
                )
            })?
            .map(str::to_owned);
        let mut changed = raw.is_none();
        for (old, proposed) in current.iter_mut().zip(self.edges) {
            let Some(value) = proposed else { continue };
            if value == *old {
                continue;
            }
            if value == "auto" {
                *old = value;
            } else {
                let length = Length::parse(&value)
                    .map_err(|_| Error::new(Code::InvalidValue, "a crop edge needs a length"))?;
                if Length::parse(old).ok() == Some(length) {
                    continue;
                }
                *old = odf_length(length);
            }
            changed = true;
        }
        if changed {
            let [l, t, r, b] = current.map(|v| if v == "auto" { "0cm".to_owned() } else { v });
            graphic.push((Attr::Clip, format!("rect({t},{r},{b},{l})")));
        }
        Ok(())
    }
}
