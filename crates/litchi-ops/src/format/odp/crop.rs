//! ODF 1.3 Part 3 §20.186 defines fo:clip as a rectangle in source-image lengths. Its wire order
//! starts at the top, while the unified crop shorthand starts at the left.
use super::node::Node;
use crate::{Code, Error, Result, format::odf_units::odf_length, value::Length};
use litchi_odf_common::drawing::GraphicAttribute as Attr;

pub(super) static KEYS: &[&str] = &["crop", "cropLeft", "cropTop", "cropRight", "cropBottom"];

// Read a producer rectangle once for all five properties. ODF 1.2 and
// later use commas. Older producers also wrote space-separated lengths.
pub(super) fn rectangle(raw: &str) -> Option<[&str; 4]> {
    if raw == "auto" {
        return Some(["auto"; 4]);
    }
    let raw = raw.trim().strip_prefix("rect(")?.strip_suffix(')')?;
    let mut parts = raw
        .split([',', ' ', '\t', '\n', '\r'])
        .filter(|s| !s.is_empty());
    let [t, r, b, l] = std::array::from_fn(|_| parts.next());
    let edges = [l?, t?, r?, b?];
    (parts.next().is_none()
        && edges
            .iter()
            .all(|s| *s == "auto" || litchi_odf_common::value::length_or_none(s).is_some()))
    .then_some(edges)
}

#[derive(Default)]
pub(super) struct Crop {
    edges: [Option<Length>; 4],
    aggregate: bool,
}

fn edge(value: &str) -> Result<Length> {
    let value = value.trim();
    if value == "auto" {
        return Ok(Length::from_emu(0));
    }
    if let Ok(n) = value.strip_suffix('%').unwrap_or(value).parse::<f64>() {
        if n == 0.0 {
            return Ok(Length::from_emu(0));
        }
        if (0.0..=100.0).contains(&n) {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "ODP crop uses source-image lengths",
            ));
        }
        return Err(Error::new(
            Code::InvalidValue,
            "crop percentage outside 0 to 100",
        ));
    }
    Length::parse(value).map_err(|_| Error::new(Code::InvalidValue, "a crop edge needs a length"))
}

impl Crop {
    pub(super) fn set(&mut self, index: usize, value: &str) -> Result<()> {
        if self.aggregate || index == 0 && self.edges.iter().any(Option::is_some) {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "crop conflicts with individual crop edges",
            ));
        }
        if index == 0 {
            let mut parts = value.split(',');
            let a = edge(parts.next().unwrap_or_default())?;
            self.edges = match (parts.next(), parts.next(), parts.next(), parts.next()) {
                (None, None, None, None) => [Some(a); 4],
                (Some(b), None, None, None) => {
                    let b = edge(b)?;
                    [Some(b), Some(a), Some(b), Some(a)]
                },
                (Some(b), Some(c), Some(d), None) => {
                    [Some(a), Some(edge(b)?), Some(edge(c)?), Some(edge(d)?)]
                },
                _ => {
                    return Err(Error::new(
                        Code::InvalidValue,
                        "crop takes one, two or four lengths",
                    ));
                },
            };
            self.aggregate = true;
        } else {
            self.edges[index - 1] = Some(edge(value)?);
        }
        Ok(())
    }

    pub(super) fn apply(
        self,
        target: Option<&Node<'_>>,
        graphic: &mut Vec<(Attr, String)>,
    ) -> Result<()> {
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
                    Code::UnsupportedProperty,
                    "unrecognised picture clipping rectangle",
                )
            })?
            .map(str::to_owned);
        let mut changed = raw.is_none();
        for (old, proposed) in current.iter_mut().zip(self.edges) {
            let Some(length) = proposed else { continue };
            if Length::parse(old).ok() == Some(length) || old == "auto" && length.emu() == 0 {
                continue;
            }
            *old = odf_length(length);
            changed = true;
        }
        if changed {
            let [l, t, r, b] = current.map(|v| if v == "auto" { "0cm".to_owned() } else { v });
            graphic.push((Attr::Clip, format!("rect({t},{r},{b},{l})")));
        }
        Ok(())
    }
}
