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
    let mut parts = [""; 4];
    let mut count = 0;
    for edge in raw.split(|c: char| c == ',' || c.is_ascii_whitespace()) {
        if edge.is_empty() {
            continue;
        }
        if edge != "auto" && litchi_odf_common::value::length_or_none(edge).is_none() {
            return None;
        }
        *parts.get_mut(count)? = edge;
        count += 1;
    }
    let [t, r, b, l] = parts;
    (count == 4).then_some([l, t, r, b])
}

#[derive(Default)]
pub(super) struct Crop {
    edges: [Option<Length>; 4],
    aggregate: bool,
}

// None denotes a valid percentage that requires the source image size.
// Check every edge before deciding whether warning mode can skip this key.
fn edge(value: &str) -> Result<Option<Length>> {
    let value = value.trim();
    if value == "auto" {
        return Ok(Some(Length::from_emu(0)));
    }
    if let Ok(n) = value.strip_suffix('%').unwrap_or(value).parse::<f64>() {
        if (0.0..=100.0).contains(&n) {
            return Ok((n == 0.0).then_some(Length::from_emu(0)));
        }
        return Err(Error::new(
            Code::InvalidValue,
            "crop percentage outside 0 to 100",
        ));
    }
    Length::parse(value)
        .map(Some)
        .map_err(|_| Error::new(Code::InvalidValue, "a crop edge needs a length"))
}

impl Crop {
    pub(super) fn set(&mut self, index: usize, value: &str) -> Result<()> {
        let mut values = [None; 4];
        let mut count = 0;
        let invalid = || Error::new(Code::InvalidValue, "crop takes one, two or four lengths");
        for part in value.split(',') {
            *values.get_mut(count).ok_or_else(invalid)? = edge(part)?;
            count += 1;
        }
        if count == 3 || index != 0 && count != 1 {
            return Err(invalid());
        }
        if values[..count].contains(&None) {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "ODP crop uses source-image lengths",
            ));
        }
        if self.aggregate || index == 0 && self.edges.iter().any(Option::is_some) {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "crop conflicts with individual crop edges",
            ));
        }
        if index == 0 {
            self.edges = match values {
                [a, None, ..] => [a; 4],
                [a, b, None, ..] => [b, a, b, a],
                all => all,
            };
            self.aggregate = true;
        } else {
            self.edges[index - 1] = values[0];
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
            .map(std::borrow::Cow::Borrowed);
        let mut changed = raw.is_none();
        for (old, proposed) in current.iter_mut().zip(self.edges) {
            let Some(length) = proposed else { continue };
            if Length::parse(old).ok() == Some(length) || old == "auto" && length.emu() == 0 {
                continue;
            }
            *old = odf_length(length).into();
            changed = true;
        }
        if changed {
            let [l, t, r, b] = current.map(|v| if v == "auto" { "0cm".into() } else { v });
            graphic.push((Attr::Clip, format!("rect({t},{r},{b},{l})")));
        }
        Ok(())
    }
}
