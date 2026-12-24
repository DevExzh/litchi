//! Drawing attributes needed together when replaying a connector.
use super::{Object, raw_attributes, unescape};
use crate::scene::{ObjectKind, Scene};

/// Connector routing and attachments, in ODF start/end order.
#[derive(Default)]
pub struct ConnectorRouting {
    /// The draw:type attribute, absent for plain lines.
    pub kind: Option<String>,
    /// Whether the drawing specifies individual segment offsets.
    pub skew: bool,
    /// Target XML identifiers, if attached.
    pub targets: [Option<String>; 2],
    /// Explicit ODF glue points. An absent index lets Impress select the side.
    pub sites: [Option<u32>; 2],
}

impl Scene {
    /// Read the route and both attachments in one pass over the drawing tag.
    #[must_use]
    #[inline(never)]
    pub fn connector_routing(&self, xml: &str, object: &Object) -> ConnectorRouting {
        let mut route = ConnectorRouting::default();
        if object.kind() != ObjectKind::Connector {
            return route;
        }
        let (Some(tag), Some(prefix)) = (xml.get(object.start_tag.clone()), &self.prefixes.draw)
        else {
            return route;
        };
        for (name, value) in raw_attributes(tag.as_bytes()) {
            let Some(local) = name.strip_prefix(prefix.as_bytes()) else {
                continue;
            };
            match local {
                b":type" => route.kind = Some(unescape(value)),
                b":line-skew" => route.skew = true,
                b":start-shape" | b":end-shape" => {
                    route.targets[usize::from(local == b":end-shape")] = Some(unescape(value));
                },
                b":start-glue-point" | b":end-glue-point" => {
                    route.sites[usize::from(local == b":end-glue-point")] =
                        unescape(value).parse().ok();
                },
                _ => {},
            }
        }
        route
    }
}
