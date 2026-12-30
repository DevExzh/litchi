//! Document properties can be addressed directly without enumerating them
//! in root views or wildcard queries.
use super::{Data, Element, ElementKind, FileFormat, Operations};

pub(super) const INDEX: u16 = u16::MAX;

pub(super) fn data(format: FileFormat) -> Data {
    let fields = crate::node::metadata::fields(format);
    let (props, seeds) = if format == FileFormat::Rtf {
        (&fields[..6], &fields[7..])
    } else {
        (fields, &[][..])
    };
    Data {
        kind: ElementKind::Metadata,
        name: "metadata",
        canonical: "metadata",
        aliases: &["metadata"],
        paths: &["/metadata", "/metadata/<property>"],
        props,
        seeds,
        prop_aliases: &[],
        gap: None,
    }
}

pub(super) fn operations(element: &Element) -> Operations {
    Operations {
        get: true,
        query: true,
        add: false,
        remove: false,
        set: element.retains_source != Some(false)
            && !matches!(
                element.adapter.format(),
                FileFormat::Numbers | FileFormat::Keynote
            ),
    }
}
