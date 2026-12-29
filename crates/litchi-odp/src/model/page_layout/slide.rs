//! Define the layout references that a replay adds to a new deck.
use super::{Layout, Result, StylesSite, make_error, mutation_sites, parse, write_layout};
use crate::core::OwnedPackage;
use crate::scene::Change;
use litchi_odf_common::core::{AuthoredXmlFragment, XmlSourcePart, XmlSplicePublication};
use std::collections::HashSet;

pub(crate) fn additions<'a>(scene: &crate::scene::Scene, changes: &'a [Change]) -> Vec<&'a str> {
    changes
        .iter()
        .filter_map(|change| match change {
            Change::SetPageLayout {
                name: Some(name),
                page,
            } if scene.page(*page)?.layout() != Some(name) => Some(name.as_str()),
            _ => None,
        })
        .collect()
}

pub(crate) fn define(bytes: Vec<u8>, names: Vec<&str>) -> Result<Vec<u8>> {
    if names.is_empty() {
        return Ok(bytes);
    }
    let source = OwnedPackage::from_bytes(bytes)?;
    let part = XmlSourcePart::load(&source, "styles.xml")?;
    let xml =
        std::str::from_utf8(part.bytes()).map_err(|_| make_error("invalid ODP styles.xml"))?;
    let layouts = parse(xml)?;
    let mut defined: HashSet<_> = layouts.layouts.iter().map(|l| l.name.as_str()).collect();
    let mut added = String::new();
    for name in names {
        if defined.insert(name) {
            write_layout(&mut added, &Layout::new(name)?, true);
        }
    }
    if added.is_empty() {
        drop(part);
        let bytes = source.shared_bytes();
        drop(source);
        return Ok(std::sync::Arc::unwrap_or_clone(bytes));
    }
    let mut publication = XmlSplicePublication::new(part.clone());
    match mutation_sites(xml, "")?.1 {
        StylesSite::Content { insertion } => {
            let proof = part.checked_range(insertion..insertion, b"")?;
            publication.replace(proof, AuthoredXmlFragment::markup(added.into_bytes())?)?;
        },
        StylesSite::Empty { span, qname } => {
            let raw = &xml[span.start..span.end];
            let expanded = format!("{}>{added}</{qname}>", &raw[..raw.len() - 2]);
            publication.expand_empty(
                part.checked_range(span.start..span.end, raw.as_bytes())?,
                expanded.into_bytes(),
            )?;
        },
    }
    litchi_odf_common::package::edit::replace_styles_xml_spliced(&source, publication)
}
