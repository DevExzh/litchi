//! Objects omitted from XLSB. Follow only relationship metadata, including
//! drawings attached to charts, without decoding any additional payloads.

use crate::report::Category;
use litchi_opc::{OpcPackage, Relationship, Relationships, constants::relationship_type as rt};

fn links<'a>(opc: &'a OpcPackage, rel: &Relationship) -> Option<&'a Relationships> {
    let uri = rel.target_partname().ok()?;
    Some(opc.part_metadata(&uri)?.rels())
}

pub(super) fn omitted(opc: &OpcPackage, rels: &Relationships) -> Vec<Category> {
    let mut kinds = Vec::new();
    let mut note = |kind| {
        if !kinds.contains(&kind) {
            kinds.push(kind);
        }
    };
    for link in rels.iter().filter(|r| !r.is_external()) {
        match link.reltype() {
            rt::PIVOT_TABLE | rt::STRICT_PIVOT_TABLE => note(Category::Pivots),
            rt::OLE_OBJECT | rt::STRICT_OLE_OBJECT | rt::PACKAGE | rt::STRICT_PACKAGE => {
                note(Category::EmbeddedObjects)
            },
            rt::IMAGE | rt::STRICT_IMAGE => note(Category::Images),
            rt::DRAWING | rt::STRICT_DRAWING => {
                let Some(drawing) = links(opc, link) else {
                    continue;
                };
                for item in drawing.iter().filter(|r| !r.is_external()) {
                    if matches!(item.reltype(), rt::IMAGE | rt::STRICT_IMAGE) {
                        note(Category::Images);
                    } else if matches!(item.reltype(), rt::CHART | rt::STRICT_CHART)
                        && let Some(chart) = links(opc, item)
                    {
                        for extra in chart
                            .iter()
                            .filter(|r| !r.is_external() && r.reltype() == rt::CHART_USER_SHAPES)
                        {
                            note(Category::Shapes);
                            if links(opc, extra).is_some_and(|rels| {
                                rels.iter()
                                    .any(|r| matches!(r.reltype(), rt::IMAGE | rt::STRICT_IMAGE))
                            }) {
                                note(Category::Images);
                            }
                        }
                    }
                }
            },
            typ => match typ.rsplit('/').next() {
                Some("control" | "ctrlProp") => note(Category::Controls),
                Some("slicer" | "timeline") => note(Category::Slicers),
                Some("queryTable") => note(Category::ExternalLinks),
                _ => {},
            },
        }
    }
    kinds.sort_unstable();
    kinds
}
