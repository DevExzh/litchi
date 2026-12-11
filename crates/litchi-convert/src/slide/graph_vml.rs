//! PowerPoint 2007 preview drawings for Graph objects carried through from PPT.

use crate::error::{Error, Result};
use litchi_core::FileFormat;
use litchi_opc::{
    BlobPart, OpcPackage, PackURI, Part,
    constants::{content_type as ct, relationship_type as rt},
};
use roxmltree::{Document, Node, ParsingOptions};
use std::fmt::Write as _;

const P: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CHOICE: &str = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="v" xmlns:v="urn:schemas-microsoft-com:vml">"#;
const PICTURE_TYPE: &str = concat!(
    r#"<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" "#,
    r#"path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/>"#,
    r#"<v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/>"#,
    r#"<v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/>"#,
    r#"<v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/>"#,
    r#"<v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/>"#,
    r#"<v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/></v:formulas>"#,
    r#"<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype>"#
);

fn is_graph(program: Option<&str>) -> bool {
    program
        .and_then(|p| p.split('.').next())
        .is_some_and(|p| p.eq_ignore_ascii_case("MSGraph"))
}

fn invalid(err: impl std::fmt::Display) -> Error {
    Error::write(
        FileFormat::Pptx,
        litchi_pptx::Error::Invalid(err.to_string()),
    )
}

fn child<'a, 'input>(node: Node<'a, 'input>, ns: &str, name: &str) -> Option<Node<'a, 'input>> {
    node.children().find(|n| n.has_tag_name((ns, name)))
}

fn points(node: Node<'_, '_>, attr: &str) -> Result<f64> {
    node.attribute(attr)
        .and_then(|v| v.parse::<i64>().ok())
        .map(|emu| emu as f64 / 12_700.0)
        .ok_or_else(|| invalid("missing Graph preview extent or position"))
}

/// The assembler has assigned the real slide and image relationship IDs at
/// this point. A slide owns one VML drawing, whose local image relationships
/// resolve to the same media parts as the modern previews.
pub(super) fn add_previews(opc: &mut OpcPackage) -> Result<()> {
    // A master or layout can own an object just as a slide can. Keep the
    // drawing relationship with the part that owns its modern preview.
    let mut owners = opc
        .iter_parts()
        .filter(|part| {
            part.rels()
                .iter()
                .any(|rel| !rel.is_external() && rel.reltype() == rt::OLE_OBJECT)
        })
        .map(|part| part.partname().clone())
        .collect::<Vec<_>>();
    owners.sort_unstable_by(|a, b| a.as_str().cmp(b.as_str()));
    let mut id = 1025usize;
    for (index, name) in owners.into_iter().enumerate() {
        let part = opc.get_part(&name).map_err(invalid)?;
        let xml = std::str::from_utf8(part.blob()).map_err(invalid)?;
        let tree = Document::parse_with_options(
            xml,
            ParsingOptions {
                nodes_limit: u32::try_from(xml_minifier::audit::Limits::default().max_events())
                    .unwrap_or(u32::MAX),
                ..ParsingOptions::default()
            },
        )
        .map_err(invalid)?;
        let vml_name =
            PackURI::new(format!("/ppt/drawings/vmlDrawing{}.vml", index + 1)).map_err(invalid)?;
        let mut vml = BlobPart::new(vml_name.clone(), ct::OFC_VML_DRAWING.into(), Vec::new());
        let mut shapes = String::new();
        let mut markup = String::new();
        let mut cursor = 0;
        let first_id = id;
        for obj in tree.descendants().filter(|n| {
            n.has_tag_name((P, "oleObj"))
                && is_graph(n.attribute("progId"))
                && n.parent_element()
                    .is_some_and(|parent| parent.has_tag_name((A, "graphicData")))
        }) {
            let Some(pic) = child(obj, P, "pic") else {
                continue;
            };
            let embed =
                child(obj, P, "embed").ok_or_else(|| invalid("Graph preview has no embedding"))?;
            let image = child(pic, P, "blipFill")
                .and_then(|n| child(n, A, "blip"))
                .and_then(|n| n.attribute((R, "embed")))
                .and_then(|r| part.rels().get(r))
                .filter(|r| !r.is_external() && r.reltype() == rt::IMAGE)
                .ok_or_else(|| invalid("Graph preview has no internal image relationship"))?
                .target_partname()
                .map_err(invalid)?;
            let rel = vml.relate_to(&image.relative_ref(vml_name.base_uri()), rt::IMAGE);
            let xf = obj
                .ancestors()
                .find(|n| n.has_tag_name((P, "graphicFrame")))
                .and_then(|frame| child(frame, P, "xfrm"))
                .ok_or_else(|| invalid("Graph object frame has no transform"))?;
            let off =
                child(xf, A, "off").ok_or_else(|| invalid("Graph preview has no position"))?;
            let ext = child(xf, A, "ext").ok_or_else(|| invalid("Graph preview has no extent"))?;
            let (x, y, w, h) = (
                points(off, "x")?,
                points(off, "y")?,
                points(ext, "cx")?,
                points(ext, "cy")?,
            );
            let mut style =
                format!("position:absolute;left:{x}pt;top:{y}pt;width:{w}pt;height:{h}pt");
            if let Some(rotation) = xf.attribute("rot") {
                let degrees = rotation.parse::<i64>().map_err(invalid)? as f64 / 60_000.0;
                let _ = write!(style, ";rotation:{degrees}");
            }
            match (xf.attribute("flipH"), xf.attribute("flipV")) {
                (Some("1"), Some("1")) => style.push_str(";flip:xy"),
                (Some("1"), _) => style.push_str(";flip:x"),
                (_, Some("1")) => style.push_str(";flip:y"),
                _ => {},
            }
            let _ = write!(
                shapes,
                r##"<v:shape id="_x0000_s{id}" type="#_x0000_t75" style="{style}"><v:fill on="f"/><v:stroke on="f"/><v:imagedata o:relid="{rel}" o:title=""/></v:shape>"##
            );
            let span = obj.range();
            markup.push_str(&xml[cursor..span.start]);
            markup.push_str(CHOICE);
            let tag = xml[span.start..embed.range().start]
                .trim_end()
                .strip_suffix('>')
                .ok_or_else(|| invalid("Graph preview has an invalid object start tag"))?;
            let _ = write!(markup, r#"{tag} spid="_x0000_s{id}">"#);
            markup.push_str(&xml[embed.range()]);
            markup.push_str("</p:oleObj></mc:Choice><mc:Fallback>");
            markup.push_str(&xml[span.clone()]);
            markup.push_str("</mc:Fallback></mc:AlternateContent>");
            cursor = span.end;
            id += 1;
        }
        if cursor == 0 {
            continue;
        }
        markup.push_str(&xml[cursor..]);
        let blocks = (first_id / 1024..=(id - 1) / 1024)
            .map(|n| n.to_string())
            .collect::<Vec<_>>()
            .join(",");
        vml.set_blob(format!(r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="{blocks}"/></o:shapelayout>{PICTURE_TYPE}{shapes}</xml>"#).into_bytes());
        let owner = opc.get_part_mut(&name).map_err(invalid)?;
        owner.set_blob(markup.into_bytes());
        owner.relate_to(&vml_name.relative_ref(name.base_uri()), rt::VML_DRAWING);
        opc.try_add_part(Box::new(vml)).map_err(invalid)?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::slide::model::{
        Deck, Image, ImageRef, Master, Opaque, OpaquePayload, PictureFormat, Shape, ShapeKind,
        Slide,
    };

    #[test]
    fn slide_and_master_each_own_their_graph_previews() {
        let mut graph = Shape::new(
            5,
            ShapeKind::Opaque {
                what: Opaque::OleObject,
                fallback: Some(ImageRef(0)),
                payload: Some(OpaquePayload {
                    bytes: vec![1],
                    content_type: ct::OFC_OLE_OBJECT.into(),
                    media_kind: None,
                    target: None,
                }),
            },
        );
        graph.ole_program = Some("MSGraph.Chart.8".into());
        let deck = Deck {
            masters: vec![Master {
                shapes: vec![graph.clone()],
                ..Default::default()
            }],
            slides: vec![Slide {
                shapes: vec![graph.clone(), graph],
                ..Default::default()
            }],
            images: vec![Image {
                kind: PictureFormat::Png,
                bytes: vec![137, 80, 78, 71],
            }],
            ..Default::default()
        };
        let mut opc = litchi_pptx::authoring::assemble(deck).unwrap();
        add_previews(&mut opc).unwrap();
        let mut seen = std::collections::HashSet::new();
        for (path, count) in [
            ("/ppt/slideMasters/slideMaster1.xml", 1),
            ("/ppt/slides/slide1.xml", 2),
        ] {
            let part = opc.get_part(&PackURI::new(path).unwrap()).unwrap();
            let slide = Document::parse(std::str::from_utf8(part.blob()).unwrap()).unwrap();
            let ids = slide
                .descendants()
                .filter(|n| n.has_tag_name((P, "oleObj")))
                .filter_map(|n| n.attribute("spid"))
                .collect::<Vec<_>>();
            assert_eq!(ids.len(), count);
            let rels = part
                .rels()
                .iter()
                .filter(|rel| rel.reltype() == rt::VML_DRAWING)
                .collect::<Vec<_>>();
            assert_eq!(rels.len(), 1);
            let drawing = rels[0].target_partname().unwrap();
            assert!(seen.insert(drawing.clone()));
            let vml = opc.get_part(&drawing).unwrap();
            let tree = Document::parse(std::str::from_utf8(vml.blob()).unwrap()).unwrap();
            let shapes = tree
                .descendants()
                .filter(|n| n.has_tag_name(("urn:schemas-microsoft-com:vml", "shape")))
                .filter_map(|n| n.attribute("id"))
                .collect::<Vec<_>>();
            assert_eq!(shapes, ids);
        }
    }
}
