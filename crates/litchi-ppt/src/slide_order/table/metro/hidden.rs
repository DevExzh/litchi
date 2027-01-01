//! When all origins on an edge disappear, a native table needs its own
//! DrawingML frame or PowerPoint imports it as a group of ordinary shapes.
use super::{TableShape, emu, text_body};

use litchi_opc::{OpcPackage, PackURI};

pub(super) fn package(frame: String) -> Option<OpcPackage> {
    let mut package = OpcPackage::new();
    for (part,kind,rel,data) in [
        ("/drs/e2oDoc.xml","application/vnd.ms-office.DrsE2oDoc+xml","http://schemas.microsoft.com/office/2006/relationships/graphicFrameDoc",frame.into_bytes()),
        ("/drs/downrev.xml","application/vnd.ms-office.DrsDownRev+xml","http://schemas.microsoft.com/office/2006/relationships/downRev",br#"<a:downRevStg xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" shapeCheckSum="" textCheckSum="" shapeId="0" ver="1"/>"#.to_vec()),
    ] {
        package.try_add_owned_xml_part_bytes(PackURI::new(part).ok()?,kind.to_owned(),data.into()).ok()?;
        package.relate_to(part,rel);
    }
    Some(package)
}

pub(super) fn frame(table: &TableShape, scale: super::super::Scale) -> Option<String> {
    let mut xml = format!(
        r#"<p:E2oFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:nvGraphicFramePr><p:cNvPr id="{}" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="{}" y="{}"/><a:ext cx="0" cy="0"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>"#,
        table.id(),
        emu(table.left(), scale[0]),
        emu(table.top(), scale[1])
    );
    for _ in 0..table.columns() {
        xml.push_str("<a:gridCol w=\"0\"/>")
    }
    xml.push_str("</a:tblGrid>");
    for r in 0..table.rows() {
        xml.push_str("<a:tr h=\"0\">");
        for c in 0..table.columns() {
            xml.push_str("<a:tc>");
            text_body(&mut xml, "", table.cell(r, c)?)?;
            xml.push_str("<a:tcPr/></a:tc>");
        }
        xml.push_str("</a:tr>");
    }
    xml.push_str("</a:tbl></a:graphicData></a:graphic></p:E2oFrame>");
    Some(xml)
}
