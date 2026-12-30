//! When all origins on an edge disappear, a native table needs its own
//! DrawingML frame or PowerPoint imports it as a group of ordinary shapes.
use super::{TableShape, emu, text_body};

pub(super) static MEMBERS: &[(&str,&[u8])] = &[
("[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/drs/e2oDoc.xml" ContentType="application/vnd.ms-office.DrsE2oDoc+xml"/><Override PartName="/drs/downrev.xml" ContentType="application/vnd.ms-office.DrsDownRev+xml"/></Types>"#),
("_rels/.rels",br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2006/relationships/downRev" Target="drs/downrev.xml"/><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/graphicFrameDoc" Target="drs/e2oDoc.xml"/></Relationships>"#),
("drs/downrev.xml",br#"<a:downRevStg xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" shapeCheckSum="" textCheckSum="" shapeId="0" ver="1"/>"#)
];

pub(super) fn frame(table: &TableShape) -> Option<String> {
    let mut xml = format!(
        r#"<p:E2oFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:nvGraphicFramePr><p:cNvPr id="{}" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="{}" y="{}"/><a:ext cx="0" cy="0"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>"#,
        table.id(),
        emu(table.left()),
        emu(table.top())
    );
    for _ in 0..table.columns() {
        xml.push_str("<a:gridCol w=\"0\"/>")
    }
    xml.push_str("</a:tblGrid>");
    for r in 0..table.rows() {
        xml.push_str("<a:tr h=\"0\">");
        for c in 0..table.columns() {
            xml.push_str("<a:tc>");
            text_body(&mut xml, table.cell(r, c)?);
            xml.push_str("<a:tcPr/></a:tc>");
        }
        xml.push_str("</a:tr>");
    }
    xml.push_str("</a:tbl></a:graphicData></a:graphic></p:E2oFrame>");
    Some(xml)
}
