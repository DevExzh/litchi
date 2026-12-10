//! Worksheet and chartsheet drawing parts and their OPC relationships.

use super::opc::{PartSpec, Rel, escape};
use litchi_opc::constants::relationship_type as rt;
use std::{collections::HashMap, fmt::Write as _, sync::Arc};

/// Zero-based cell position and offsets in EMUs.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub struct Marker {
    /// Cell column.
    pub column: u32,
    /// Cell row.
    pub row: u32,
    /// Distance from the cell's left edge.
    pub x: i64,
    /// Distance from the cell's top edge.
    pub y: i64,
}
/// How a worksheet drawing follows changes to its underlying cells.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum Behavior {
    /// Follow both corner cells.
    MoveAndResize,
    /// Follow the first corner and retain size.
    Move,
    /// Retain absolute position and size.
    Fixed,
}
/// Worksheet markers or the absolute viewport of a chartsheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum Anchor {
    /// Two source cell markers.
    Cells {
        /// Upper left.
        from: Marker,
        /// Lower right.
        to: Marker,
        /// Cell resizing behavior.
        behavior: Behavior,
    },
    /// Absolute DrawingML extents in EMU.
    Absolute {
        /// Width.
        width: i64,
        /// Height.
        height: i64,
    },
}
/// One command in a custom DrawingML path.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub enum Command {
    /// Start at the given coordinates.
    Move(i64, i64),
    /// Draw a straight segment.
    Line(i64, i64),
    /// Two control points followed by the endpoint.
    Cubic([(i64, i64); 3]),
    /// Close the subpath.
    Close,
}
/// Custom shape path and its local coordinate system.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub struct Path {
    /// Coordinate width.
    pub width: i64,
    /// Coordinate height.
    pub height: i64,
    /// Draw the fill.
    pub fill: bool,
    /// Draw the outline.
    pub stroke: bool,
    /// Ordered path commands.
    pub commands: Vec<Command>,
}
/// Editable preset or freeform geometry.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub enum Geometry {
    /// DrawingML preset token.
    Preset(&'static str),
    /// Paths in local coordinates.
    Custom(Vec<Path>),
}
/// Content of a spreadsheet drawing object.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub enum Object {
    /// A shape, optionally containing text.
    Shape {
        /// Shape geometry.
        geometry: Geometry,
        /// Solid RGB fill; absent for no fill.
        fill: Option<u32>,
        /// Outline RGB and width in EMUs.
        line: Option<(u32, u32)>,
        /// Plain text with paragraph breaks.
        text: Option<String>,
        /// Whether the shape is a text box.
        text_box: bool,
    },
    /// A referenced media part. Shared image allocations emit a single part.
    Picture {
        /// Native image bytes.
        bytes: Arc<Vec<u8>>,
        /// Image extension.
        extension: &'static str,
        /// MIME type.
        content_type: &'static str,
    },
    /// Serialized DrawingML chart part.
    Chart(Arc<Vec<u8>>),
}
/// An object positioned in a spreadsheet drawing.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub struct Drawing {
    /// Owner-relative anchor.
    pub anchor: Anchor,
    /// Shape name.
    pub name: String,
    /// Alternative text.
    pub description: Option<String>,
    /// Clockwise rotation in 60,000ths of a degree.
    pub rotation: i32,
    /// Horizontal reflection.
    pub flip_h: bool,
    /// Vertical reflection.
    pub flip_v: bool,
    /// Picture, chart or shape.
    pub object: Object,
}

impl Marker {
    /// Cell marker with its horizontal and vertical EMU offsets.
    pub const fn new(column: u32, row: u32, x: i64, y: i64) -> Self {
        Self { column, row, x, y }
    }
}
impl Path {
    /// Empty filled and stroked path in the specified coordinate system.
    pub fn new(width: i64, height: i64) -> Self {
        Self {
            width,
            height,
            fill: true,
            stroke: true,
            commands: Vec::new(),
        }
    }
}
impl Drawing {
    /// An unrotated object at its anchor, with its nonvisual name.
    pub fn new(anchor: Anchor, name: impl Into<String>, object: Object) -> Self {
        Self {
            anchor,
            name: name.into(),
            description: None,
            rotation: 0,
            flip_h: false,
            flip_v: false,
            object,
        }
    }
}

#[derive(Default)]
pub(super) struct Parts {
    media: HashMap<*const Vec<u8>, String>,
    charts: usize,
}

fn marker(xml: &mut String, name: &str, m: Marker) {
    let _ = write!(
        xml,
        "<xdr:{name}><xdr:col>{}</xdr:col><xdr:colOff>{}</xdr:colOff><xdr:row>{}</xdr:row><xdr:rowOff>{}</xdr:rowOff></xdr:{name}>",
        m.column, m.x, m.row, m.y
    );
}

fn point(xml: &mut String, x: i64, y: i64) {
    let _ = write!(xml, "<a:pt x=\"{x}\" y=\"{y}\"/>");
}

fn geometry_xml(xml: &mut String, geometry: &Geometry) {
    match geometry {
        Geometry::Preset(name) => {
            let _ = write!(
                xml,
                "<a:prstGeom prst=\"{}\"><a:avLst/></a:prstGeom>",
                escape(name)
            );
        },
        Geometry::Custom(paths) => {
            xml.push_str("<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"l\" t=\"t\" r=\"r\" b=\"b\"/><a:pathLst>");
            for path in paths {
                let _ = write!(
                    xml,
                    "<a:path w=\"{}\" h=\"{}\" fill=\"{}\" stroke=\"{}\">",
                    path.width,
                    path.height,
                    if path.fill { "norm" } else { "none" },
                    u8::from(path.stroke)
                );
                for command in &path.commands {
                    match command {
                        Command::Move(x, y) => {
                            xml.push_str("<a:moveTo>");
                            point(xml, *x, *y);
                            xml.push_str("</a:moveTo>");
                        },
                        Command::Line(x, y) => {
                            xml.push_str("<a:lnTo>");
                            point(xml, *x, *y);
                            xml.push_str("</a:lnTo>");
                        },
                        Command::Cubic(points) => {
                            xml.push_str("<a:cubicBezTo>");
                            for (x, y) in points {
                                point(xml, *x, *y);
                            }
                            xml.push_str("</a:cubicBezTo>");
                        },
                        Command::Close => xml.push_str("<a:close/>"),
                    }
                }
                xml.push_str("</a:path>");
            }
            xml.push_str("</a:pathLst></a:custGeom>");
        },
    }
}

fn solid(xml: &mut String, color: u32) {
    let _ = write!(
        xml,
        "<a:solidFill><a:srgbClr val=\"{:06X}\"/></a:solidFill>",
        color & 0xFFFFFF
    );
}

impl Parts {
    pub(super) fn append(
        &mut self,
        drawings: &[Drawing],
        number: usize,
        parts: &mut Vec<PartSpec>,
    ) {
        if drawings.is_empty() {
            return;
        }
        let mut xml = String::from(
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
        );
        let mut rels = Vec::new();
        for (i, d) in drawings.iter().enumerate() {
            let end = match d.anchor {
                Anchor::Cells { from, to, behavior } => {
                    let edit = match behavior {
                        Behavior::MoveAndResize => "twoCell",
                        Behavior::Move => "oneCell",
                        Behavior::Fixed => "absolute",
                    };
                    let _ = write!(xml, "<xdr:twoCellAnchor editAs=\"{edit}\">");
                    marker(&mut xml, "from", from);
                    marker(&mut xml, "to", to);
                    "</xdr:twoCellAnchor>"
                },
                Anchor::Absolute { width, height } => {
                    let _ = write!(
                        xml,
                        "<xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/><xdr:ext cx=\"{width}\" cy=\"{height}\"/>"
                    );
                    "</xdr:absoluteAnchor>"
                },
            };
            let mut nv = format!("<xdr:cNvPr id=\"{}\" name=\"{}\"", i + 1, escape(&d.name));
            if let Some(description) = &d.description {
                let _ = write!(nv, " descr=\"{}\"", escape(description));
            }
            nv.push_str("/>");
            let xfrm = if d.rotation != 0 || d.flip_h || d.flip_v {
                format!(
                    "<a:xfrm rot=\"{}\" flipH=\"{}\" flipV=\"{}\"/>",
                    d.rotation,
                    u8::from(d.flip_h),
                    u8::from(d.flip_v)
                )
            } else {
                String::new()
            };
            match &d.object {
                Object::Picture {
                    bytes,
                    extension,
                    content_type,
                } => {
                    let id = rels.len() + 1;
                    let next = self.media.len() + 1;
                    let media = self.media.entry(Arc::as_ptr(bytes)).or_insert_with(|| {
                        let media = format!("image{next}.{extension}");
                        parts.push(PartSpec {
                            name: format!("/xl/media/{media}"),
                            content_type,
                            data: bytes.clone(),
                            rels: Vec::new(),
                        });
                        media
                    });
                    rels.push(Rel {
                        id: format!("rId{id}"),
                        kind: rt::IMAGE,
                        target: format!("../media/{media}"),
                        external: false,
                    });
                    let _ = write!(
                        xml,
                        "<xdr:pic><xdr:nvPicPr>{nv}<xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed=\"rId{id}\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>{xfrm}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>"
                    );
                },
                Object::Shape {
                    geometry,
                    fill,
                    line,
                    text,
                    text_box,
                } => {
                    let _ = write!(
                        xml,
                        "<xdr:sp><xdr:nvSpPr>{nv}<xdr:cNvSpPr txBox=\"{}\"/></xdr:nvSpPr><xdr:spPr>{xfrm}",
                        u8::from(*text_box)
                    );
                    geometry_xml(&mut xml, geometry);
                    if let Some(fill) = fill {
                        solid(&mut xml, *fill);
                    } else {
                        xml.push_str("<a:noFill/>");
                    }
                    if let Some((color, width)) = line {
                        let _ = write!(xml, "<a:ln w=\"{width}\">");
                        solid(&mut xml, *color);
                        xml.push_str("</a:ln>");
                    } else {
                        xml.push_str("<a:ln><a:noFill/></a:ln>");
                    }
                    xml.push_str("</xdr:spPr>");
                    if let Some(text) = text {
                        xml.push_str("<xdr:txBody><a:bodyPr/><a:lstStyle/>");
                        for line in text.lines() {
                            let _ =
                                write!(xml, "<a:p><a:r><a:t>{}</a:t></a:r></a:p>", escape(line));
                        }
                        xml.push_str("</xdr:txBody>");
                    }
                    xml.push_str("</xdr:sp>");
                },
                Object::Chart(bytes) => {
                    self.charts += 1;
                    let id = rels.len() + 1;
                    parts.push(PartSpec{name:format!("/xl/charts/chart{}.xml",self.charts),content_type:"application/vnd.openxmlformats-officedocument.drawingml.chart+xml",data:bytes.clone(),rels:Vec::new()});
                    rels.push(Rel {
                        id: format!("rId{id}"),
                        kind: rt::CHART,
                        target: format!("../charts/chart{}.xml", self.charts),
                        external: false,
                    });
                    let _ = write!(
                        xml,
                        "<xdr:graphicFrame><xdr:nvGraphicFramePr>{nv}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"rId{id}\"/></a:graphicData></a:graphic></xdr:graphicFrame>"
                    );
                },
            }
            xml.push_str("<xdr:clientData/>");
            xml.push_str(end);
        }
        xml.push_str("</xdr:wsDr>");
        parts.push(PartSpec {
            name: format!("/xl/drawings/drawing{number}.xml"),
            content_type: "application/vnd.openxmlformats-officedocument.drawing+xml",
            data: xml.into_bytes().into(),
            rels,
        });
    }
}

pub(super) fn reference(xml: &mut String, number: usize, rels: &mut Vec<Rel>) {
    let id = format!("rId{}", rels.len() + 1);
    let _ = write!(xml, "<drawing r:id=\"{id}\"/>");
    rels.push(Rel {
        id,
        kind: rt::DRAWING,
        target: format!("../drawings/drawing{number}.xml"),
        external: false,
    });
}
