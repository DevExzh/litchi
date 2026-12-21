//! Patch only the requested axis leaves, in schema order.
use super::{
    CHART_STRICT, DRAWING_STRICT, DRAWING_TRANSITIONAL, Document, Error,
    NamespaceKind::{Chart, Drawing},
    Result, append_to_parent, element, ensure_namespace, insert_at, remove_node,
    replace_attribute_if_changed, set_fill_in,
};
use crate::chart::edit::AxisChange;

// ECMA-376 Part 1 §21.2. The axis kinds have disjoint tails after crossesAt.
fn order(parent: &[u8]) -> &'static str {
    match parent {
        b"scaling" => "logBase orientation max min extLst",
        b"dispUnits" => "custUnit builtInUnit dispUnitsLbl extLst",
        b"txPr" => "bodyPr lstStyle p",
        b"p" => "pPr r br fld endParaRPr",
        b"pPr" => "defRPr extLst",
        b"defRPr" => "latin ea cs sym hlinkClick hlinkMouseOver rtl extLst",
        b"spPr" => "ln effectLst effectDag scene3d sp3d extLst",
        b"ln" => "prstDash custDash round bevel miter headEnd tailEnd extLst",
        _ => {
            "axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses crossesAt auto lblAlgn lblOffset tickLblSkip tickMarkSkip noMultiLvlLbl crossBetween baseTimeUnit majorUnit majorTimeUnit minorUnit minorTimeUnit dispUnits extLst"
        },
    }
}

fn child_namespace(local: &[u8]) -> super::NamespaceKind {
    match local {
        b"txPr" | b"p" | b"pPr" | b"defRPr" | b"spPr" | b"ln" => Drawing,
        _ => Chart,
    }
}

pub(super) fn insert(
    xml: &[u8],
    doc: &Document,
    parent: usize,
    name: &str,
    fragment: &str,
) -> Result<Vec<u8>> {
    let local = doc.node(parent).local.as_slice();
    let ns = child_namespace(local);
    let mut later = order(local).split_ascii_whitespace();
    later.find(|n| *n == name);
    if let Some(node) = doc.nodes.iter().find(|n| {
        n.parent == Some(parent)
            && later.clone().any(|s| s.as_bytes() == n.local)
            && doc.matches_namespace(n, ns)
    }) {
        return insert_at(xml, node.start, fragment.as_bytes());
    }
    append_to_parent(xml, doc, parent, fragment)
}

struct Patch {
    xml: Vec<u8>,
    doc: Document,
    axis: usize,
}

impl Patch {
    fn replace(&mut self, xml: Vec<u8>) -> Result<()> {
        if self.xml != xml {
            self.doc = Document::parse(&xml)?;
            self.xml = xml;
        }
        Ok(())
    }

    fn remove(&mut self, parent: usize, name: &str) -> Result<()> {
        let ns = child_namespace(&self.doc.node(parent).local);
        if let Some(node) = self.doc.child(parent, name.as_bytes(), ns)? {
            self.replace(remove_node(&self.xml, &self.doc, node)?)?;
        }
        Ok(())
    }

    fn child(&mut self, parent: usize, name: &str) -> Result<usize> {
        let ns = child_namespace(&self.doc.node(parent).local);
        let get = |doc: &Document| {
            if name == "p" {
                Ok(doc.children(parent, b"p", Drawing).first().copied())
            } else {
                doc.child(parent, name.as_bytes(), ns)
            }
        };
        if let Some(node) = get(&self.doc)? {
            return Ok(node);
        }
        let prefix = self
            .doc
            .namespace_prefix(ns)
            .ok_or_else(|| Error::Invalid("missing axis namespace".into()))?;
        let fragment = element(&prefix, name, "", "");
        self.replace(insert(&self.xml, &self.doc, parent, name, &fragment)?)?;
        get(&self.doc)?.ok_or_else(|| Error::Invalid("missing axis child".into()))
    }

    fn attr(&mut self, node: usize, key: &[u8], value: &str) -> Result<()> {
        self.replace(replace_attribute_if_changed(
            &self.xml, &self.doc, node, key, value,
        )?)
    }

    fn val(&mut self, parent: usize, name: &str, value: &str) -> Result<()> {
        let node = self.child(parent, name)?;
        self.attr(node, b"val", value)
    }

    fn drawing(&mut self) -> Result<Vec<u8>> {
        if let Some(prefix) = self.doc.namespace_prefix(Drawing) {
            return Ok(prefix);
        }
        let prefix = if self.doc.namespaces.iter().any(|(p, _)| p == b"a") {
            b"dml".as_slice()
        } else {
            b"a"
        };
        if self.doc.namespaces.iter().any(|(p, _)| p == prefix) {
            return Err(Error::Invalid("no available DrawingML prefix".into()));
        }
        let uri = if self.doc.namespace_uri(&self.doc.node(self.axis).qname) == Some(CHART_STRICT) {
            DRAWING_STRICT
        } else {
            DRAWING_TRANSITIONAL
        };
        self.replace(ensure_namespace(&self.xml, &self.doc, prefix, uri)?)?;
        Ok(prefix.to_owned())
    }

    fn apply(&mut self, change: &AxisChange) -> Result<()> {
        use AxisChange as C;
        let axis = self.axis;
        let kind = self.doc.node(axis).local.as_slice();
        let text_ok = |text: &str| {
            !text.is_empty() && text.len() <= crate::chart::Limits::DEFAULT.max_text_bytes && !text.chars().any(|ch|matches!(ch, '\0'..='\u{8}'|'\u{b}'|'\u{c}'|'\u{e}'..='\u{1f}'|'\u{fffe}'|'\u{ffff}'))
        };
        let valid = match change {
            C::Format(text) => text_ok(text) && text.encode_utf16().take(256).count() <= 255,
            C::MajorUnit(v) | C::MinorUnit(v) => kind == b"valAx" && v.is_finite() && *v > 0.0,
            C::LogBase(v) => {
                kind == b"valAx" && v.is_none_or(|base| (2.0..=1000.0).contains(&base))
            },
            C::CrossBetween(_) | C::DisplayUnits(_) => kind == b"valAx",
            C::LabelOffset(n) => matches!(kind, b"catAx" | b"dateAx") && *n <= 1000,
            C::TickLabelSkip(n) => matches!(kind, b"catAx" | b"serAx") && (1..=65535).contains(n),
            C::Rotation(v) => (-5400000..=5400000).contains(v),
            C::Font(size, _, name) => {
                size.is_none_or(|n| (100..=400000).contains(&n))
                    && name.as_deref().is_none_or(text_ok)
            },
            C::Line(Some(line)) => line.width.is_none_or(|n| (0.0..=1584.0).contains(&n)),
            C::CrossesAt(n) => n.is_finite(),
            _ => true,
        };
        if !valid {
            return Err(Error::Invalid(
                "invalid property for this chart axis".into(),
            ));
        }
        match change {
            C::Visible(v) => self.val(axis, "delete", if *v { "0" } else { "1" }),
            C::MajorGridlines(v) | C::MinorGridlines(v) => {
                let name = if matches!(change, C::MajorGridlines(_)) {
                    "majorGridlines"
                } else {
                    "minorGridlines"
                };
                if *v {
                    self.child(axis, name).map(|_| ())
                } else {
                    self.remove(axis, name)
                }
            },
            C::MajorUnit(n) => self.val(axis, "majorUnit", &n.to_string()),
            C::MinorUnit(n) => self.val(axis, "minorUnit", &n.to_string()),
            C::LabelOffset(n) => self.val(axis, "lblOffset", &n.to_string()),
            C::TickLabelSkip(n) => self.val(axis, "tickLblSkip", &n.to_string()),
            C::Position(v) => self.val(axis, "axPos", v.xml_value()),
            C::MajorTick(v) => self.val(axis, "majorTickMark", v.xml_value()),
            C::MinorTick(v) => self.val(axis, "minorTickMark", v.xml_value()),
            C::TickLabels(v) => self.val(axis, "tickLblPos", v.xml_value()),
            C::CrossBetween(v) => self.val(axis, "crossBetween", v.xml_value()),
            C::Crosses(v) => {
                self.remove(axis, "crossesAt")?;
                self.val(axis, "crosses", v.xml_value())
            },
            C::CrossesAt(v) => {
                self.remove(axis, "crosses")?;
                self.val(axis, "crossesAt", &v.to_string())
            },
            C::Orientation(v) => {
                let s = self.child(axis, "scaling")?;
                self.val(s, "orientation", v.xml_value())
            },
            C::LogBase(v) => {
                let s = self.child(axis, "scaling")?;
                if let Some(v) = v {
                    self.val(s, "logBase", &v.to_string())
                } else {
                    self.remove(s, "logBase")
                }
            },
            C::DisplayUnits(None) => self.remove(axis, "dispUnits"),
            C::DisplayUnits(Some(v)) => {
                let units = self.child(axis, "dispUnits")?;
                self.remove(units, "custUnit")?;
                self.val(units, "builtInUnit", v.xml_value())
            },
            C::Format(code) => {
                let fmt = self.child(axis, "numFmt")?;
                self.attr(fmt, b"sourceLinked", "0")?;
                self.attr(fmt, b"formatCode", code)
            },
            C::Rotation(_) | C::Font(..) => {
                let prefix = self.drawing()?;
                let tx = self.child(axis, "txPr")?;
                let body = self.child(tx, "bodyPr")?;
                let p = self.child(tx, "p")?;
                if let C::Font(size, color, name) = change {
                    let props = self.child(p, "pPr")?;
                    let run = self.child(props, "defRPr")?;
                    if let Some(size) = size {
                        self.attr(run, b"sz", &size.to_string())?;
                    }
                    if let Some(color) = color {
                        let fill = solid(&prefix, *color);
                        self.replace(set_fill_in(
                            &self.xml,
                            &self.doc,
                            run,
                            Some(&fill),
                            &[
                                b"effectLst",
                                b"effectDag",
                                b"highlight",
                                b"uLnTx",
                                b"uLn",
                                b"uFillTx",
                                b"uFill",
                                b"latin",
                                b"ea",
                                b"cs",
                                b"sym",
                                b"hlinkClick",
                                b"hlinkMouseOver",
                                b"rtl",
                                b"extLst",
                            ],
                        )?)?;
                    }
                    if let Some(name) = name {
                        let latin = self.child(run, "latin")?;
                        self.attr(latin, b"typeface", name)?;
                    }
                } else if let C::Rotation(rot) = change {
                    self.attr(body, b"rot", &rot.to_string())?;
                }
                Ok(())
            },
            C::Line(line) => {
                let prefix = self.drawing()?;
                let sp = self.child(axis, "spPr")?;
                let ln = self.child(sp, "ln")?;
                let fill = line.as_ref().map_or_else(
                    || element(&prefix, "noFill", "", ""),
                    |v| solid(&prefix, v.color),
                );
                self.replace(set_fill_in(
                    &self.xml,
                    &self.doc,
                    ln,
                    Some(&fill),
                    &[
                        b"prstDash",
                        b"custDash",
                        b"round",
                        b"bevel",
                        b"miter",
                        b"headEnd",
                        b"tailEnd",
                        b"extLst",
                    ],
                )?)?;
                if let Some(line) = line {
                    if let Some(w) = line.width {
                        self.attr(ln, b"w", &(w * 12700.0).round().to_string())?;
                    }
                    if let Some(dash) = &line.dash {
                        self.remove(ln, "custDash")?;
                        self.val(ln, "prstDash", &dash.to_string())?;
                    }
                }
                Ok(())
            },
        }
    }
}

fn solid(prefix: &[u8], color: crate::color::Rgb) -> String {
    element(
        prefix,
        "solidFill",
        "",
        &element(prefix, "srgbClr", &format!(r#" val="{color}""#), ""),
    )
}

pub(crate) fn set(xml: &[u8], id: u32, change: &AxisChange) -> Result<Vec<u8>> {
    let doc = Document::parse(xml)?;
    let axis = doc.axis(xml, id)?;
    let mut patch = Patch {
        xml: xml.to_vec(),
        doc,
        axis,
    };
    patch.apply(change)?;
    Ok(patch.xml)
}
