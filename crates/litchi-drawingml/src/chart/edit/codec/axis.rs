//! Patch only the requested axis leaves, in schema order.
use super::{
    Document, Error,
    NamespaceKind::{Chart, Drawing},
    Result,
    order::{Update, drawing_prefix},
    remove_node, replace_range,
};
use crate::chart::edit::AxisChange;

fn child_namespace(local: &[u8]) -> super::NamespaceKind {
    match local {
        b"txPr" | b"p" | b"pPr" | b"defRPr" | b"spPr" | b"ln" => Drawing,
        _ => Chart,
    }
}

fn validate(change: &AxisChange) -> Result<()> {
    use AxisChange as C;
    let text_ok = |text: &str| {
        !text.is_empty() && text.len() <= crate::chart::Limits::DEFAULT.max_text_bytes && !text.chars().any(|ch|matches!(ch, '\0'..='\u{8}'|'\u{b}'|'\u{c}'|'\u{e}'..='\u{1f}'|'\u{fffe}'|'\u{ffff}'))
    };
    let valid = match change {
        C::Format(text) => text_ok(text) && text.encode_utf16().take(256).count() <= 255,
        C::MajorUnit(v) | C::MinorUnit(v) => v.is_finite() && *v > 0.0,
        C::LogBase(v) => v.is_none_or(|base| (2.0..=1000.0).contains(&base)),
        C::LabelOffset(n) => *n <= 1000,
        C::TickLabelSkip(n) => (1..=65535).contains(n),
        C::Rotation(v) => (-5400000..=5400000).contains(v),
        C::Font(size, _, name) => {
            size.is_none_or(|n| (100..=400000).contains(&n)) && name.as_deref().is_none_or(text_ok)
        },
        C::Line(Some(line)) => line.width.is_none_or(|n| (0.0..=1584.0).contains(&n)),
        C::CrossesAt(n) => n.is_finite(),
        _ => true,
    };
    if !valid {
        return Err(Error::Invalid("invalid chart axis property value".into()));
    }
    Ok(())
}

fn field(change: &AxisChange) -> Option<&'static str> {
    use AxisChange as C;
    Some(match change {
        C::Visible(_) => "delete",
        C::MajorGridlines(_) => "majorGridlines",
        C::MinorGridlines(_) => "minorGridlines",
        C::MajorUnit(_) => "majorUnit",
        C::MinorUnit(_) => "minorUnit",
        C::Format(_) => "numFmt",
        _ => return None,
    })
}

// These leaves are independent. Resolve their offsets against the same
// source and validate the combined result once, as for worksheet series.
pub(crate) fn fields(
    xml: &[u8],
    changes: &[(u32, AxisChange)],
    worksheet: bool,
) -> Result<Option<Vec<u8>>> {
    let Some(&(id, _)) = changes.first() else {
        return Ok(None);
    };
    let mut ordered = Vec::new();
    for (target, change) in changes {
        let Some(name) = field(change) else {
            return Ok(None);
        };
        if *target != id || ordered.iter().any(|&c| field(c) == Some(name)) {
            return Ok(None);
        }
        validate(change)?;
        ordered.push(change);
    }
    let doc = Document::index(xml, true)?;
    // Each field can insert at most one node. Near the node limit, let
    // the full transaction check the exact count after each edit.
    if doc.count + ordered.len() > super::validation::MAX_XML_NODES {
        return Ok(None);
    }
    let axis = doc.axis(xml, id)?;
    let parent = &doc.node(axis).local;
    let sequence = super::order::sequence(parent);
    ordered.sort_by_key(|change| {
        sequence
            .split_ascii_whitespace()
            .position(|s| Some(s) == field(change))
    });
    Update {
        xml,
        doc: &doc,
        worksheet,
    }
    .axis_fields(axis, &ordered)
    .map(Some)
}

impl Update<'_> {
    fn axis_fields(&self, axis: usize, changes: &[&AxisChange]) -> Result<Vec<u8>> {
        use AxisChange as C;
        let mut edits = Vec::new();
        for &change in changes {
            let name = field(change).expect("axis leaf");
            let old = self.doc.child(axis, name.as_bytes(), Chart)?;
            let attrs = match change {
                C::MajorGridlines(show) | C::MinorGridlines(show) => {
                    if let Some(i) = old {
                        if !show {
                            let node = self.doc.node(i);
                            edits.push((node.start..node.end, String::new()));
                        }
                        continue;
                    }
                    if !show {
                        continue;
                    }
                    String::new()
                },
                C::Format(code) => {
                    if let Some(i) = old {
                        let code_edit = self.attribute(i, "formatCode", code, false)?;
                        if self.worksheet && code_edit.0.end == 0 {
                            continue;
                        }
                        edits.push(code_edit);
                        edits.push(self.attribute(i, "sourceLinked", "0", false)?);
                        let node = self.doc.node(i);
                        if self.worksheet && node.is_empty() {
                            let qname = String::from_utf8_lossy(&node.qname);
                            edits.push((node.open_end - 2..node.open_end, format!("></{qname}>")));
                        }
                        continue;
                    }
                    format!(
                        r#" formatCode="{}" sourceLinked="0""#,
                        crate::lexical::escape_attribute(code)
                    )
                },
                _ => {
                    let val = match change {
                        C::Visible(show) => {
                            if self.worksheet {
                                let deleted = match old {
                                    Some(i) => !matches!(
                                        self.doc.attribute_from(self.xml, i, b"val")?.as_deref(),
                                        Some(b"0" | b"false")
                                    ),
                                    None => false,
                                };
                                if *show != deleted {
                                    continue;
                                }
                            }
                            u8::from(!show).to_string()
                        },
                        C::MajorUnit(n) | C::MinorUnit(n)
                            if self.doc.node(axis).local == b"valAx" =>
                        {
                            n.to_string()
                        },
                        _ => {
                            return Err(Error::Invalid(
                                "axis interval requires a value axis".into(),
                            ));
                        },
                    };
                    if let Some(i) = old {
                        edits.push(self.attribute(i, "val", &val, true)?);
                        continue;
                    }
                    format!(r#" val="{val}""#)
                },
            };
            let leaf = self.leaf(&self.doc.prefix(self.doc.root), name, &attrs);
            edits.push(self.insert_ordered(axis, name, Chart, leaf)?);
        }
        super::apply_ranges(self.xml, edits)
    }
}

struct Patch {
    xml: Vec<u8>,
    doc: Document,
    axis: usize,
    worksheet: bool,
}

impl Patch {
    fn update(&self) -> Update<'_> {
        Update {
            xml: &self.xml,
            doc: &self.doc,
            worksheet: self.worksheet,
        }
    }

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
        let prefix = if ns == Chart {
            self.doc.prefix(self.doc.root)
        } else {
            self.doc
                .namespace_prefix(ns)
                .ok_or_else(|| Error::Invalid("missing axis namespace".into()))?
        };
        let update = self.update();
        let fragment = update.leaf(&prefix, name, "");
        self.replace(update.insert(parent, name, ns, fragment)?)?;
        get(&self.doc)?.ok_or_else(|| Error::Invalid("missing axis child".into()))
    }

    fn attr(&mut self, node: usize, key: &str, value: &str) -> Result<()> {
        let (range, fragment) = self.update().attribute(node, key, value, true)?;
        if range.end != 0 {
            self.replace(replace_range(&self.xml, range, fragment.as_bytes())?)?;
        }
        Ok(())
    }

    fn val(&mut self, parent: usize, name: &str, value: &str) -> Result<()> {
        let node = self.child(parent, name)?;
        self.attr(node, "val", value)
    }

    fn drawing(&mut self) -> Result<Vec<u8>> {
        let (prefix, amended) = drawing_prefix(&mut self.doc, &self.xml)?;
        if let Some(xml) = amended {
            self.xml = xml;
        }
        Ok(prefix)
    }

    fn apply(&mut self, change: &AxisChange) -> Result<()> {
        use AxisChange as C;
        let axis = self.axis;
        validate(change)?;
        match change {
            C::Visible(_)
            | C::MajorGridlines(_)
            | C::MinorGridlines(_)
            | C::Format(_)
            | C::MajorUnit(_)
            | C::MinorUnit(_) => {
                self.xml = self.update().axis_fields(axis, &[change])?;
                Ok(())
            },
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
            C::Rotation(_) | C::Font(..) => {
                let prefix = self.drawing()?;
                let tx = self.child(axis, "txPr")?;
                let body = self.child(tx, "bodyPr")?;
                let p = self.child(tx, "p")?;
                if let C::Font(size, color, name) = change {
                    let props = self.child(p, "pPr")?;
                    let run = self.child(props, "defRPr")?;
                    if let Some(size) = size {
                        self.attr(run, "sz", &size.to_string())?;
                    }
                    if let Some(color) = color {
                        let fill = self.update().solid_fill(&prefix, (*color).into());
                        self.replace(self.update().fill(run, Some(fill))?)?;
                    }
                    if let Some(name) = name {
                        let latin = self.child(run, "latin")?;
                        self.attr(latin, "typeface", name)?;
                    }
                } else if let C::Rotation(rot) = change {
                    self.attr(body, "rot", &rot.to_string())?;
                }
                Ok(())
            },
            C::Line(line) => {
                let prefix = self.drawing()?;
                let sp = self.child(axis, "spPr")?;
                let ln = self.child(sp, "ln")?;
                let fill = line.as_ref().map_or_else(
                    || self.update().leaf(&prefix, "noFill", ""),
                    |v| self.update().solid_fill(&prefix, v.color.into()),
                );
                self.replace(self.update().fill(ln, Some(fill))?)?;
                if let Some(line) = line {
                    if let Some(w) = line.width {
                        self.attr(ln, "w", &(w * 12700.0).round().to_string())?;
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

pub(crate) fn set(xml: &[u8], id: u32, change: &AxisChange, worksheet: bool) -> Result<Vec<u8>> {
    let doc = Document::index(xml, field(change).is_some())?;
    let axis = doc.axis(xml, id)?;
    let mut patch = Patch {
        xml: xml.to_vec(),
        doc,
        axis,
        worksheet,
    };
    patch.apply(change)?;
    Ok(patch.xml)
}

// A type change can keep edits to the four authored axes. Prove that the
// source differs from its authoring template only inside those axes, then
// retain the original bytes except for a change of plot direction.
pub(crate) fn retain_axes(
    source: &[u8],
    template: Vec<u8>,
    mut target: Vec<u8>,
) -> Result<Option<Vec<u8>>> {
    use crate::chart::authoring::{
        CATEGORY_AXIS_ID, SECONDARY_CATEGORY_ID, SECONDARY_VALUE_ID, VALUE_AXIS_ID,
    };
    let original = Document::parse(source)?;
    let before = Document::parse(&template)?;
    let after = Document::parse(&target)?;
    let mut source_end = source.len();
    let mut template_end = template.len();
    let mut patches = Vec::new();
    for id in [
        SECONDARY_VALUE_ID,
        SECONDARY_CATEGORY_ID,
        VALUE_AXIS_ID,
        CATEGORY_AXIS_ID,
    ] {
        let s = original.axis(source, id)?;
        let a = before.axis(&template, id)?;
        let b = after.axis(&target, id)?;
        let (src, old, new) = (original.node(s), before.node(a), after.node(b));
        if src.end > source_end
            || src.qname != old.qname
            || old.qname != new.qname
            || source[src.end..source_end] != template[old.end..template_end]
        {
            return Ok(None);
        }
        source_end = src.start;
        template_end = old.start;
        let current = &source[src.start..src.end];
        let old_bytes = &template[old.start..old.end];
        if old_bytes == current {
            continue;
        }
        let mut replacement = current.to_vec();
        if old_bytes != &target[new.start..new.end] {
            // If another setting also changes this axis, there is no
            // unambiguous splice. Never drop an axis assignment.
            let position = |doc: &Document, xml: &[u8], parent| {
                let node = doc.child(parent, b"axPos", Chart).ok()??;
                doc.find_attribute(xml, node, b"val").ok()?
            };
            let (Some(old_pos), Some(new_pos), Some(src_pos)) = (
                position(&before, &template, a),
                position(&after, &target, b),
                position(&original, source, s),
            ) else {
                return Ok(None);
            };
            let relative = |v: &super::Attribute, start| {
                v.value_range.start - start..v.value_range.end - start
            };
            if replace_range(old_bytes, relative(&old_pos, old.start), &new_pos.value)?
                != target[new.start..new.end]
            {
                return Ok(None);
            }
            if src_pos.value == old_pos.value {
                replacement =
                    replace_range(current, relative(&src_pos, src.start), &new_pos.value)?;
            }
        }
        patches.push((new.start..new.end, replacement));
    }
    if source[..source_end] != template[..template_end] {
        return Ok(None);
    }
    for (range, body) in patches {
        target = replace_range(&target, range, &body)?;
    }
    Ok(Some(target))
}
