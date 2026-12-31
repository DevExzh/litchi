//! Namespace-aware chart and DrawingML edits on direct children.
use super::*;
use NamespaceKind::{Chart, Drawing};

// ECMA-376 Part 1 §21.2. The union of the series sequences is ordered
// consistently. Each family admits only a subset of these children.
pub(super) fn sequence(parent: &[u8]) -> &'static str {
    match parent {
        b"chartSpace" => {
            "date1904 lang roundedCorners AlternateContent style clrMapOvr pivotSource protection chart spPr txPr externalData printSettings userShapes extLst"
        },
        b"chart" => {
            "title autoTitleDeleted pivotFmts view3D floor sideWall backWall plotArea legend plotVisOnly dispBlanksAs showDLblsOverMax extLst"
        },
        b"view3D" => "rotX hPercent rotY depthPercent rAngAx perspective extLst",
        b"title" => "tx layout overlay spPr txPr extLst",
        b"legend" => "legendPos legendEntry layout overlay spPr txPr extLst",
        b"plotArea" => "dTable spPr extLst",
        b"layout" => "manualLayout extLst",
        b"manualLayout" => "layoutTarget xMode yMode wMode hMode x y w h extLst",
        b"axis" => {
            "catScaling valScaling title units majorGridlines minorGridlines majorTickMarks minorTickMarks tickLabels numFmt spPr txPr extLst"
        },
        b"plotAreaRegion" => "plotSurface series extLst",
        b"plotSurface" => "spPr extLst",
        b"upDownBars" => "gapWidth upBars downBars extLst",
        b"dLbls" => {
            "dLbl delete numFmt spPr txPr dLblPos showLegendKey showVal showCatName showSerName showPercent showBubbleSize separator showLeaderLines leaderLines extLst"
        },
        group if group.ends_with(b"Chart") => {
            "varyColors ser dLbls dropLines hiLowLines upDownBars marker smooth gapWidth gapDepth overlap splitType splitPos custSplit secondPieSize serLines firstSliceAng holeSize bubble3D bubbleScale showNegBubbles sizeRepresents shape axId extLst"
        },

        b"ser" => {
            "idx order tx spPr invertIfNegative marker pictureOptions explosion dPt dLbls trendline errBars cat val xVal yVal bubbleSize bubble3D shape smooth extLst"
        },
        b"marker" => "symbol size spPr extLst",
        b"dPt" => "idx invertIfNegative marker bubble3D explosion spPr pictureOptions extLst",
        b"spPr" => {
            "xfrm prstGeom custGeom noFill solidFill gradFill blipFill pattFill grpFill ln effectLst effectDag scene3d sp3d extLst"
        },
        b"ln" => {
            "noFill solidFill gradFill pattFill prstDash custDash round bevel miter headEnd tailEnd extLst"
        },
        b"effectLst" => crate::fill::EFFECT_ORDER,
        b"valAx" | b"catAx" | b"dateAx" | b"serAx" => {
            "axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses crossesAt auto lblAlgn lblOffset tickLblSkip tickMarkSkip noMultiLvlLbl crossBetween baseTimeUnit majorUnit majorTimeUnit minorUnit minorTimeUnit dispUnits extLst"
        },
        b"scaling" => "logBase orientation max min extLst",
        b"dispUnits" => "custUnit builtInUnit dispUnitsLbl extLst",
        b"txPr" | b"rich" => "bodyPr lstStyle p",
        b"p" => "pPr r br fld endParaRPr",
        b"pPr" => "defRPr extLst",
        b"defRPr" | b"rPr" | b"endParaRPr" => {
            "ln noFill solidFill gradFill blipFill pattFill grpFill effectLst effectDag highlight uLnTx uLn uFillTx uFill latin ea cs sym hlinkClick hlinkMouseOver rtl extLst"
        },
        b"errBars" => "errDir errBarType errValType noEndCap plus minus val spPr extLst",
        b"trendline" => {
            "name spPr trendlineType order period forward backward intercept dispRSqr dispEq trendlineLbl extLst"
        },
        _ => "",
    }
}

pub(super) struct Update<'a> {
    pub(super) xml: &'a [u8],
    pub(super) doc: &'a Document,
    pub(super) worksheet: bool,
}

impl Update<'_> {
    // Restrict searches to direct children in the selected subtree. In
    // particular, never select a second series inside an extension.
    pub(super) fn children(&self, id: usize) -> impl Iterator<Item = usize> + '_ {
        self.doc.direct(id)
    }

    pub(super) fn find(&self, id: usize, name: &str, ns: NamespaceKind) -> Option<usize> {
        self.children(id).find(|&i| {
            self.doc.node(i).local == name.as_bytes()
                && self.doc.matches_namespace(self.doc.node(i), ns)
        })
    }

    pub(super) fn insert_ordered(
        &self,
        parent: usize,
        name: &str,
        ns: NamespaceKind,
        body: String,
    ) -> Result<(Range<usize>, String)> {
        let p = self.doc.node(parent);
        if p.is_empty() {
            let n = String::from_utf8_lossy(&p.qname);
            return Ok((p.open_end - 2..p.open_end, format!(">{body}</{n}>")));
        }
        let order = if self.doc.extended && parent == self.doc.root {
            "chartData chart spPr txPr clrMapOvr fmtOvrs printSettings extLst"
        } else {
            sequence(&p.local)
        };
        let mut after = order.split_ascii_whitespace();
        after.find(|&x| x == name);
        let at = self
            .children(parent)
            .map(|i| self.doc.node(i))
            .find(|node| {
                (self.doc.matches_namespace(node, ns)
                    || (p.local == b"chartSpace" && node.local == b"AlternateContent"))
                    && after.clone().any(|x| x.as_bytes() == node.local)
            })
            .map_or(
                p.close_start
                    .ok_or_else(|| Error::Invalid("missing chart end tag".into()))?,
                |n| n.start,
            );
        Ok((at..at, body))
    }

    pub(super) fn insert(
        &self,
        parent: usize,
        name: &str,
        ns: NamespaceKind,
        body: String,
    ) -> Result<Vec<u8>> {
        let (range, fragment) = self.insert_ordered(parent, name, ns, body)?;
        replace_range(self.xml, range, fragment.as_bytes())
    }

    pub(super) fn leaf(&self, prefix: &[u8], name: &str, attrs: &str) -> String {
        if self.worksheet {
            let tag = qname(prefix, name);
            format!("<{tag}{attrs}></{tag}>")
        } else {
            element(prefix, name, attrs, "")
        }
    }

    pub(super) fn solid_fill(&self, prefix: &[u8], color: crate::color::Argb) -> String {
        let attr = format!(r#" val="{}""#, color.rgb());
        let clr = if let Some(alpha) = color.alpha() {
            let alpha = element(
                prefix,
                "alpha",
                &format!(r#" val="{}""#, u32::from(alpha) * 100_000 / 255),
                "",
            );
            element(prefix, "srgbClr", &attr, &alpha)
        } else {
            self.leaf(prefix, "srgbClr", &attr)
        };
        element(prefix, "solidFill", "", &clr)
    }

    /// Whether a shape or line already has this translucent color. A color
    /// holds 256 alpha steps and the file 100,000, so writing an equal color
    /// again would move the stored transparency.
    pub(super) fn shows(&self, parent: usize, color: crate::color::Argb) -> Result<bool> {
        let doc = self.doc;
        let Some(wanted) = color.alpha() else {
            return Ok(false);
        };
        let Some(solid) = doc.child(parent, b"solidFill", Drawing)? else {
            return Ok(false);
        };
        let Some(rgb) = doc.child(solid, b"srgbClr", Drawing)? else {
            return Ok(false);
        };
        let Some(alpha) = doc.child(rgb, b"alpha", Drawing)? else {
            return Ok(false);
        };
        let val = |node| doc.attribute_from(self.xml, node, b"val");
        let stored = val(alpha)?.and_then(|v| std::str::from_utf8(&v).ok()?.parse::<u32>().ok());
        Ok(
            doc.nodes.iter().filter(|n| n.parent == Some(rgb)).count() == 1
                && stored.is_some_and(|n| {
                    n <= 100_000 && (n * 255 + 50_000) / 100_000 == u32::from(wanted)
                })
                && val(rgb)?
                    .is_some_and(|v| v.eq_ignore_ascii_case(color.rgb().to_string().as_bytes())),
        )
    }

    pub(super) fn fill(&self, parent: usize, fill: Option<String>) -> Result<Vec<u8>> {
        match (fill_child(self.doc, parent)?, fill) {
            (Some(node), Some(fill)) => {
                let n = self.doc.node(node);
                replace_range(self.xml, n.start..n.end, fill.as_bytes())
            },
            (Some(node), None) => remove_node(self.xml, self.doc, node),
            (None, None) => Ok(self.xml.to_vec()),
            (None, Some(fill)) => self.insert(parent, "solidFill", Drawing, fill),
        }
    }

    // Return the smallest replacement, expanding a changed worksheet leaf
    // to Excel's explicit start/end spelling while preserving other attributes.
    pub(super) fn attribute(
        &self,
        i: usize,
        key: &str,
        value: &str,
        expand: bool,
    ) -> Result<(Range<usize>, String)> {
        let node = self.doc.node(i);
        let end = node.open_end - if node.is_empty() { 2 } else { 1 };
        let (range, mut text) =
            if let Some(old) = self.doc.find_attribute(self.xml, i, key.as_bytes())? {
                if decode_attribute(&old.value) == value.as_bytes()
                    || (matches!(key, "val" | "w" | "sz" | "rot")
                        && value
                            .parse::<u32>()
                            .is_ok_and(|n| parse_u32(&old.value).ok() == Some(n)))
                {
                    return Ok((0..0, String::new()));
                }
                (old.value_range, crate::lexical::escape_attribute(value))
            } else {
                (
                    end..end,
                    format!(r#" {key}="{}""#, crate::lexical::escape_attribute(value)),
                )
            };
        if self.worksheet && expand && node.is_empty() {
            text.push_str(
                std::str::from_utf8(&self.xml[range.end..end])
                    .map_err(|_| Error::Invalid("invalid chart attribute".into()))?,
            );
            text.push_str(&format!("></{}>", String::from_utf8_lossy(&node.qname)));
            return Ok((range.start..node.end, text));
        }
        Ok((range, text))
    }
}

/// Return the document's DrawingML prefix and the amended XML if it needed a binding.
pub(super) fn drawing_prefix(doc: &mut Document, xml: &[u8]) -> Result<(Vec<u8>, Option<Vec<u8>>)> {
    if let Some(prefix) = doc.namespace_prefix(Drawing) {
        return Ok((prefix, None));
    }
    let prefix = [b"a".as_slice(), b"dml"]
        .into_iter()
        .find(|p| !doc.namespaces.iter().any(|(used, _)| used == p))
        .ok_or_else(|| Error::Invalid("no available DrawingML prefix".into()))?;
    let uri = if doc.namespace_uri(&doc.node(doc.root).qname) == Some(CHART_STRICT) {
        DRAWING_STRICT
    } else {
        DRAWING_TRANSITIONAL
    };
    let xml = ensure_namespace(xml, doc, prefix, uri)?;
    doc.reindex(&xml)?;
    Ok((prefix.to_owned(), Some(xml)))
}

impl Document {
    fn reindex(&mut self, xml: &[u8]) -> Result<()> {
        *self = Self {
            extended: self.extended,
            ..Self::parse(xml)?
        };
        Ok(())
    }

    // Ordinal indices remain valid for earlier siblings when editing in reverse.
    pub(super) fn direct(&self, parent: usize) -> impl Iterator<Item = usize> + '_ {
        self.nodes
            .iter()
            .enumerate()
            .skip(parent + 1)
            .take_while(move |(_, n)| n.start < self.node(parent).end)
            .filter_map(move |(i, n)| (n.parent == Some(parent)).then_some(i))
    }
}

fn child_namespace(local: &[u8]) -> NamespaceKind {
    match local {
        b"txPr" | b"rich" | b"rPr" | b"p" | b"pPr" | b"defRPr" | b"endParaRPr" | b"spPr"
        | b"ln" => Drawing,
        _ => Chart,
    }
}

/// A sequence of edits whose later children depend on preceding insertions.
pub(super) struct Patch {
    pub(super) xml: Vec<u8>,
    pub(super) doc: Document,
    pub(super) worksheet: bool,
}

impl Patch {
    pub(super) fn update(&self) -> Update<'_> {
        Update {
            xml: &self.xml,
            doc: &self.doc,
            worksheet: self.worksheet,
        }
    }

    pub(super) fn replace(&mut self, xml: Vec<u8>) -> Result<()> {
        if self.xml != xml {
            self.doc.reindex(&xml)?;
            self.xml = xml;
        }
        Ok(())
    }

    pub(super) fn remove(&mut self, parent: usize, name: &str) -> Result<()> {
        let ns = child_namespace(&self.doc.node(parent).local);
        if let Some(node) = self.doc.child(parent, name.as_bytes(), ns)? {
            self.replace(remove_node(&self.xml, &self.doc, node)?)?;
        }
        Ok(())
    }

    pub(super) fn child(&mut self, parent: usize, name: &str) -> Result<usize> {
        self.child_with_body(parent, name, "")
    }

    pub(super) fn child_with_body(
        &mut self,
        parent: usize,
        name: &str,
        body: &str,
    ) -> Result<usize> {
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
                .ok_or_else(|| Error::Invalid("missing chart drawing namespace".into()))?
        };
        let update = self.update();
        let fragment = if body.is_empty() {
            update.leaf(&prefix, name, "")
        } else {
            element(&prefix, name, "", body)
        };
        self.replace(update.insert(parent, name, ns, fragment)?)?;
        get(&self.doc)?.ok_or_else(|| Error::Invalid("missing inserted chart child".into()))
    }

    pub(super) fn attr(&mut self, node: usize, key: &str, value: &str) -> Result<()> {
        let (range, fragment) = self.update().attribute(node, key, value, true)?;
        if range.end != 0 {
            self.replace(replace_range(&self.xml, range, fragment.as_bytes())?)?;
        }
        Ok(())
    }

    pub(super) fn val(&mut self, parent: usize, name: &str, value: &str) -> Result<()> {
        let node = self.child(parent, name)?;
        self.attr(node, "val", value)
    }

    pub(super) fn drawing(&mut self) -> Result<Vec<u8>> {
        let (prefix, amended) = drawing_prefix(&mut self.doc, &self.xml)?;
        if let Some(xml) = amended {
            self.xml = xml;
        }
        Ok(prefix)
    }
}
