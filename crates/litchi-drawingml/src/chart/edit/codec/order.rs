//! Namespace-aware chart and DrawingML edits on direct children.
use super::*;
use NamespaceKind::Drawing;

// ECMA-376 Part 1 §21.2. The union of the series sequences is ordered
// consistently. Each family admits only a subset of these children.
pub(super) fn sequence(parent: &[u8]) -> &'static str {
    match parent {
        b"ser" => {
            "idx order tx spPr invertIfNegative marker pictureOptions explosion dPt dLbls trendline errBars cat val xVal yVal bubbleSize bubble3D shape smooth extLst"
        },
        b"marker" => "symbol size spPr extLst",
        b"spPr" => {
            "xfrm prstGeom custGeom noFill solidFill gradFill blipFill pattFill grpFill ln effectLst effectDag scene3d sp3d extLst"
        },
        b"ln" => {
            "noFill solidFill gradFill pattFill prstDash custDash round bevel miter headEnd tailEnd extLst"
        },
        b"effectLst" => "blur fillOverlay glow innerShdw outerShdw prstShdw reflection softEdge",
        b"valAx" | b"catAx" | b"dateAx" | b"serAx" => {
            "axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses crossesAt auto lblAlgn lblOffset tickLblSkip tickMarkSkip noMultiLvlLbl crossBetween baseTimeUnit majorUnit majorTimeUnit minorUnit minorTimeUnit dispUnits extLst"
        },
        b"scaling" => "logBase orientation max min extLst",
        b"dispUnits" => "custUnit builtInUnit dispUnitsLbl extLst",
        b"txPr" => "bodyPr lstStyle p",
        b"p" => "pPr r br fld endParaRPr",
        b"pPr" => "defRPr extLst",
        b"defRPr" => {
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
        (id + 1..self.doc.nodes.len())
            .take_while(move |&i| self.doc.node(i).start < self.doc.node(id).end)
            .filter(move |&i| self.doc.node(i).parent == Some(id))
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
        let mut after = sequence(&p.local).split_ascii_whitespace();
        after.find(|&x| x == name);
        let at = self
            .children(parent)
            .map(|i| self.doc.node(i))
            .find(|node| {
                self.doc.matches_namespace(node, ns)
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
    *doc = Document::parse(&xml)?;
    Ok((prefix.to_owned(), Some(xml)))
}
