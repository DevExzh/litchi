use super::body::Line;
use super::*;
use base64::Engine as _;

impl<'a> Reader<'a, '_, '_> {
    // The DOCX writer emits w:br for either line ending. Use the same
    // character as the composition reader so frame boundaries match
    // directly when the written story is compared with its source.
    pub(super) fn frame_separator(&self) -> char {
        if self.target == FileFormat::Docx {
            '\r'
        } else {
            '\n'
        }
    }

    fn frame_text(&mut self, blocks: &[Block], text: &mut String) -> Result<()> {
        for (i, b) in blocks.iter().enumerate() {
            if i > 0 {
                self.budget.reserve_text(text, 1)?;
                text.push(self.frame_separator());
            }
            if let Block::Paragraph(p) = b {
                if p.props != ParaProps::default() {
                    self.loss(Category::ParagraphFormatting)?;
                }
                if p.mark != RunProps::default()
                    || p.inlines
                        .iter()
                        .filter_map(crate::word::inline_props)
                        .any(|run| *run != RunProps::default())
                {
                    self.loss(Category::CharacterFormatting)?;
                }
                for item in &p.inlines {
                    match item {
                        Inline::Text { text: s, .. } => {
                            self.budget.reserve_text(text, s.len())?;
                            text.push_str(s);
                        },
                        Inline::Break { .. } => {
                            self.budget.reserve_text(text, 1)?;
                            text.push(self.frame_separator());
                        },
                        Inline::Tab(_) => {
                            self.budget.reserve_text(text, 1)?;
                            text.push('\t');
                        },
                        _ => self.loss(Category::Shapes)?,
                    }
                }
                // Word composition carries a flat text box. Keep the nested
                // story after its anchor paragraph, including its trailing runs.
                for item in &p.inlines {
                    if let Inline::TextBox { text: inner, .. } = item
                        && !inner.is_empty()
                    {
                        self.budget.reserve_text(text, 1 + inner.len())?;
                        text.push(self.frame_separator());
                        text.push_str(inner);
                    }
                }
            } else if let Block::Table(table) = b {
                self.loss(Category::Tables)?;
                for (row_index, row) in table.rows.iter().enumerate() {
                    if row_index > 0 {
                        self.budget.reserve_text(text, 1)?;
                        text.push(self.frame_separator());
                    }
                    for (column, cell) in row.cells.iter().enumerate() {
                        if column > 0 {
                            self.budget.reserve_text(text, 1)?;
                            text.push('\t');
                        }
                        self.frame_text(&cell.blocks, text)?;
                    }
                }
            }
        }
        Ok(())
    }

    pub(super) fn frame(
        &mut self,
        n: Element<'a>,
        props: &RunProps,
        line: &mut Line,
    ) -> Result<()> {
        n.consume();
        let style = n
            .attribute((DRAWNS, "style-name"))
            .and_then(|name| self.styles.node(n, "graphic", name))
            .and_then(|s| child(s, STYLENS, "graphic-properties"));
        let attr = |name| style.and_then(|s| s.attribute((STYLENS, name)));
        if matches!(attr("wrap"), Some("left" | "right" | "dynamic"))
            && n.attribute((TEXTNS, "anchor-type")) != Some("as-char")
        {
            self.loss(Category::Shapes)?;
        }
        let floating = match n.attribute((TEXTNS, "anchor-type")) {
            Some("as-char") => None,
            anchor => Some(Floating {
                x: n.attribute((SVGNS, "x")).and_then(emu).unwrap_or(0),
                y: n.attribute((SVGNS, "y")).and_then(emu).unwrap_or(0),
                horizontal_from: match attr("horizontal-rel") {
                    Some("page-content") => HorizontalFrom::Margin,
                    Some("page") => HorizontalFrom::Page,
                    Some("char") => HorizontalFrom::Character,
                    _ if anchor == Some("page") => HorizontalFrom::Page,
                    _ => HorizontalFrom::Column,
                },
                vertical_from: match attr("vertical-rel") {
                    Some("page-content") => VerticalFrom::Margin,
                    Some("page") => VerticalFrom::Page,
                    Some("line") => VerticalFrom::Line,
                    _ if anchor == Some("page") => VerticalFrom::Page,
                    _ => VerticalFrom::Paragraph,
                },
                wrap: match attr("wrap") {
                    Some("none") => Wrap::TopAndBottom,
                    Some("run-through") => Wrap::None,
                    _ if attr("wrap-contour") == Some("true") => Wrap::Tight,
                    _ => Wrap::Square,
                },
                behind_text: attr("run-through") == Some("background"),
            }),
        };
        if let Some(object) = child(n, DRAWNS, "object") {
            // An equation keeps its mathematical content, but the inline
            // equation model has no frame size or floating position.
            let equation_frame = |reader: &mut Self, math, line: &mut Line| {
                if floating.is_some()
                    || n.attribute((SVGNS, "width")).is_some()
                    || n.attribute((SVGNS, "height")).is_some()
                {
                    reader.loss(Category::Shapes)?;
                }
                reader.equation(math, props, line)
            };
            if let Some(math) = object
                .descendants()
                .find(|v| v.has_tag_name((MATHNS, "math")))
            {
                return equation_frame(self, math, line);
            }
            if let Some(path) = object.attribute((XLINKNS, "href")).and_then(local_path)
                && let Some(package) = self.package
                && let Some(bytes) = package
                    .member_data(&format!("{}/content.xml", path.trim_end_matches('/')))
                    .map_err(read_error)?
                && let Ok(xml) = std::str::from_utf8(&bytes)
            {
                let dom = parse(xml)?;
                self.budget.charge(dom.bytes())?;
                if let Some(math) = dom.descendants().find(|v| v.has_tag_name((MATHNS, "math"))) {
                    equation_frame(self, math, line)?;
                    return dom.finish(self.rec, &mut self.rendering);
                }
                dom.finish(self.rec, &mut self.rendering)?;
            }
            self.loss(Category::EmbeddedObjects)?;
        }
        if let Some(box_node) = child(n, DRAWNS, "text-box") {
            let mut text = String::new();
            let blocks = self.substory(box_node, Story::TextBox)?;
            self.frame_text(&blocks, &mut text)?;
            // Transfer the reserved text buffer to the inline record.
            self.budget.used -= text.capacity();
            self.budget.push_inline(
                &mut line.inlines,
                Inline::TextBox {
                    text,
                    floating,
                    props: props.clone(),
                },
            )?;
            return Ok(());
        }
        if let Some(image) = child(n, DRAWNS, "image") {
            let title = child(n, SVGNS, "title")
                .and_then(|n| n.text())
                .filter(|s| !s.is_empty());
            let path = image.attribute((XLINKNS, "href")).and_then(local_path);
            let previous = self.doc.images.len();
            let index =
                if let Some(index) = path.and_then(|v| self.image_ids.get(&(v, title))).copied() {
                    index
                } else {
                    let bytes = if let (Some(path), Some(package)) = (path, self.package) {
                        package.member_data(path).map_err(read_error)?
                    } else if let Some(data) =
                        child(image, OFFICENS, "binary-data").and_then(|n| n.text())
                    {
                        let mut cleaned = Vec::new();
                        let encoded = data.bytes().filter(|b| !b.is_ascii_whitespace());
                        self.budget.reserve(&mut cleaned, encoded.clone().count())?;
                        cleaned.extend(encoded);
                        let mut decoded = Vec::new();
                        self.budget
                            .reserve(&mut decoded, base64::decoded_len_estimate(cleaned.len()))?;
                        let valid = base64::engine::general_purpose::STANDARD
                            .decode_vec(&cleaned, &mut decoded)
                            .is_ok();
                        self.budget.used -= cleaned.capacity() + decoded.capacity();
                        valid.then_some(decoded)
                    } else {
                        None
                    };
                    let Some(bytes) = bytes else {
                        return self.rec.dropped(
                            Category::Images,
                            self.location(),
                            Reason::UnreadableSource,
                        );
                    };
                    self.budget.reserve(&mut self.doc.images, 1)?;
                    self.charge(bytes.capacity())?;
                    let kind = bridge::model_kind(crate::shared::image::sniff(&bytes));
                    let index = self.doc.images.len();
                    self.doc.images.push(ImageData { bytes, kind });
                    if let Some(title) = title {
                        self.budget.charge(title.len())?;
                        self.budget.insert(
                            &mut self.resources.picture_titles,
                            index,
                            title.to_owned(),
                        )?;
                    }
                    if let Some(path) = path {
                        self.budget
                            .insert(&mut self.image_ids, (path, title), index)?;
                    }
                    index
                };
            let mut crop = [0; 4];
            if let Some(clip) = self.styles.clip(n) {
                if !self.image_sizes.contains_key(&index) {
                    let size = crate::word::picture::natural(&self.doc.images[index].bytes);
                    self.budget.insert(&mut self.image_sizes, index, size)?;
                }
                if let Some(edges) = super::super::crop::read(clip, self.image_sizes[&index]) {
                    crop = edges;
                } else {
                    self.rec.degraded(Category::Images, self.location(), Reason::StoryPicture {
                        message: "The ODT clipping rectangle or original picture size could not be read. The picture was left uncropped."
                    })?;
                }
            }
            if self.resources.picture_crops.resolve(index).1 != crop {
                self.budget.charge(64)?;
                if index < previous {
                    self.budget.reserve(&mut self.doc.images, 1)?;
                }
            }
            let index =
                self.resources
                    .picture_crops
                    .place(&mut self.doc.images, index, previous, crop);
            let width = n.attribute((SVGNS, "width")).and_then(emu);
            let height = n.attribute((SVGNS, "height")).and_then(emu);
            if width.is_none() || height.is_none() {
                self.loss(Category::Images)?;
            }
            self.budget.push_inline(
                &mut line.inlines,
                Inline::Picture(Picture {
                    image: index,
                    width: width.unwrap_or(914400).max(1),
                    height: height.unwrap_or(914400).max(1),
                    floating,
                    description: child(n, SVGNS, "desc")
                        .and_then(|n| n.text())
                        .map(str::to_owned),
                    props: props.clone(),
                }),
            )?;
        } else {
            self.loss(Category::Shapes)?;
        }
        Ok(())
    }

    pub(super) fn equation(
        &mut self,
        n: Element<'_>,
        props: &RunProps,
        line: &mut Line,
    ) -> Result<()> {
        n.consume();
        // A sequence directly under math is an implicit row. Readers can
        // group it differently from an explicit mrow.
        if n.children().filter(Element::is_element).nth(1).is_some() {
            self.rec
                .degraded(Category::Equations, self.location(), Reason::Approximated)?;
        }
        // Equation conversion consumes presentation tokens, not arbitrary
        // metadata, annotations or presentation attributes. Keep those
        // occurrences visible to the same audit for inline and linked math.
        for node in n.descendants().filter(Element::is_element) {
            match tag(node) {
                (MATHNS, "mi" | "mn" | "mo" | "mtext") => {
                    node.consume().text();
                },
                (
                    MATHNS,
                    "semantics" | "mrow" | "mfrac" | "msqrt" | "mroot" | "msup" | "msub"
                    | "msubsup" | "mover" | "munder" | "munderover" | "mtable" | "mtr" | "mtd",
                ) => {
                    node.consume();
                },
                _ => {},
            }
        }
        // MathML semantics selects the first child for presentation.
        // A cached TeX annotation can describe an older version of it.
        let presentation = n
            .document()
            .input_text()
            .get(n.range())
            .and_then(|xml| {
                litchi_equation::mathml_to_latex(xml, &self.rec.options().equation_limits).ok()
            })
            .filter(|s| !s.trim().is_empty());
        let annotation = n
            .descendants()
            .find(|v| {
                v.has_tag_name((MATHNS, "annotation"))
                    && v.raw.attribute("encoding") == Some("application/x-tex")
            })
            .and_then(|a| {
                a.attribute(("", "encoding"));
                a.text()
            });
        if let Some(tex) = annotation
            && presentation.as_deref().map(str::trim) != Some(tex.trim())
        {
            self.loss(Category::Equations)?;
        }
        let latex = presentation.or_else(|| annotation.map(str::to_owned));
        if let Some(latex) = latex {
            self.budget.push_inline(
                &mut line.inlines,
                Inline::Equation {
                    latex,
                    props: props.clone(),
                },
            )?;
        } else {
            self.rec.dropped(
                Category::Equations,
                self.location(),
                Reason::EquationConversionFailed,
            )?;
        }
        Ok(())
    }
}

fn local_path(s: &str) -> Option<&str> {
    let path = s.strip_prefix("./").unwrap_or(s);
    (!path.is_empty()
        && !path.starts_with('/')
        && !path.contains([':', '\\'])
        && !path.split('/').any(|p| p == ".."))
    .then_some(path)
}
