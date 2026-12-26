//! Turn inline equations into display equations and back.

use quick_xml::events::Event;

use super::{
    Edit, ElementPath, ParagraphEquation, Position, Refusal, Result, STRICT_MATH,
    TRANSITIONAL_MATH, declarations, is_math, malformed, refusal, scope_at,
};
use litchi_core::xml::ReaderOrigin;

impl Edit {
    /// Put the inline equation at `index` of the paragraph at `paragraph`
    /// into a math paragraph (`m:oMathPara`), which shows it on a line of its
    /// own. The bytes of the equation stay.
    ///
    /// ```
    /// use litchi_core::Position;
    /// use litchi_docx::document::{ElementPath, ElementStep, raw};
    ///
    /// let mut edit = raw::Tree::from_xml(
    ///     br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body><w:p><m:oMath><m:r><m:t>a</m:t></m:r></m:oMath></w:p></w:body></w:document>"#
    ///         .to_vec(),
    ///     raw::Limits::default(),
    /// )?;
    /// let paragraph = ElementPath::new([ElementStep::Paragraph(Position::new(0))]);
    /// let before = edit.element_xml(&paragraph)?.to_vec();
    /// edit.display_equation_at(&paragraph, Position::new(0))?;
    /// let xml = std::str::from_utf8(edit.element_xml(&paragraph)?)?;
    /// assert_eq!(xml, "<w:p><m:oMathPara><m:oMath><m:r><m:t>a</m:t></m:r></m:oMath></m:oMathPara></w:p>");
    /// edit.inline_math_paragraph_at(&paragraph, Position::new(0))?;
    /// assert_eq!(edit.element_xml(&paragraph)?, before);
    /// # Ok::<(), Box<dyn std::error::Error>>(())
    /// ```
    ///
    /// # Errors
    ///
    /// As [`Self::replace_equation_at`].
    pub fn display_equation_at(
        &mut self,
        paragraph: &ElementPath,
        index: Position,
    ) -> Result<&mut Self> {
        self.ensure_unmanaged("display_equation_at")?;
        let (before, seed, found) = self.paragraph_equations(paragraph)?;
        let range = found
            .select(ParagraphEquation::Inline(index))?
            .range
            .clone();
        let equation = before.get(range.clone()).ok_or_else(malformed)?;
        let mut reader = quick_xml::Reader::from_reader(equation);
        let (Event::Start(tag) | Event::Empty(tag)) =
            reader.read_event().map_err(|_| malformed())?
        else {
            return Err(malformed());
        };
        let name = tag.name();
        let prefix = name.prefix().map(|prefix| prefix.into_inner());
        let bound = scope_at(&seed, &before, range.start)?
            .iter()
            .any(|(known, namespace)| known.as_deref() == prefix && is_math(Some(namespace)));
        let mut element = Vec::new();
        if let Some(prefix) = prefix {
            element.extend_from_slice(prefix);
            element.push(b':');
        }
        element.extend_from_slice(b"oMathPara");
        let mut xml = Vec::with_capacity(equation.len() + 2 * element.len() + 5);
        xml.push(b'<');
        xml.extend_from_slice(&element);
        if !bound {
            xml.extend_from_slice(b" xmlns");
            if let Some(prefix) = prefix {
                xml.push(b':');
                xml.extend_from_slice(prefix);
            }
            xml.extend_from_slice(b"=\"");
            xml.extend_from_slice(if self.is_strict() {
                STRICT_MATH
            } else {
                TRANSITIONAL_MATH
            });
            xml.push(b'"');
        }
        xml.push(b'>');
        xml.extend_from_slice(equation);
        xml.extend_from_slice(b"</");
        xml.extend_from_slice(&element);
        xml.push(b'>');
        self.splice_paragraph(paragraph, &before, range, &xml)
    }

    /// Replace the math paragraph at `index` of the paragraph at `paragraph`
    /// with the equations it holds, which are then inline. The properties of
    /// the math paragraph, such as its alignment, go with it.
    ///
    /// See [`Self::display_equation_at`] for an example.
    ///
    /// # Errors
    ///
    /// As [`Self::replace_equation_at`].
    pub fn inline_math_paragraph_at(
        &mut self,
        paragraph: &ElementPath,
        index: Position,
    ) -> Result<&mut Self> {
        self.ensure_unmanaged("inline_math_paragraph_at")?;
        let (before, _, found) = self.paragraph_equations(paragraph)?;
        let (range, _) = Self::math_paragraph(&found, index)?;
        let source = before.get(range.clone()).ok_or_else(malformed)?;
        let mut reader = quick_xml::Reader::from_reader(source);
        let origin = ReaderOrigin::of(source);
        let Event::Start(tag) = reader.read_event().map_err(|_| malformed())? else {
            return Err(refusal(Refusal::EquationNotFound));
        };
        // What only the math paragraph declares moves to its equations.
        let declared = declarations(&tag)?;
        let at = |reader: &quick_xml::Reader<&[u8]>| {
            origin
                .offset(reader.buffer_position())
                .ok_or_else(malformed)
        };
        let mut from = at(&reader)?;
        let mut close = from;
        let mut depth = 0_usize;
        loop {
            let start = at(&reader)?;
            match reader.read_event().map_err(|_| malformed())? {
                Event::Start(element) => {
                    if depth == 0 && element.local_name().as_ref() == b"oMathParaPr" {
                        let end = element.to_end().into_owned();
                        reader.read_to_end(end.name()).map_err(|_| malformed())?;
                        from = at(&reader)?;
                    } else {
                        depth += 1;
                    }
                },
                Event::Empty(element) if depth == 0 => {
                    if element.local_name().as_ref() == b"oMathParaPr" {
                        from = at(&reader)?;
                    }
                },
                Event::End(_) if depth == 0 => {
                    close = start;
                    break;
                },
                Event::End(_) => depth -= 1,
                Event::Eof => break,
                _ => {},
            }
        }
        let mut xml = Vec::with_capacity(source.len());
        let mut copied = range.start + from;
        for span in &found.spans {
            if span.paragraph != Some(index.get()) || declared.is_empty() {
                continue;
            }
            let equation = before.get(span.range.clone()).ok_or_else(malformed)?;
            let mut reader = quick_xml::Reader::from_reader(equation);
            let (Event::Start(tag) | Event::Empty(tag)) =
                reader.read_event().map_err(|_| malformed())?
            else {
                return Err(malformed());
            };
            let own = declarations(&tag)?;
            let name = span.range.start + 1 + tag.name().as_ref().len();
            xml.extend_from_slice(before.get(copied..name).ok_or_else(malformed)?);
            for (prefix, namespace) in &declared {
                if own.iter().any(|(known, _)| known == prefix) {
                    continue;
                }
                xml.extend_from_slice(b" xmlns");
                if let Some(prefix) = prefix {
                    xml.push(b':');
                    xml.extend_from_slice(prefix);
                }
                xml.extend_from_slice(b"=\"");
                xml.extend_from_slice(namespace);
                xml.push(b'"');
            }
            copied = name;
        }
        xml.extend_from_slice(
            before
                .get(copied..range.start + close)
                .ok_or_else(malformed)?,
        );
        self.splice_paragraph(paragraph, &before, range, &xml)
    }
}
