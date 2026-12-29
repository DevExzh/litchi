//! Complex Word fields can cross run and paragraph boundaries. Keep the
//! instruction stack per story and emit only the cached result as visible text.

use super::*;

#[derive(Default)]
struct Field {
    code: String,
    result: bool,
    wrapper: Option<Wrapper>,
    // Opening markup in the current paragraph, removable if a rich result
    // proves that this field cannot be represented by an ODF scalar.
    opening: std::ops::Range<usize>,
}

struct Wrapper {
    tag: &'static str,
    attrs: String,
    scalar: bool,
    link: Option<String>,
}

#[derive(Default)]
pub(super) struct Fields {
    stack: Vec<Field>,
}

impl Field {
    fn open(&mut self, out: &mut String) {
        if let Some(w) = &self.wrapper {
            let start = out.len();
            w.open(out);
            self.opening = start..out.len();
        }
    }
}

impl Fields {
    pub(super) fn visible(&self) -> bool {
        self.stack.iter().all(|f| f.result)
    }
    pub(super) fn in_link(&self) -> bool {
        self.stack
            .iter()
            .any(|f| f.wrapper.as_ref().is_some_and(|w| w.tag == "text:a"))
    }

    pub(super) fn scalar(&self) -> bool {
        self.stack
            .iter()
            .any(|f| f.wrapper.as_ref().is_some_and(|w| w.scalar))
    }
    pub(super) fn is_empty(&self) -> bool {
        self.stack.is_empty()
    }
    pub(super) fn begin(&mut self) {
        self.stack.push(Field::default());
    }
    pub(super) fn code(&mut self, code: &str) {
        if let Some(f) = self.stack.last_mut() {
            f.code.push_str(code);
        }
    }
    pub(super) fn separator(
        &mut self,
        w: &mut Writer<'_, '_, '_>,
        out: &mut String,
        loc: Location,
    ) -> Result<()> {
        let Some((field, parents)) = self.stack.split_last_mut() else {
            return w.loss(Category::Fields, loc);
        };
        if field.result {
            return w.loss(Category::Fields, loc);
        }
        field.result = true;
        if parents.iter().all(|p| p.result) {
            if parents
                .iter()
                .any(|p| p.wrapper.as_ref().is_some_and(|v| v.scalar))
            {
                return w.loss(Category::Fields, loc);
            }
            field.wrapper = wrapper(&field.code, w, loc)?;
            if parents.iter().any(|p| {
                p.wrapper
                    .as_ref()
                    .is_some_and(|v| v.tag == "text:a" || v.link.is_some())
            }) {
                if field.wrapper.as_ref().is_some_and(|v| v.tag == "text:a") {
                    field.wrapper = None;
                    w.loss(Category::Hyperlinks, loc)?;
                } else if let Some(v) = &mut field.wrapper {
                    v.link = None;
                }
            }
            if field
                .wrapper
                .as_ref()
                .is_some_and(|v| v.tag == "text:a" || v.link.is_some())
            {
                w.rec.converted(Category::Hyperlinks, 1);
            }
            field.open(out);
        }
        Ok(())
    }
    pub(super) fn end(
        &mut self,
        w: &mut Writer<'_, '_, '_>,
        out: &mut String,
        loc: Location,
    ) -> Result<()> {
        let Some(f) = self.stack.pop() else {
            return w.loss(Category::Fields, loc);
        };
        if let Some(v) = f.wrapper {
            v.close(out);
        } else if !f.result && self.visible() {
            // Even a field with no cached result can still have a live ODF equivalent.
            if let Some(v) = wrapper(&f.code, w, loc)? {
                v.open(out);
                v.close(out);
            }
        }
        Ok(())
    }
    pub(super) fn reopen(&mut self, out: &mut String) {
        for f in &mut self.stack {
            f.open(out);
        }
    }

    pub(super) fn rich_result(
        &mut self,
        w: &mut Writer<'_, '_, '_>,
        out: &mut String,
        loc: Location,
    ) -> Result<()> {
        if let Some(f) = self
            .stack
            .iter_mut()
            .rev()
            .find(|f| f.wrapper.as_ref().is_some_and(|v| v.scalar))
        {
            w.rec
                .degraded(Category::Fields, loc, Reason::CachedValueOnly)?;
            out.replace_range(f.opening.clone(), "");
            f.wrapper = None;
        }
        Ok(())
    }
    pub(super) fn close(&self, out: &mut String) {
        for f in self.stack.iter().rev() {
            if let Some(v) = &f.wrapper {
                v.close(out);
            }
        }
    }
}

impl Wrapper {
    fn open(&self, out: &mut String) {
        if let Some(href) = &self.link {
            out.push_str("<text:a xlink:type=\"simple\"");
            attr(out, "xlink:href", href);
            out.push('>');
        }
        let _ = write!(out, "<{}{}>", self.tag, self.attrs);
    }
    fn close(&self, out: &mut String) {
        let _ = write!(out, "</{}>", self.tag);
        if self.link.is_some() {
            out.push_str("</text:a>");
        }
    }
}

fn arguments(code: &str) -> Vec<String> {
    let mut words = Vec::new();
    let mut quoted = false;
    let mut word = String::new();
    let mut chars = code.chars().peekable();
    while let Some(c) = chars.next() {
        match c {
            '\\' if chars.peek() == Some(&'"') => {
                chars.next();
                word.push('"');
            },
            '"' => quoted = !quoted,
            c if c.is_whitespace() && !quoted => {
                if !word.is_empty() {
                    words.push(std::mem::take(&mut word));
                }
            },
            c => word.push(c),
        }
    }
    if !word.is_empty() {
        words.push(word);
    }
    words
}

fn wrapper(code: &str, w: &mut Writer<'_, '_, '_>, loc: Location) -> Result<Option<Wrapper>> {
    let words = arguments(code);
    let keyword = words
        .first()
        .map(|v| v.to_ascii_uppercase())
        .unwrap_or_default();
    let mut a = String::new();
    let args = words.get(1..).unwrap_or_default();
    let mut used = 0;
    let mut link = None;
    let tag = match keyword.as_str() {
        "PAGE" => "text:page-number",
        "NUMPAGES" => "text:page-count",
        "DATE" => "text:date",
        "TIME" => "text:time",
        "USERNAME" => "text:author-name",
        "AUTHOR" => "text:initial-creator",
        "LASTSAVEDBY" => "text:creator",
        "TITLE" => "text:title",
        "TOC" => return Ok(None),
        "HYPERLINK" => {
            let mut href = String::new();
            let mut anchor = None;
            let mut i = 0;
            while i < args.len() {
                match args[i].as_str() {
                    "\\l" if i + 1 < args.len() => {
                        i += 1;
                        anchor = Some(&args[i]);
                    },
                    "\\t" if i + 1 < args.len() => {
                        i += 1;
                        attr(&mut a, "office:target-frame-name", &args[i]);
                    },
                    "\\o" if i + 1 < args.len() => {
                        i += 1;
                        attr(&mut a, "office:title", &args[i]);
                    },
                    v if !v.starts_with('\\') && href.is_empty() => v.clone_into(&mut href),
                    _ => w.loss(Category::Fields, loc)?,
                }
                i += 1;
            }
            if let Some(id) = anchor {
                href.push('#');
                href.push_str(id);
            }
            attr(&mut a, "xlink:href", &href);
            attr(&mut a, "xlink:type", "simple");
            used = args.len();
            "text:a"
        },
        "REF" => {
            if let Some(name) = args.first() {
                attr(&mut a, "text:ref-name", name);
                used = 1;
                let mut format = "text";
                for option in &args[1..] {
                    match option.as_str() {
                        "\\p" => format = "direction",
                        "\\w" => format = "number-all-superior",
                        "\\n" => format = "number-no-superior",
                        "\\r" => format = "number",
                        "\\h" => link = Some(format!("#{name}")),
                        _ => break,
                    }
                    used += 1;
                }
                attr(&mut a, "text:reference-format", format);
            } else {
                w.rec
                    .degraded(Category::Fields, loc, Reason::CachedValueOnly)?;
                return Ok(None);
            }
            "text:bookmark-ref"
        },
        _ => {
            w.rec
                .degraded(Category::Fields, loc, Reason::CachedValueOnly)?;
            return Ok(None);
        },
    };
    let mut rest = &args[used..];
    while let Some((first, tail)) = rest.split_first() {
        if first == "\\*"
            && tail.first().is_some_and(|s| {
                s.eq_ignore_ascii_case("MERGEFORMAT") || s.eq_ignore_ascii_case("CHARFORMAT")
            })
        {
            rest = &tail[1..];
        } else if keyword == "REF" && first == "\\p" {
            rest = tail;
        } else {
            w.loss(Category::Fields, loc)?;
            break;
        }
    }
    Ok(Some(Wrapper {
        tag,
        attrs: a,
        scalar: tag != "text:a",
        link,
    }))
}

/// Block-level extents of TOC fields. The cache can contain paragraphs,
/// hyperlinks and nested page-reference fields of its own.
pub(super) fn toc_ranges(blocks: &[Block]) -> HashMap<usize, (usize, String)> {
    let mut stack = Vec::<(usize, String, bool)>::new();
    let mut ranges = HashMap::new();
    for (i, block) in blocks.iter().enumerate() {
        let Block::Paragraph(p) = block else {
            continue;
        };
        for item in &p.inlines {
            match item {
                Inline::FieldBegin(_) => stack.push((i, String::new(), false)),
                Inline::FieldCode { code, .. } => {
                    if let Some((_, s, false)) = stack.last_mut() {
                        s.push_str(code);
                    }
                },
                Inline::FieldSeparator(_) => {
                    if let Some((_, _, r)) = stack.last_mut() {
                        *r = true;
                    }
                },
                Inline::FieldEnd(_) => {
                    if let Some((start, code, _)) = stack.pop()
                        && code
                            .split_whitespace()
                            .next()
                            .is_some_and(|s| s.eq_ignore_ascii_case("TOC"))
                    {
                        ranges.insert(start, (i, code));
                    }
                },
                _ => {},
            }
        }
    }
    ranges
}

pub(super) fn toc_source(code: &str, w: &mut Writer<'_, '_, '_>, loc: Location) -> Result<String> {
    let words = arguments(code);
    let mut args = words.iter().skip(1);
    let mut levels = 3;
    let mut links = false;
    while let Some(s) = args.next() {
        match s.as_str() {
            "\\o" => match args
                .next()
                .and_then(|v| v.strip_prefix("1-"))
                .and_then(|v| v.parse::<u8>().ok())
                .filter(|n| (1..=9).contains(n))
            {
                Some(n) => levels = n,
                None => w.loss(Category::Fields, loc)?,
            },
            "\\h" => links = true,
            "\\u" => {}, // Paragraph outline levels are also emitted as headings.
            _ => w.loss(Category::Fields, loc)?,
        }
    }
    let mut templates = String::new();
    for level in 1..=levels {
        let id = format!("TOC{level}");
        let style = w
            .doc
            .styles
            .iter()
            .position(|s| s.id.eq_ignore_ascii_case(&id))
            .or_else(|| {
                w.doc
                    .styles
                    .iter()
                    .position(|s| s.is_default && s.kind == StyleKind::Paragraph)
            });
        let Some(style) = style.and_then(|i| w.named.get(i)) else {
            // Without an entry style, retain the cache and let the consumer
            // supply its default template when the index is updated.
            if links {
                w.loss(Category::Fields, loc)?;
            }
            continue;
        };
        let _ = write!(
            templates,
            "<text:table-of-content-entry-template text:outline-level=\"{level}\" text:style-name=\"{style}\">"
        );
        if links {
            templates.push_str("<text:index-entry-link-start/>");
        }
        templates.push_str("<text:index-entry-text/><text:index-entry-tab-stop style:type=\"right\" style:leader-char=\".\"/><text:index-entry-page-number/>");
        if links {
            templates.push_str("<text:index-entry-link-end/>");
        }
        templates.push_str("</text:table-of-content-entry-template>");
    }
    Ok(element(
        "text:table-of-content-source",
        &format!(" text:outline-level=\"{levels}\""),
        &templates,
    ))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::Options;

    #[test]
    fn scalar_with_a_nested_hyperlink_keeps_the_rich_result_and_reports_the_field() {
        let text = |s: &str| Inline::Text {
            text: s.into(),
            props: Default::default(),
        };
        let code = |s: &str| Inline::FieldCode {
            code: s.into(),
            props: Default::default(),
        };
        let source = Document {
            body: vec![Block::Paragraph(Paragraph {
                inlines: vec![
                    Inline::FieldBegin(Default::default()),
                    code("REF target"),
                    Inline::FieldSeparator(Default::default()),
                    text("see "),
                    Inline::FieldBegin(Default::default()),
                    code("HYPERLINK \"#target\""),
                    Inline::FieldSeparator(Default::default()),
                    text("here"),
                    Inline::FieldEnd(Default::default()),
                    Inline::FieldEnd(Default::default()),
                ],
                ..Default::default()
            })],
            ..Default::default()
        };
        let options = Options::new();
        let mut rec = Recorder::new(&options);
        let bytes = write(&source, &Default::default(), &mut rec).unwrap();
        assert!(
            rec.finish(())
                .report
                .findings_in(Category::Fields)
                .any(|f| f.reason == Reason::CachedValueOnly)
        );
        let doc = litchi_odt::Package::from_bytes(&bytes)
            .unwrap()
            .document()
            .unwrap();
        assert_eq!(doc.body().unwrap().root().text().unwrap(), "see here");
        assert_eq!(doc.hyperlinks().unwrap().len(), 1);
        let fields = litchi_odt::body::text_fields(doc.body().unwrap()).unwrap();
        assert!(fields.is_empty());
    }
}
