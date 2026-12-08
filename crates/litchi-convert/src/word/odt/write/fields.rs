//! Complex Word fields can cross run and paragraph boundaries. Keep the
//! instruction stack per story and emit only the cached result as visible text.

use super::*;

#[derive(Default)]
struct Field {
    code: String,
    result: bool,
    wrapper: Option<Wrapper>,
}

struct Wrapper {
    tag: &'static str,
    attrs: String,
    scalar: bool,
}

#[derive(Default)]
pub(super) struct Fields {
    stack: Vec<Field>,
}

impl Fields {
    pub(super) fn visible(&self) -> bool {
        self.stack.iter().all(|f| f.result)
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
            if let Some(v) = &field.wrapper {
                v.open(out);
            }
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
    pub(super) fn reopen(&self, out: &mut String) {
        for f in &self.stack {
            if let Some(v) = &f.wrapper {
                v.open(out);
            }
        }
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
        let _ = write!(out, "<{}{}>", self.tag, self.attrs);
    }
    fn close(&self, out: &mut String) {
        let _ = write!(out, "</{}>", self.tag);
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
    let args = &words.get(1..).unwrap_or_default();
    let mut used = 0;
    let tag = match keyword.as_str() {
        "PAGE" => "text:page-number",
        "NUMPAGES" => "text:page-count",
        "DATE" => "text:date",
        "TIME" => "text:time",
        "AUTHOR" => "text:author-name",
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
                attr(
                    &mut a,
                    "text:reference-format",
                    if args.iter().any(|s| s == "\\p") {
                        "direction"
                    } else {
                        "text"
                    },
                );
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
    }))
}

/// Block-level extents of TOC fields. The cache can contain paragraphs,
/// hyperlinks and nested page-reference fields of its own.
pub(super) fn toc_ranges(blocks: &[Block]) -> HashMap<usize, usize> {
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
                        ranges.insert(start, i);
                    }
                },
                _ => {},
            }
        }
    }
    ranges
}
