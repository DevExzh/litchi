//! Text nodes for the read-only PowerPoint 4.0 and 95 projections.

use std::borrow::Cow;
use std::ops::Range;
use std::sync::Arc;

use litchi_core::selector::Position;
use litchi_ppt::powerpoint95::ShapeText;

use super::Ppt;
use super::elements::Element;
use super::node::Node;
use super::spec::Kind;
use crate::node::{PathStep, Value};
use crate::value::Length;

#[derive(Clone)]
pub(crate) struct Text {
    pub(super) slide: usize,
    pub(super) index: usize,
    pub(super) kind: Kind,
    span: Option<Range<usize>>,
    run: Option<usize>,
}

impl Text {
    pub(super) fn shape(slide: usize, index: usize, kind: Kind) -> Self {
        Self {
            slide,
            index,
            kind,
            span: None,
            run: None,
        }
    }

    pub(super) fn source<'f>(&self, file: &'f Ppt) -> Option<&'f ShapeText> {
        file.powerpoint95()?
            .slides()
            .get(self.slide)?
            .texts()
            .get(self.index)
    }

    pub(super) fn text<'f>(&self, file: &'f Ppt) -> Option<&'f str> {
        let text = self.source(file)?.text();
        match &self.span {
            Some(span) => text.get(span.clone()),
            None => Some(text),
        }
    }

    pub(super) fn value<'f>(&self, file: &'f Ppt, key: &str) -> Option<Value<'f>> {
        let shape = self.source(file)?;
        if self.kind == Kind::Placeholder && matches!(key, "name" | "placeholderType") {
            return shape
                .placeholder_name()
                .map(|name| Value::Text(Cow::Borrowed(name)));
        }
        let run = shape.runs().get(self.run?)?;
        match key {
            "font" | "font.latin" => run.font_name().map(|name| Value::Text(Cow::Borrowed(name))),
            "size" => run
                .font_size()
                .map(|points| Value::Length(Length::from_points(i32::from(points)))),
            "bold" => Some(Value::Bool(run.bold())),
            "italic" => Some(Value::Bool(run.italic())),
            "underline" => Some(Value::Token(if run.underline() {
                "single"
            } else {
                "none"
            })),
            _ => None,
        }
    }

    pub(super) const fn child_kind(&self) -> Option<Kind> {
        match self.kind {
            Kind::Shape | Kind::Placeholder => Some(Kind::Paragraph),
            Kind::Paragraph => Some(Kind::Run),
            _ => None,
        }
    }

    pub(super) fn children<'f>(&self, node: &Node<'f>) -> Option<Children<'f>> {
        let shape = self.source(node.file())?;
        let span = self.span.clone().unwrap_or(0..shape.text().len());
        let run = shape
            .runs()
            .partition_point(|r| r.range().end <= span.start);
        Some(Children {
            parent: Arc::clone(&node.steps),
            file: node.file(),
            shape,
            position: self.clone(),
            kind: self.child_kind()?,
            span,
            run,
            ordinal: 0,
        })
    }
}

/// A cursor over one shape or paragraph. Each pull advances past the
/// selected bytes, including when one style spans several paragraphs.
pub(super) struct Children<'f> {
    parent: Arc<[PathStep<'static>]>,
    file: &'f Ppt,
    shape: &'f ShapeText,
    position: Text,
    kind: Kind,
    span: Range<usize>,
    run: usize,
    ordinal: usize,
}

impl Children<'_> {
    fn piece(&mut self) -> Option<Text> {
        let mut child = self.position.clone();
        child.kind = self.kind;
        let text = self.shape.text();
        if self.kind == Kind::Paragraph {
            let start = self.span.start;
            let part = text.get(self.span.clone())?;
            let end = start + part.find('\n').unwrap_or(part.len());
            self.span.start = end + 1;
            child.span = Some(start..end);
            return Some(child);
        }
        while self.span.start < self.span.end {
            let start = self.span.start;
            let limit = if self.shape.runs().is_empty() {
                self.span.end
            } else {
                child.run = Some(self.run);
                self.shape
                    .runs()
                    .get(self.run)?
                    .range()
                    .end
                    .min(self.span.end)
            };
            let part = text.get(start..limit)?;
            let end = start + part.find('\x0b').unwrap_or(part.len());
            self.span.start = (end + 1).min(limit);
            if self.span.start == limit {
                self.run += 1;
            }
            if start < end {
                child.span = Some(start..end);
                return Some(child);
            }
        }
        None
    }
}

impl<'f> Iterator for Children<'f> {
    type Item = Node<'f>;

    fn next(&mut self) -> Option<Self::Item> {
        let piece = self.piece()?;
        let step = PathStep::at(self.kind.name(), Position::new(self.ordinal));
        self.ordinal += 1;
        Some(Node::element_node(
            self.file,
            &self.parent,
            step,
            Element::Legacy(piece),
        ))
    }

    fn count(mut self) -> usize {
        let mut count = 0;
        while self.piece().is_some() {
            count += 1;
        }
        count
    }
}
