//! A query can print the same two format maps thousands of times. Reuse
//! only those maps in pretty JSON. All paths, text, counts, children and
//! view budgets still go through the ordinary serializer.

use super::{FormatOut, Node, SerializeError, Serializer, View, ViewOptions, Walk};
use crate::format::rtf;
use serde_json::value::RawValue;

struct Sample<'f>(rtf::Node<'f>, Box<RawValue>);

#[doc(hidden)]
pub struct RtfTableFormats<'f> {
    cell: Sample<'f>,
    paragraph: Sample<'f>,
}

impl<'f> RtfTableFormats<'f> {
    /// Take one cell and one paragraph as examples for a CLI query.
    #[must_use]
    pub fn new(nodes: &[Node<'f>], options: ViewOptions) -> Option<Self> {
        if options.depth != 1 || nodes.len() < 32 {
            return None;
        }
        let first = nodes.first()?;
        if first.as_rtf()?.element_kind() != rtf::Kind::Cell {
            return None;
        }
        let child = first.view_with(options).children().next()?.ok()?;
        // Match the indentation of the results array and its children.
        Some(Self {
            cell: sample(first, options, "\n      ")?,
            paragraph: sample(&child, options.depth(0), "\n          ")?,
        })
    }

    pub(super) fn get(&self, node: &Node<'_>, depth: u32) -> Option<&RawValue> {
        let sample = if depth == 1 {
            &self.cell
        } else {
            &self.paragraph
        };
        sample
            .0
            .same_table_format(node.as_rtf()?)
            .then_some(&sample.1)
    }

    /// Stream a single view of this query into its pretty JSON array.
    pub fn write<S: Serializer>(
        &self,
        view: &View<'_, '_>,
        serializer: S,
    ) -> Result<S::Ok, SerializeError<S::Error>> {
        let options = view.options();
        let mut walk = Walk::new(&options);
        walk.formats = Some(self);
        walk.write(view.node(), serializer)
    }
}

fn sample<'f>(node: &Node<'f>, options: ViewOptions, indent: &str) -> Option<Sample<'f>> {
    let format = FormatOut {
        walk: &Walk::new(&options),
        node,
        options,
    };
    let mut bytes = Vec::new();
    let out: &mut dyn std::io::Write = &mut bytes;
    // Share the CLI's buffered JSON serializer.
    serde_json::to_writer_pretty(&mut std::io::BufWriter::new(out), &format).ok()?;
    let json = std::str::from_utf8(&bytes).ok()?.replace('\n', indent);
    Some(Sample(*node.as_rtf()?, RawValue::from_string(json).ok()?))
}
