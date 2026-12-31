//! A chart or another document inside draw:object has its own body, text
//! and styles. Keep scanning its XML for depth, entities and well-formedness,
//! but omit it from the slide parser's input. Page ranges use the original.

#[derive(Default)]
pub(super) struct OuterDocument {
    depth: Option<usize>,
    cursor: usize,
    content: Vec<u8>,
}

impl OuterDocument {
    pub(super) fn inside_object(&self) -> bool {
        self.depth.is_some()
    }

    pub(super) fn start(&mut self, xml: &str, depth: usize, end: usize) -> super::Result<()> {
        let start = super::event_start(xml, end)?;
        self.content
            .extend_from_slice(&xml.as_bytes()[self.cursor..start]);
        self.depth = Some(depth);
        Ok(())
    }

    pub(super) fn end(&mut self, depth: usize, end: usize) {
        if self.depth == Some(depth) {
            self.cursor = end;
            self.depth = None;
        }
    }

    pub(super) fn finish<'a>(&'a mut self, xml: &'a [u8]) -> &'a [u8] {
        if self.cursor == 0 {
            return xml;
        }
        self.content.extend_from_slice(&xml[self.cursor..]);
        &self.content
    }
}
