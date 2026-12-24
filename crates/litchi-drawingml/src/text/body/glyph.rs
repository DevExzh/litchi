//! Gradient fill and outline of the characters of a run.
use super::GlyphPaint;
use crate::fill;
use crate::text::body::GlyphOutline;
use litchi_ooxml_common::xml::unqualified_attribute_value;
use quick_xml::NsReader;
use quick_xml::events::Event;
use quick_xml::name::NamespaceResolver;

impl GlyphPaint {
    /// Record the `a:gradFill` or `a:ln` that starts `xml`. Markup an edit
    /// cannot write back is only flagged.
    pub(super) fn read(&mut self, xml: &[u8], scope: &NamespaceResolver) {
        if self.read_element(xml, scope).is_none() {
            self.partial = true;
        }
    }

    fn read_element(&mut self, xml: &[u8], scope: &NamespaceResolver) -> Option<()> {
        let mut reader = NsReader::from_reader(xml);
        *reader.resolver_mut() = scope.clone();
        reader.config_mut().expand_empty_elements = true;
        let Event::Start(tag) = reader.read_event().ok()? else {
            return None;
        };
        if tag.local_name().as_ref() == b"gradFill" {
            let (gradient, alpha, _) =
                fill::direct::gradient(&tag, &mut reader, fill::direct::plain_color)?;
            if alpha.is_some_and(|alpha| alpha != 100_000) {
                return None;
            }
            self.gradient = Some(gradient);
            return Some(());
        }
        let outline = self.outline.insert(GlyphOutline::default());
        if let Some(width) = unqualified_attribute_value(&tag, b"w", tag.decoder()).ok()? {
            outline.width = Some(width.trim().parse().ok()?);
        }
        let Some(tag) = first(&mut reader)? else {
            fill::only_attributes(&tag, &[b"w"])?;
            return Some(());
        };
        match tag.local_name().as_ref() {
            b"noFill" => outline.hidden = true,
            b"solidFill" => outline.color = Some(fill::read_color(&mut reader)?),
            _ => return None,
        }
        // Dashes, caps and joins have no projection.
        if outline.hidden {
            fill::end(&mut reader)?;
        }
        fill::end(&mut reader)
    }
}

fn first<'a>(reader: &mut NsReader<&'a [u8]>) -> Option<Option<quick_xml::events::BytesStart<'a>>> {
    loop {
        match reader.read_event().ok()? {
            Event::Start(tag) => return Some(Some(tag)),
            Event::End(_) => return Some(None),
            Event::Text(_) | Event::Comment(_) => {},
            _ => return None,
        }
    }
}
