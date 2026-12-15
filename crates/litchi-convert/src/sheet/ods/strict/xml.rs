//! A small, bounded, namespace-spelling-sensitive XML tree. Unknown prefixes,
//! rebinding and markup compatibility branches must not disappear during a
//! semantic read. The grammar checks every attribute, including declarations.
use super::{Check, Item};
use litchi_opc::xml_attributes::BytesStartExt;
use quick_xml::{Reader, events::Event};

#[derive(Debug)]
pub(super) struct Element {
    pub(super) name: String,
    attrs: Vec<(String, String)>,
    pub(super) children: Vec<Self>,
    pub(super) text: String,
}

impl Element {
    fn make(tag: &quick_xml::events::BytesStart<'_>) -> Check<Self> {
        let name = std::str::from_utf8(tag.name().as_ref())
            .map_err(|_| Item::new("element encoding"))?
            .to_owned();
        let mut attrs = Vec::new();
        for attr in tag.checked_attributes() {
            let attr = attr.map_err(|_| Item::new(format!("{name} attributes")))?;
            let key = std::str::from_utf8(attr.key.as_ref())
                .map_err(|_| Item::new("attribute encoding"))?;
            let value = std::str::from_utf8(attr.value.as_ref())
                .map_err(|_| Item::new(format!("{name}/@{key}")))?;
            if attrs.len() == 16 || value.contains('&') {
                return Err(Item::new(format!("{name}/@{key}")));
            }
            attrs.push((key.to_owned(), value.to_owned()));
        }
        Ok(Self {
            name,
            attrs,
            children: Vec::new(),
            text: String::new(),
        })
    }

    pub(super) fn attr(&self, name: &str) -> Option<&str> {
        self.attrs
            .iter()
            .find(|(k, _)| k == name)
            .map(|(_, v)| v.as_str())
    }

    pub(super) fn required(&self, key: &str) -> Check<&str> {
        self.attr(key).ok_or_else(|| self.field(key))
    }

    pub(super) fn field(&self, key: &str) -> Item {
        Item::new(format!("{}/@{key}", self.name))
    }

    /// Variable fields are checked by the caller. No other field survives.
    pub(super) fn fields(&self, allowed: &[&str]) -> Check<()> {
        if let Some((k, _)) = self
            .attrs
            .iter()
            .find(|(k, _)| !allowed.contains(&k.as_str()))
        {
            return Err(self.field(k));
        }
        Ok(())
    }

    pub(super) fn exact(&self, attrs: &[(&str, &str)]) -> Check<()> {
        for (k, v) in &self.attrs {
            if !attrs.iter().any(|(name, value)| k == name && v == value) {
                return Err(self.field(k));
            }
        }
        for (k, _) in attrs {
            self.required(k)?;
        }
        Ok(())
    }

    pub(super) fn children_are(&self, names: &[&str]) -> Check<()> {
        for (i, c) in self.children.iter().enumerate() {
            if names.get(i).copied() != Some(c.name.as_str()) {
                return Err(Item::new(format!("{}/{}", self.name, c.name)));
            }
        }
        if let Some(missing) = names.get(self.children.len()) {
            return Err(Item::new(format!("{}/{}", self.name, missing)));
        }
        Ok(())
    }

    pub(super) fn leaf(&self, attrs: &[(&str, &str)]) -> Check<()> {
        self.exact(attrs)?;
        self.children_are(&[])
    }

    pub(super) fn root(&self, name: &str, ns: &str) -> Check<()> {
        if self.name != name {
            return Err(Item::new(&self.name));
        }
        if self.attr("xmlns") != Some(ns) {
            return Err(self.field("xmlns"));
        }
        Ok(())
    }
}

pub(super) fn parse(xml: &[u8]) -> Check<Element> {
    if xml.len() > 64 * 1024 {
        return Err(Item::new("XML part larger than 64 KiB"));
    }
    // The source auditor checks the complete XML 1.0 document and its
    // namespaces. Tokenization alone accepts malformed declarations and
    // adjacent attributes. Keep the lexical pass to inspect raw cell text.
    let _ = xml_minifier::audit::verify_source(xml, xml_minifier::audit::Limits::default())
        .map_err(|error| Item::new(format!("invalid XML ({error})")))?;
    let mut reader = Reader::from_reader(xml);
    let mut stack = Vec::<Element>::new();
    let mut root = None;
    let mut elements = 0;
    loop {
        let event = reader.read_event().map_err(|_| Item::new("invalid XML"))?;
        let node = match event {
            Event::Start(ref tag) | Event::Empty(ref tag) => {
                elements += 1;
                let node = Element::make(tag)?;
                if elements > 512 || stack.len() >= 10 {
                    return Err(Item::new(node.name));
                }
                if matches!(event, Event::Start(_)) {
                    stack.push(node);
                    continue;
                }
                node
            },
            Event::End(_) => stack.pop().ok_or_else(|| Item::new("unexpected end tag"))?,
            Event::Text(txt) => {
                let raw =
                    std::str::from_utf8(txt.as_ref()).map_err(|_| Item::new("text encoding"))?;
                if let Some(parent) = stack.last_mut()
                    && matches!(parent.name.as_str(), "v" | "definedName")
                {
                    if !parent.text.is_empty() {
                        return Err(Item::new(&parent.name));
                    }
                    parent.text = raw.to_owned();
                } else if !raw.bytes().all(|b| b.is_ascii_whitespace()) {
                    return Err(Item::new(format!(
                        "{}/text()",
                        stack.last().map_or("document", |e| e.name.as_str())
                    )));
                }
                continue;
            },
            Event::Decl(d)
                if elements == 0
                    && d.version().is_ok_and(|v| v.as_ref() == b"1.0")
                    && d.encoding()
                        .is_none_or(|e| e.is_ok_and(|v| v.eq_ignore_ascii_case(b"UTF-8"))) =>
            {
                continue;
            },
            Event::Eof if stack.is_empty() => {
                return root.ok_or_else(|| Item::new("missing XML root"));
            },
            _ => {
                return Err(Item::new(format!(
                    "{} unsupported XML token",
                    stack.last().map_or("document", |e| e.name.as_str())
                )));
            },
        };
        if let Some(parent) = stack.last_mut() {
            parent.children.push(node);
        } else if root.replace(node).is_some() {
            return Err(Item::new("multiple XML roots"));
        }
    }
}

#[cfg(test)]
mod tests {
    use super::parse;

    #[test]
    fn every_part_requires_well_formed_xml() {
        for good in [
            "<a/>",
            "<?xml version='1.0'?><a/>",
            "<?xml version='1.0' encoding='utf-8' standalone='no'?><a x='1' y='2'/>",
            "<?xml version='1.0' standalone='yes'?><a>\n\t</a>",
        ] {
            assert!(parse(good.as_bytes()).is_ok(), "{good}");
        }
        for bad in [
            "<?xml version='1.0' unknown='1'?><a/>",
            "<?xml version='1.0' standalone='true'?><a/>",
            "<?xml version='1.0' standalone='yes' encoding='UTF-8'?><a/>",
            "<?xml version='1.0'encoding='UTF-8'?><a/>",
            "<?xml version='1.0' standaloneExtra='yes'?><a/>",
            "<?xml version='1.0'?><?xml version='1.0'?><a/>",
            " <?xml version='1.0'?><a/>",
            "<?xml version='1.0'?><?xml\tversion='1.0'?><a/>",
            "<a x='1'y='2'/>",
            "<a x='1' x='2'/>",
            "<a\x0cx='a'/>",
            "<a x='\x0b'/>",
            "<a>\u{ffff}</a>",
            "<x:a/>",
            "<a></b>",
        ] {
            assert!(parse(bad.as_bytes()).is_err(), "{bad}");
        }
    }
}
