//! A text effect as a small tree of its elements.

use litchi_core::xml::{escape_xml, is_ncname};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

const MAX_DEPTH: usize = 64;

/// One element of a text effect. Names have no prefix, as every element and
/// attribute of an effect belongs to the namespace of Word 2010.
///
/// ```
/// use litchi_docx::properties::EffectElement;
///
/// let mut glow = EffectElement::parse(r#"<glow rad="63500"/>"#).unwrap();
/// glow.set("rad", "12700".into());
/// assert_eq!(glow.get("rad"), Some("12700"));
/// ```
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct EffectElement {
    /// The local name.
    pub name: String,
    /// The local names and values of the attributes.
    pub attributes: Vec<(String, String)>,
    /// The child elements.
    pub children: Vec<Self>,
}

impl EffectElement {
    /// Read one element whose names share one prefix or have none.
    /// Namespace declarations and `mc:Ignorable` are left out. `None` for
    /// anything else, such as text or a second prefix.
    #[must_use]
    pub fn parse(xml: &str) -> Option<Self> {
        let mut reader = Reader::from_reader(xml.as_bytes());
        let mut stack: Vec<Self> = Vec::new();
        let mut prefix = None;
        loop {
            let event = reader.read_event().ok()?;
            let done = match &event {
                Event::Start(tag) | Event::Empty(tag) => {
                    let own = tag.name().prefix().map(|prefix| prefix.as_ref().to_vec());
                    let prefix = &*prefix.get_or_insert_with(|| own.clone());
                    if *prefix != own || stack.len() >= MAX_DEPTH {
                        return None;
                    }
                    let element = Self::open(tag, prefix.as_deref())?;
                    if matches!(event, Event::Start(_)) {
                        stack.push(element);
                        continue;
                    }
                    element
                },
                Event::End(_) => stack.pop()?,
                Event::Text(text) if text.iter().all(u8::is_ascii_whitespace) => continue,
                Event::Comment(_) => continue,
                _ => return None,
            };
            match stack.last_mut() {
                Some(parent) => parent.children.push(done),
                None => return Some(done),
            }
        }
    }

    fn open(tag: &BytesStart<'_>, prefix: Option<&[u8]>) -> Option<Self> {
        let local = |name: &[u8]| String::from_utf8(name.to_vec()).ok();
        let mut element = Self {
            name: local(tag.local_name().as_ref())?,
            ..Self::default()
        };
        for attribute in tag.checked_attributes() {
            let attribute = attribute.ok()?;
            let key = attribute.key;
            let own = key.prefix().map(|prefix| prefix.into_inner());
            if key.as_namespace_binding().is_some() || key.local_name().as_ref() == b"Ignorable" {
                continue;
            }
            if own != prefix {
                return None;
            }
            let value = attribute.normalized_value(quick_xml::XmlVersion::Implicit1_0);
            let value = value.ok()?.into_owned();
            let name = local(key.local_name().as_ref())?;
            element.attributes.push((name, value));
        }
        Some(element)
    }

    /// The value of an attribute.
    #[must_use]
    pub fn get(&self, name: &str) -> Option<&str> {
        let found = self.attributes.iter().find(|(key, _)| key == name);
        found.map(|(_, value)| value.as_str())
    }

    /// State an attribute, replacing its value.
    pub fn set(&mut self, name: &str, value: String) {
        match self.attributes.iter_mut().find(|(key, _)| key == name) {
            Some((_, old)) => *old = value,
            None => self.attributes.push((name.to_owned(), value)),
        }
    }

    pub(super) fn is_valid(&self) -> bool {
        is_ncname(&self.name)
            && self.attributes.iter().all(|(name, _)| is_ncname(name))
            && self.children.iter().all(Self::is_valid)
    }

    pub(super) fn write(&self, declaration: &str, xml: &mut String) {
        let mut push = |parts: &[&str]| parts.iter().for_each(|part| xml.push_str(part));
        push(&["<w14:", &self.name, declaration]);
        for (name, value) in &self.attributes {
            push(&[" w14:", name, "=\"", &escape_xml(value), "\""]);
        }
        if self.children.is_empty() {
            push(&["/>"]);
            return;
        }
        push(&[">"]);
        for child in &self.children {
            child.write("", xml);
        }
        xml.push_str("</w14:");
        xml.push_str(&self.name);
        xml.push('>');
    }
}
