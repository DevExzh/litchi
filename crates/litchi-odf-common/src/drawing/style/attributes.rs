//! Namespace-aware start tag edits.
use super::{StartTag, escape_attribute, invalid};
use litchi_core::Result;
use quick_xml::{
    Reader,
    events::Event,
    name::{NamespaceResolver, PrefixDeclaration, QName, ResolveResult},
};

/// In-scope namespace bindings for a start tag.
#[derive(Clone, Default, Debug)]
pub struct AttributeScope(NamespaceResolver);

impl AttributeScope {
    /// Include declarations from the outermost ancestor through the target.
    ///
    /// # Errors
    /// Returns an error for malformed namespace declarations.
    pub fn include(&mut self, tag: &str) -> Result<()> {
        if tag.contains("xmlns") {
            let (Event::Start(start) | Event::Empty(start)) = Reader::from_str(tag)
                .read_event()
                .map_err(|e| invalid(e.to_string()))?
            else {
                return Err(invalid("expected an XML start tag"));
            };
            self.0.push(&start).map_err(|e| invalid(e.to_string()))?;
        }
        Ok(())
    }

    /// An in-scope nonempty prefix for attributes in this namespace.
    pub fn prefix(&self, uri: &str) -> Option<&str> {
        self.0.bindings().find_map(|(prefix, ns)| match prefix {
            PrefixDeclaration::Named(p) if ns.0 == uri.as_bytes() => std::str::from_utf8(p).ok(),
            _ => None,
        })
    }

    fn matches(&self, key: &str, uri: &str, local: &str) -> bool {
        let (ns, name) = self.0.resolve_attribute(QName(key.as_bytes()));
        name.into_inner() == local.as_bytes()
            && matches!(ns, ResolveResult::Bound(ns) if ns.0 == uri.as_bytes())
    }

    /// Replace or remove one attribute by expanded name. For additions use
    /// an existing binding or declare a free prefix on this element.
    ///
    /// # Errors
    /// Returns an error for a malformed tag or an unqualified requested name.
    pub fn set(&mut self, tag: &str, uri: &str, name: &str, value: Option<&str>) -> Result<String> {
        let (preferred, local) = name
            .split_once(':')
            .ok_or_else(|| invalid("expected a qualified name"))?;
        let mut out = tag.to_owned();
        if let Some(a) = StartTag::parse(tag)?
            .attributes
            .into_iter()
            .find(|a| self.matches(a.key, uri, local))
        {
            // Both slices borrow the input, including an empty value.
            let offset = |s: &str| s.as_ptr() as usize - tag.as_ptr() as usize;
            let start = offset(a.value);
            let end = start + a.value.len();
            if let Some(value) = value {
                let mut escaped = escape_attribute(value);
                if a.quote == '\'' {
                    escaped = escaped.replace('\'', "&apos;");
                }
                out.replace_range(start..end, &escaped);
            } else {
                out.replace_range(offset(a.key) - 1..end + 1, "");
            }
        } else if let Some(value) = value {
            let mut extra = String::new();
            let mut free = preferred.to_owned();
            let mut declare = false;
            let prefix = if self.matches(name, uri, local) {
                preferred
            } else if let Some(p) = self.prefix(uri) {
                p
            } else {
                while self
                    .0
                    .bindings()
                    .any(|(p, _)| p == PrefixDeclaration::Named(free.as_bytes()))
                {
                    free.push('_');
                }
                declare = true;
                extra = format!(" xmlns:{free}=\"{}\"", escape_attribute(uri));
                &free
            };
            extra.push_str(&format!(
                " {prefix}:{local}=\"{}\"",
                escape_attribute(value)
            ));
            out.insert_str(tag.len() - if tag.ends_with("/>") { 2 } else { 1 }, &extra);
            if declare {
                self.include(&out)?;
            }
        }
        Ok(out)
    }
}
