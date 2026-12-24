//! Active XML prefix bindings in spreadsheet and slide drawing sources.

use std::collections::HashMap;
use std::sync::Arc;

pub const XML_NAMESPACE: &[u8] = b"http://www.w3.org/XML/1998/namespace";
pub const XMLNS_NAMESPACE: &[u8] = b"http://www.w3.org/2000/xmlns/";

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Binding {
    pub prefix: Vec<u8>,
    pub uri: Vec<u8>,
    pub depth: usize,
}

/// Resolve an explicit prefix in the innermost active scope. The drawing
/// scanners reject an empty binding on a prefixed element.
pub fn resolve_prefix<'a>(
    by_prefix: &'a HashMap<Vec<u8>, Vec<Arc<Binding>>>,
    prefix: &[u8],
    element: bool,
) -> Result<Option<&'a [u8]>, &'static str> {
    if prefix == b"xml" {
        return Ok(Some(XML_NAMESPACE));
    }
    let Some(binding) = by_prefix.get(prefix).and_then(|stack| stack.last()) else {
        return Err("XML name uses an unbound namespace prefix");
    };
    if binding.uri.is_empty() && element {
        return Err("a prefixed XML name cannot use an empty namespace binding");
    }
    Ok((!binding.uri.is_empty()).then_some(binding.uri.as_slice()))
}
