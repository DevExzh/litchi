//! Apply a frame's text size to un-sized runs in caller-provided Office Math.

use litchi_drawingml::math::{Bindings, MATH};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::Event;
use quick_xml::name::{Namespace, QName, ResolveResult};
use quick_xml::reader::NsReader;

use super::{Error, Result, Splice, invalid};

fn bound_to(name: &ResolveResult<'_>, uri: &str, inherited: &Bindings) -> bool {
    match name {
        ResolveResult::Bound(Namespace(value)) => *value == uri.as_bytes(),
        ResolveResult::Unknown(prefix) => inherited
            .iter()
            .any(|(key, value)| prefix == key && value == uri.as_bytes()),
        ResolveResult::Unbound => false,
    }
}

/// PowerPoint reads the size from the DrawingML properties of each math
/// run. Keep any math properties before them and preserve explicit sizes.
pub(super) fn size_runs(
    omml: &mut String,
    size: u32,
    dml: &str,
    inherited: &Bindings,
    max_bytes: usize,
) -> Result<()> {
    let mut reader = NsReader::from_reader(omml.as_bytes());
    let mut splice = Splice::default();
    let mut depth = 0usize;
    let mut run = None;
    loop {
        let start = usize::try_from(reader.buffer_position())
            .map_err(|_| invalid("the equation is too large"))?;
        let (ns, event) = reader
            .read_resolved_event()
            .map_err(|e| Error::Xml(e.to_string()))?;
        match event {
            Event::Start(ref tag) | Event::Empty(ref tag) => {
                let local = tag.local_name();
                let math = bound_to(&ns, MATH, inherited);
                if math && local.as_ref() == b"r" && matches!(event, Event::Start(_)) {
                    let a = reader.resolver().resolve_element(QName(b"a:rPr")).0;
                    run = Some((depth + 1, bound_to(&a, dml, inherited)));
                } else if let Some((level, declared)) = run
                    && depth == level
                {
                    if local.as_ref() == b"rPr" && bound_to(&ns, dml, inherited) {
                        if !tag
                            .checked_attributes()
                            .flatten()
                            .any(|attr| attr.key.as_ref() == b"sz")
                        {
                            let at = start + 1 + tag.name().as_ref().len();
                            splice.replace(at..at, format!(r#" sz="{size}""#));
                        }
                        run = None;
                    } else if math && local.as_ref() == b"t" {
                        let extra = if declared {
                            String::new()
                        } else {
                            format!(r#" xmlns:a="{dml}""#)
                        };
                        splice.replace(start..start, format!(r#"<a:rPr{extra} sz="{size}"/>"#));
                        run = None;
                    }
                }
                depth += usize::from(matches!(event, Event::Start(_)));
            },
            Event::End(_) => {
                if run.is_some_and(|(level, _)| depth == level) {
                    run = None;
                }
                depth = depth.saturating_sub(1);
            },
            Event::Eof => break,
            _ => {},
        }
    }
    if !splice.edits.is_empty() {
        *omml = String::from_utf8(splice.apply(omml.as_bytes(), max_bytes)?)
            .map_err(|e| Error::Xml(e.to_string()))?;
    }
    Ok(())
}
