//! Change only the fill of the direct p:cSld/p:bg. Existing effects,
//! attributes and extension lists stay attached to their owner.
use super::{
    Result, Splices, child, children, element_scope,
    guard::{
        self, Consumed,
        Namespace::{Drawing, Presentation},
    },
    invalid, root, unsupported_property,
};
use quick_xml::name::NamespaceResolver;

pub(in crate::opened) fn replace(
    xml: &[u8],
    fill: &str,
    (p, a, r): (&str, &str, &str),
    limit: usize,
) -> Result<Vec<u8>> {
    let ambiguous = || unsupported_property("the background has competing or unsupported owners");
    let document = root(xml)?;
    let mut scope = NamespaceResolver::default();
    let mut parent = document;
    let mut path = Vec::new();
    for &name in &[b"cSld".as_slice(), b"bg", b"bgPr"] {
        let kids = children(xml, &parent)?;
        if kids.iter().any(|kid| {
            matches!(kid.local(xml), b"AlternateContent")
                && memchr::memmem::find(&xml[kid.span.clone()], b"bg").is_some()
        }) {
            return Err(ambiguous());
        }
        scope = element_scope(xml, &parent, &scope)?;
        let visible = guard::filter_scoped(
            xml,
            &parent,
            &kids,
            Some(&scope),
            Presentation,
            Consumed::Only(&[name, b"bgRef"]),
        )?;
        if kids.iter().filter(|k| k.local(xml) == name).count()
            != visible.iter().filter(|k| k.local(xml) == name).count()
        {
            return Err(ambiguous());
        }
        let Some(next) = child(xml, &visible, name) else {
            if name == b"cSld" || parent.empty {
                return Err(ambiguous());
            }
            if name == b"bgPr" && child(xml, &visible, b"bgRef").is_none() {
                return Err(ambiguous());
            }
            break;
        };
        if name == b"bgPr" && child(xml, &visible, b"bgRef").is_some() {
            return Err(ambiguous());
        }
        path.push(next.clone());
        parent = next.clone();
    }
    let (span, bytes) = match (path.as_slice(), fill.is_empty()) {
        ([common], false) => (
            common.open_end..common.open_end,
            format!(
                r#"<p:bg xmlns:p="{p}" xmlns:a="{a}" xmlns:r="{r}"><p:bgPr>{fill}</p:bgPr></p:bg>"#
            ),
        ),
        ([_, bg, ..], true) => (bg.span.clone(), String::new()),
        ([_, bg], false) => {
            let kids = children(xml, bg)?;
            let reference = child(xml, &kids, b"bgRef").ok_or_else(ambiguous)?;
            (
                reference.span.clone(),
                format!(r#"<p:bgPr xmlns:p="{p}" xmlns:a="{a}" xmlns:r="{r}">{fill}</p:bgPr>"#),
            )
        },
        ([_, _, props], false) => {
            let scope = element_scope(xml, props, &scope)?;
            let kids = children(xml, props)?;
            let mut choices = kids.iter().filter(|k| {
                matches!(
                    k.local(xml),
                    b"solidFill" | b"noFill" | b"gradFill" | b"blipFill" | b"pattFill" | b"grpFill"
                )
            });
            let paint = choices.next().ok_or_else(ambiguous)?;
            if choices.next().is_some() || !guard::member(xml, paint, &scope, Drawing)? {
                return Err(ambiguous());
            }
            (paint.span.clone(), {
                let at = fill.find([' ', '>']).ok_or_else(ambiguous)?;
                format!(
                    r#"{} xmlns:a="{a}" xmlns:r="{r}"{}"#,
                    &fill[..at],
                    &fill[at..]
                )
            })
        },
        ([_], true) => return Ok(xml.to_vec()),
        _ => return Err(invalid("missing common slide data")),
    };
    let observed = xml
        .len()
        .saturating_sub(span.len())
        .saturating_add(bytes.len());
    if observed > limit {
        return Err(crate::Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::OutputBytes),
            observed,
            maximum: limit,
        });
    }
    let mut edits = Splices::new();
    edits.replace(span, bytes.into_bytes());
    edits.apply(xml)
}
