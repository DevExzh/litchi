//! Optional effective formatting for a directly addressed node or predicate.
mod context;
pub(super) mod keys;
use super::{Kind, Node, node::Value as Item, parts, props, props::Props};
use crate::{
    Result,
    node::{Format, Value},
};
use litchi_docx::styles::catalog::effective::{Resolved, Resolver, Source};
use std::borrow::Cow;
use std::sync::OnceLock;

#[derive(Default)]
pub(crate) struct Cache {
    styles: OnceLock<Box<Resolver>>,
    context: context::Cache,
}

pub(crate) type Values = Vec<Option<Value<'static>>>;

pub(super) fn start(kind: Kind) -> Option<usize> {
    use super::spec::{PARAGRAPH_PROPS, RUN_PROPS};
    Some(match kind {
        Kind::Paragraph => PARAGRAPH_PROPS.len(),
        Kind::Run => RUN_PROPS.len(),
        Kind::Style => parts::STYLE_PROPS.len(),
        _ => return None,
    })
}

impl Node<'_> {
    pub(crate) fn direct(mut self) -> Self {
        self.direct = true;
        self
    }

    pub(crate) fn key_format(&self, key: &str) -> Result<Format<'_>> {
        self.read_format(key.starts_with("effective."))
    }

    pub(crate) fn view_format(&self, depth: u32) -> Result<Format<'_>> {
        self.read_format(self.direct && depth != 0)
    }

    fn read_format(&self, resolve: bool) -> Result<Format<'_>> {
        let owner = self.docx.owner();
        owner.check_source()?;
        owner.finish(props::entries(self, true, resolve))
    }
}

#[cold]
#[inline(never)]
pub(super) fn read(node: &Node<'_>, local: &Props<'_>) -> Values {
    let docx = node.docx;
    let cache = &docx.parts().effective;
    let resolver = cache.styles.get_or_init(|| {
        let styles = parts::shared_styles(docx).ok().flatten().cloned();
        let theme = docx.theme_xml().ok().flatten();
        let settings = theme.as_ref().and_then(|_| {
            parts::source_or(docx, |p| p.settings_xml(), |p| p.settings_xml())
                .ok()
                .flatten()
        });
        Box::new(Resolver::new(
            styles,
            theme.as_deref().map(Vec::as_slice),
            settings.as_deref().map(Vec::as_slice),
        ))
    });
    let first;
    let context = cache.context.read(node);
    let (p, r) = match (&node.value, local) {
        (Item::Part(parts::PartValue::Style(i)), _) => {
            let value = parts::styles(docx)
                .ok()
                .flatten()
                .and_then(|c| c.entries().get(*i as usize))
                .and_then(|e| resolver.style(e.id(), parts::numbering(docx).ok().flatten()));
            return value.map_or_else(Vec::new, |v| style(node, &v));
        },
        (Item::Paragraph { paragraph, .. }, Props::Paragraph { props, .. }) => {
            first = paragraph
                .addressable_runs()
                .ok()
                .and_then(|runs| runs.first()?.direct_properties().ok());
            (props.as_ref(), first.as_ref().or(props.mark.as_deref()))
        },
        (Item::Run(_), Props::Run(r)) => {
            let Some(p) = context.paragraph.as_deref() else {
                return Vec::new();
            };
            (p, Some(r.as_ref()))
        },
        _ => return Vec::new(),
    };
    // Only the style view requests paragraph properties. Level rPr
    // formats the list marker, so text reads need no numbering part.
    let v = resolver.resolve(p, r, context.cell(), None);
    let mut out = Values::with_capacity(20);
    let mut push = |pair| append(&mut out, node, pair, false);
    push(
        v.size
            .and_then(|(s, src)| Some((props::half_points(s.0)?, src))),
    );
    for font in v.fonts {
        push(font.map(|(s, src)| (text(s), src)));
    }
    push(v.bold.map(|(x, s)| (Value::Bool(x), s)));
    push(v.italic.map(|(x, s)| (Value::Bool(x), s)));
    push(v.color.map(|(x, s)| (Value::Color(props::hex_color(x)), s)));
    push(
        v.underline
            .map(|(x, s)| (Value::Token(x.style.as_str()), s)),
    );
    append(
        &mut out,
        node,
        v.rtl.map(|(x, s)| (Value::Bool(x), s)),
        true,
    );
    out
}

fn text(s: &str) -> Value<'static> {
    Value::Text(Cow::Owned(s.to_owned()))
}

fn append(
    out: &mut Values,
    node: &Node<'_>,
    pair: Option<(Value<'static>, Source<'_>)>,
    direct: bool,
) {
    let Some((v, src)) = pair.filter(|(_, s)| direct || *s != Source::Direct) else {
        out.extend([None, None]);
        return;
    };
    let path = match src {
        // These characters would turn the id into steps or predicates.
        Source::Style(id) if id.is_empty() || id.contains(['/', '[', ']']) => {
            out.extend([Some(v), None]);
            return;
        },
        Source::Style(id) => format!("/styles/{id}"),
        Source::Defaults => "/docDefaults".into(),
        Source::Direct => node.canonical_path().to_string(),
        Source::Level(id, n) => format!("/numbering/abstractNum[@id={id}]/level[@ilvl={n}]"),
    };
    out.extend([Some(v), Some(Value::Text(Cow::Owned(path)))]);
}

fn style(node: &Node<'_>, v: &Resolved<'_>) -> Values {
    use super::spec::{PARAGRAPH_PROPS, index_of};
    let mut out = Values::with_capacity(14);
    let mut push = |pair| append(&mut out, node, pair, true);
    let mut p = litchi_docx::properties::Paragraph::default();
    p.justification = v.alignment.map(|x| x.0);
    p.bidi = v.bidi.map(|x| x.0);
    let spacing = p.spacing.get_or_insert_default();
    spacing.before = v.before.map(|x| x.0);
    spacing.after = v.after.map(|x| x.0);
    spacing.line = v.line.map(|x| x.0);
    spacing.line_rule = v.rule;
    macro_rules! property {
        ($field:ident,$name:literal) => {{
            const AT: usize = index_of(PARAGRAPH_PROPS, $name);
            push(
                v.$field
                    .and_then(|(_, src)| Some((props::paragraph_value(&p, None, AT)?, src))),
            );
        }};
    }
    property!(alignment, "align");
    property!(bidi, "direction");
    push(v.highlight.map(|(x, s)| (Value::Token(x.as_str()), s)));
    property!(line, "lineSpacing");
    property!(before, "spaceBefore");
    property!(after, "spaceAfter");
    push(v.strike.map(|(x, s)| (Value::Bool(x), s)));
    out
}

/// The read-only suffix is absent from the write tables. Only replace
/// the unknown-key diagnostic when the element actually declares the key.
#[cold]
pub(super) fn refusal(kind: Kind, name: &str, unknown: crate::Error) -> crate::Error {
    if kind.spec().props.iter().any(|p| {
        p.name.eq_ignore_ascii_case(name) && p.access.get && !p.access.set && !p.access.add
    }) {
        crate::Error::new(
            crate::Code::UnsupportedProperty,
            "the property is not writable by this operation",
        )
    } else {
        unknown
    }
}
