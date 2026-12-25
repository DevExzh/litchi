//! The paragraph and run shortcuts of a Writer header or footer.
use super::super::{
    parts::region_type,
    props::{align, character},
};
use super::{
    Code, Coerced, Commit, Edit, Kind, LimitKind, Node, Odt, Path, Props, Result, SemanticLimits,
    bound, child_path, coerce, finish, formatting, paragraph, refusal, required, spec,
    staging_error, text_of,
};
use crate::node::Value;
use litchi_odt::body::{
    REGION_FIELDS, RegionUpdate,
    parts::{Region, RegionKind as R},
};

static KINDS: [R; 6] = [
    R::Header,
    R::HeaderLeft,
    R::HeaderFirst,
    R::Footer,
    R::FooterLeft,
    R::FooterFirst,
];
static SLOTS: [usize; 10] = [0, 0, 0, 2, 0, 12, 13, 16, 17, 18];

fn unsupported(name: &str) -> crate::Error {
    refusal(
        Code::UnsupportedProperty,
        "cannot apply this property to the selected ODT header or footer",
    )
    .with_property_wire(name)
}

fn field(region: Region<'_>) -> Option<(&'static str, String)> {
    let field = region.trailing_field()?;
    let i = REGION_FIELDS.iter().position(|n| *n == field.name())?;
    Some((spec::FIELD_NAMES[i], field.text()))
}

pub(in crate::format::odt) fn value(region: Region<'_>, index: usize) -> Option<Value<'static>> {
    if index == 10 {
        return Some(Value::Token(field(region)?.0));
    }
    let mut common = None;
    for node in region.formatting_nodes()? {
        let block = matches!(
            node.kind(),
            litchi_odt::body::Kind::Paragraph | litchi_odt::body::Kind::Heading
        );
        if !block && index < 5 {
            continue;
        }
        // An enclosing paragraph supplies defaults to nested spans.
        // Count its own value only where it also has unwrapped text.
        if index >= 5
            && node.children().next().is_some()
            && node.children().all(|n| {
                matches!(
                    n.kind(),
                    litchi_odt::body::Kind::Span | litchi_odt::body::Kind::Hyperlink
                )
            })
        {
            continue;
        }
        let v = std::iter::successors(Some(node), |n| n.parent()).find_map(|n| {
            let style = n.formatting_style(&n.style_name()?)?;
            let (p, t) = style.resolved_properties();
            match index {
                3 => align(p.align()),
                4 => style
                    .right_to_left()
                    .map(|rtl| Value::Token(if rtl { "rtl" } else { "ltr" })),
                _ => character(t, SLOTS[index] - 12),
            }
        })?;
        if common.as_ref().is_some_and(|old| old != &v) {
            return None;
        }
        common = Some(v);
    }
    common
}

pub(super) fn stage(
    edit: &mut Edit,
    kind: Kind,
    source: Option<Region<'_>>,
    props: &Props<'_>,
) -> Result<R> {
    let mut update = RegionUpdate::default();
    let header = kind == Kind::Header;
    let mut names = [None; 11];
    let mut same = source.is_some();
    for (key, v) in props {
        let name = key.as_str();
        let (i, spec) = spec::STORY_PROPS
            .iter()
            .enumerate()
            .find(|(_, s)| {
                s.name.eq_ignore_ascii_case(name)
                    && if source.is_some() {
                        s.access.set
                    } else {
                        s.access.add
                    }
            })
            .ok_or_else(|| unsupported(name))?;
        if names[i].replace(name).is_some() {
            return Err(unsupported(name));
        }
        let input = coerce(v, spec.ty, spec.name).map_err(|e| {
            if i == 3
                && v.as_text().is_some_and(|v| {
                    paragraph::matches_any(
                        v,
                        "distribute mediumKashida highKashida lowKashida thaiDistribute numTab",
                    )
                })
            {
                unsupported(name)
            } else {
                e.with_property_wire(name)
            }
        })?;
        match (i, input) {
            (0, v) => update.text = Some(required(text_of(v, "text")?, "text")?),
            (1, Some(Coerced::Token(t))) => {
                update.kind = KINDS
                    .iter()
                    .copied()
                    .find(|k| k.is_header() == header && region_type(*k) == t)
            },
            (4, Some(Coerced::Token(t))) => update.paragraph.right_to_left = Some(t == "rtl"),
            (10, Some(Coerced::Token(t))) => {
                update.field = spec::FIELD_NAMES
                    .iter()
                    .position(|n| *n == t)
                    .map(|i| REGION_FIELDS[i])
            },
            (3 | 5..=9, v) => {
                if i == 9 && matches!(&v,Some(Coerced::Text(font)) if font.len()>256) {
                    return Err(unsupported(name));
                }
                formatting::set(SLOTS[i], v, &mut update.character, &mut update.paragraph)
                    .map_err(|e| {
                        if i == 8 {
                            unsupported(name)
                        } else {
                            e.with_property_wire(name)
                        }
                    })?;
            },
            _ => return Err(super::wrong(spec.name).with_property_wire(name)),
        }
        if let Some(r) = source
            && i >= 3
            && same
        {
            same = match value(r, i) {
                Some(current) => paragraph::equal(v, spec.ty, &current)?,
                None => false,
            };
        }
    }
    let target = update
        .kind
        .or_else(|| source.map(Region::kind))
        .unwrap_or(if header { R::Header } else { R::Footer });
    if source.is_none() {
        update.kind = Some(target);
    }
    if let Some(r) = source {
        if let Some(key) = names[3..10].iter().flatten().next()
            && (r.xml().contains(":change-")
                || r.xml().contains(":tracked-changes")
                || r.xml().contains(":table")
                || r.xml().contains(":list>"))
        {
            return Err(unsupported(key));
        }
        if let Some(text) = &update.text
            && r.text().is_ok_and(|old| old == *text)
        {
            update.text = None;
        }
        if update.kind == Some(r.kind()) {
            update.kind = None;
        }
        if update.kind.is_none() && update.paragraph.is_empty() && update.character.is_empty() {
            if let Some(text) = &update.text {
                let name = names[0].unwrap_or("text");
                edit.set_region_text(&r, text).map_err(|e| match e {
                    litchi_odf_common::Error::Core(litchi_core::Error::Refused(_))
                    | litchi_odf_common::Error::Refused(_) => unsupported(name),
                    _ => staging_error(e).with_property_wire(name),
                })?;
            }
            return Ok(target);
        }
        if same
            && update.text.is_none()
            && r.formatting_nodes().is_some_and(|mut nodes| {
                !nodes.any(|n| {
                    n.style_name()
                        .and_then(|name| n.formatting_style(&name))
                        .is_some_and(|s| {
                            s.resolved_properties()
                                .1
                                .has_conflicting_attributes(&update.character)
                        })
                })
            })
        {
            update.character = Default::default();
            update.paragraph = Default::default();
            if update.kind.is_none() {
                return Ok(target);
            }
        }
    }
    let supplied = names.iter().flatten().next().copied().unwrap_or("type");
    edit.edit_region(source.map(|r| r.index()), &update)
        .map_err(|e| match e {
            litchi_odf_common::Error::Core(litchi_core::Error::Refused(_))
            | litchi_odf_common::Error::Refused(_) => unsupported(names[0].unwrap_or(supplied)),
            litchi_odf_common::Error::Core(litchi_core::Error::Unsupported(_)) => {
                unsupported(names[1].unwrap_or(supplied))
            },
            _ => staging_error(e).with_property_wire(supplied),
        })?;
    Ok(target)
}

pub(super) fn add(
    file: &Odt,
    parent: &Node<'_>,
    kind: Kind,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    bound(LimitKind::Operations, 1, limits.max_operations())?;
    let expanded;
    let source = if let Some(flat) = file.flat()
        && let Some(doc) = flat.with_page_containers().map_err(super::core_error)?
    {
        expanded = Odt::from_flat_document(doc, file.origin().cloned())?;
        &expanded
    } else {
        file
    };
    let mut edit = source.body_edit()?;
    let target = stage(&mut edit, kind, None, props)?;
    let mut commit = finish(source, edit, 1, limits)?;
    commit.before = file.clone();
    let body = commit.after.body()?;
    let parts = litchi_odt::body::Parts::master_pages(body).map_err(super::core_error)?;
    let ordinal = parts
        .view(body)
        .regions()
        .filter(|r| r.kind().is_header() == target.is_header())
        .position(|r| r.kind() == target)
        .ok_or_else(|| refusal(Code::InternalError, "missing added ODT region"))?;
    Ok((commit, child_path(parent, kind, ordinal)))
}

impl Node<'_> {
    /// Only the first master page can be reconstructed on a new document.
    pub(crate) fn dump_regions(&self, add: &mut dyn FnMut(bool, Props<'static>)) -> Result<bool> {
        let body = self.odt.body()?;
        if !body.has_regions() {
            return Ok(false);
        }
        let Ok(parts) = litchi_odt::body::Parts::master_pages(body) else {
            return Ok(true);
        };
        let mut seen = 0u8;
        let mut omitted = false;
        for region in parts.view(body).regions() {
            let bit = 1 << region.kind() as u8;
            if region.master_index() != 0
                || !region.displayed()
                || seen & bit != 0
                || region.xml().len() > 1024 * 1024
            {
                omitted = true;
                continue;
            }
            let Ok(mut text) = region.text() else {
                omitted = true;
                continue;
            };
            if text.len() > 1024 * 1024
                || litchi_odt::body::authored_size(
                    body,
                    &text,
                    &Default::default(),
                    &Default::default(),
                ) > super::coalesce::MAX_APPEND_AUTHORED
            {
                omitted = true;
                continue;
            }
            let mut props = Props::new();
            props.push(crate::Key::wire("type"), region_type(region.kind()));
            if let Some((token, result)) = field(region)
                && text.ends_with(&result)
            {
                text.truncate(text.len() - result.len());
                props.push(crate::Key::wire("field"), token);
            } else if region.xml().contains(":page-") {
                omitted = true;
            }
            props.push(crate::Key::wire("text"), text);
            for (i, spec) in spec::STORY_PROPS.iter().enumerate().take(10).skip(3) {
                if let Some(v) = value(region, i) {
                    let wire = v.as_scalar().display(Some(spec.ty)).to_string();
                    if super::replayable(spec.name, &v) && spec.ty.coerce(&wire).is_ok() {
                        props.push(crate::Key::wire(spec.name), wire);
                    } else {
                        omitted = true;
                    }
                }
            }
            add(region.kind().is_header(), props);
            seen |= bit;
        }
        Ok(omitted)
    }
}
