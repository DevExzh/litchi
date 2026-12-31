//! The paragraph and run shortcuts of a Writer header or footer.
use super::super::parts::region_type;
use super::{
    Code, Coerced, Commit, Edit, Kind, LeafKind, LimitKind, Node, Odt, Path, Props, Result,
    SemanticLimits, bound, child_path, coerce, finish, formatting, paragraph, refusal, required,
    spec, staging_error, story, text_of,
};
use crate::node::Value;
use litchi_odt::body::{
    REGION_FIELDS, RegionUpdate, TextField,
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

fn field_name(field: &TextField<'_>) -> Option<&'static str> {
    let i = REGION_FIELDS.iter().position(|n| *n == field.name())?;
    Some(spec::FIELD_NAMES[i])
}

/// The formatting that a header or footer can differ in.
static STORY_KEYS: [story::Key; 14] = [
    story::Key::Character(0),
    story::Key::Character(1),
    story::Key::Character(2),
    story::Key::Character(4),
    story::Key::Character(5),
    story::Key::Character(6),
    story::Key::Character(12),
    story::Key::Character(13),
    story::Key::Character(14),
    story::Key::Character(15),
    story::Key::Character(16),
    story::Key::Character(17),
    story::Key::Align,
    story::Key::Direction,
];

/// Whether a paragraph uses a named style, which a new region does not.
fn named(region: Region<'_>) -> bool {
    region.formatting_nodes().is_some_and(|mut nodes| {
        nodes.any(|node| {
            matches!(node.kind(), LeafKind::Paragraph | LeafKind::Heading)
                && node.common_style_name().is_some()
        })
    })
}

#[inline(never)]
pub(in crate::format::odt) fn value(
    region: Region<'_>,
    shared: &story::Shared<'_>,
    index: usize,
) -> Option<Value<'static>> {
    if index == 10 {
        return Some(Value::Token(field_name(&region.trailing_field()?)?));
    }
    let key = match index {
        3 => story::Key::Align,
        4 => story::Key::Direction,
        _ => story::Key::Character(SLOTS[index] - 12),
    };
    shared.value(key)
}

/// The styles that format the text of `region`.
#[inline(never)]
pub(in crate::format::odt) fn shared(region: Region<'_>) -> story::Shared<'_> {
    story::Shared::of(&mut region.formatting_nodes().into_iter().flatten())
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
    let styles = source.map(shared);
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
        // Word has values that OpenDocument cannot store: they read as valid
        // and fail when they are assigned.
        let mut refused = i == 3 && story::word_only(spec.name, v);
        let mut assign = || {
            let input = coerce(v, spec.ty, spec.name)?;
            refused = i == 8;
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
                    refused |= matches!(&v, Some(Coerced::Text(font)) if font.len() > 256);
                    if refused && i == 9 {
                        return Err(super::wrong(spec.name));
                    }
                    formatting::set(SLOTS[i], v, &mut update.character, &mut update.paragraph)?;
                },
                _ => return Err(super::wrong(spec.name)),
            }
            Ok(())
        };
        if let Err(error) = assign() {
            return Err(if refused {
                unsupported(name)
            } else {
                error.with_property_wire(name)
            });
        }
        if let Some(r) = source
            && let Some(styles) = &styles
            && i >= 3
            && same
        {
            same = match value(r, styles, i) {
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
        // A line feed separates paragraphs and U+000B breaks a line.
        if let Some(text) = &mut update.text
            && text.contains('\r')
        {
            *text = text.replace("\r\n", "\n").replace('\r', "\n");
        }
    }
    if let Some(r) = source {
        if let Some(key) = names[3..10].iter().flatten().next()
            && r.has_foreign_formatting()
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
                    | litchi_odf_common::Error::Refused(_) => super::text_error(e)
                        .caused_by_argument(Code::UnsupportedProperty)
                        .with_property_wire(name),
                    _ => staging_error(e).with_property_wire(name),
                })?;
            }
            return Ok(target);
        }
        if same
            && update.text.is_none()
            && r.formatting_nodes()
                .is_some_and(|mut nodes| !story::conflicts(&mut nodes, &update.character))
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
    pub(crate) fn dump_regions(
        &self,
        sections: &mut Vec<String>,
        add: &mut dyn FnMut(bool, Props<'static>),
    ) -> Result<bool> {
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
            if region.xml().contains(":section") {
                sections.extend(region.sections().into_iter().flatten().map(|n| {
                    n.attribute(litchi_odt::body::Attribute::Name)
                        .unwrap_or_default()
                        .into_owned()
                }));
            }
            let bit = 1 << region.kind() as u8;
            if region.master_index() != 0
                || !region.displayed()
                || seen & bit != 0
                || region.xml().len() > 1024 * 1024
            {
                omitted = true;
                continue;
            }
            let Ok(mut text) = region.paragraph_text() else {
                omitted = true;
                continue;
            };
            if text.len() > 1024 * 1024
                || litchi_odt::body::authored_size(
                    body,
                    &text,
                    &Default::default(),
                    &Default::default(),
                )
                // The tags of each paragraph with its style name.
                .saturating_add(text.split('\n').count().saturating_mul(64))
                    > super::coalesce::MAX_APPEND_AUTHORED
            {
                omitted = true;
                continue;
            }
            let mut props = Props::new();
            props.push(crate::Key::wire("type"), region_type(region.kind()));
            let mut trailing = None;
            if let Some(field) = region.trailing_field()
                && let Some(token) = field_name(&field)
                && let result = crate::batch::break_lines(&field.text())
                && text.ends_with(&result)
            {
                text.truncate(text.len() - result.len());
                props.push(crate::Key::wire("field"), token);
                trailing = Some(field);
            }
            let styles = shared(region);
            // The keys leave out the underline and the values of single scripts.
            omitted |= !region.has_plain_markup(trailing.as_ref())
                || named(region)
                || styles.loses(&mut STORY_KEYS.iter().copied())
                || [2, 13, 14].iter().any(|slot| {
                    !matches!(
                        styles.value(story::Key::Character(*slot)),
                        None | Some(Value::Bool(false))
                    )
                });
            props.push(crate::Key::wire("text"), text);
            for (i, spec) in spec::STORY_PROPS.iter().enumerate().take(10).skip(3) {
                if let Some(v) = value(region, &styles, i) {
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
