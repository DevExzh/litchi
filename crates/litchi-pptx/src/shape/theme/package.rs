//! OPC graph operations for `PresentationML` themes.

use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::part::BlobPart;
use litchi_opc::{OpcPackage, PackURI, Relationship, Relationships};

use crate::package::signature::{refuse_signed_change, settle_unsigned_change};
use crate::{Error, Result};

use litchi_drawingml::theme::{FontSet, Override, Palette, Theme, codec};

const STRICT_THEME_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/theme";
const STRICT_OVERRIDE_REL: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/themeOverride";

/// Identity of a theme part added to a `PresentationML` package.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Authored {
    /// Package URI of the authored theme part.
    pub part_name: String,
}

/// Add a validated theme part at the next free `/ppt/theme/themeN.xml` URI.
///
/// A change to a signed package is refused with
/// [`OpcError::SignedSourceRequiresExplicitPolicy`](litchi_opc::OpcError::SignedSourceRequiresExplicitPolicy)
/// before anything is mutated: remove the signature explicitly
/// first, with [`Package::unsign`](crate::Package::unsign) or, on a raw
/// package, [`OpcPackage::unsign`](litchi_opc::OpcPackage::unsign). An exact
/// no-op keeps the signature.
///
/// # Errors
///
/// Returns an error if the operation fails.
pub(crate) fn add(
    package: &mut OpcPackage,
    name: &str,
    colors: &Palette,
    fonts: &FontSet,
) -> Result<Authored> {
    let uri = next_part_uri(package, "/ppt/theme/theme", ".xml")?;
    let xml = codec::encode_part(name, colors, fonts, codec::Limits::DEFAULT)?;
    refuse_signed_change(package)?;
    package.add_part(Box::new(BlobPart::new(
        uri.clone(),
        ct::OFC_THEME.to_owned(),
        xml,
    )));
    settle_unsigned_change(package)?;
    validate(package)?;
    Ok(Authored {
        part_name: uri.to_string(),
    })
}

/// Attach one theme part to a slide master, replacing any previous theme link.
///
/// A change to a signed package is refused with
/// [`OpcError::SignedSourceRequiresExplicitPolicy`](litchi_opc::OpcError::SignedSourceRequiresExplicitPolicy)
/// before anything is mutated: remove the signature explicitly
/// first, with [`Package::unsign`](crate::Package::unsign) or, on a raw
/// package, [`OpcPackage::unsign`](litchi_opc::OpcPackage::unsign). An exact
/// no-op keeps the signature.
///
/// # Errors
///
/// Returns an error if the operation fails.
pub(crate) fn attach(
    package: &mut OpcPackage,
    master_name: &str,
    theme_name: &str,
) -> Result<String> {
    let master_uri = uri(master_name, "theme master")?;
    let theme_uri = uri(theme_name, "theme part")?;
    require_type(package, &master_uri, ct::PML_SLIDE_MASTER)?;
    require_type(package, &theme_uri, ct::OFC_THEME)?;
    let target = theme_uri.relative_ref(master_uri.base_uri());
    refuse_signed_change(package)?;
    let master = package.get_part_mut(&master_uri)?;
    let old: Vec<String> = master
        .rels()
        .iter()
        .filter(|r| is_theme_rel(r.reltype()))
        .map(|r| r.r_id().to_owned())
        .collect();
    for id in old {
        master.rels_mut().remove(&id);
    }
    let relationship_id = master.relate_to(&target, rt::THEME);
    settle_unsigned_change(package)?;
    validate(package)?;
    Ok(relationship_id)
}

/// Read one theme part by URI.
///
/// # Errors
///
/// Returns an error if the input cannot be read or is malformed.
pub fn load(package: &OpcPackage, theme_name: &str) -> Result<Theme> {
    let uri = uri(theme_name, "theme part")?;
    require_type(package, &uri, ct::OFC_THEME)?;
    Ok(codec::read(
        package.get_part(&uri)?.blob(),
        codec::Limits::DEFAULT,
    )?)
}

pub(crate) fn load_for_edit(package: &OpcPackage, theme_name: &str) -> Result<Theme> {
    let uri = uri(theme_name, "theme part")?;
    require_type(package, &uri, ct::OFC_THEME)?;
    let xml = package.get_part(&uri)?.blob();
    let result = codec::read_for_edit(xml, codec::Limits::DEFAULT);
    if matches!(result, Err(litchi_drawingml::Error::Invalid(_))) {
        // A competing owner prevents the typed theme from being built.
        // Classify that conflict before returning a scalar decoding error.
        crate::opened::property_guard::theme_owners(xml)?;
    }
    Ok(result?)
}

/// Read the permissive summary view used by producer-facing theme inspection.
///
/// # Errors
///
/// Returns an error if the input cannot be read or is malformed.
pub fn load_summary(package: &OpcPackage, theme_name: &str) -> Result<super::part::Summary> {
    let uri = uri(theme_name, "theme part")?;
    require_type(package, &uri, ct::OFC_THEME)?;
    super::part::Part::from_part(package.get_part(&uri)?)?.read()
}

/// Replace only the color palette of an existing theme part.
///
/// A change to a signed package is refused with
/// [`OpcError::SignedSourceRequiresExplicitPolicy`](litchi_opc::OpcError::SignedSourceRequiresExplicitPolicy)
/// before anything is mutated: remove the signature explicitly
/// first, with [`Package::unsign`](crate::Package::unsign) or, on a raw
/// package, [`OpcPackage::unsign`](litchi_opc::OpcPackage::unsign). An exact
/// no-op keeps the signature.
///
/// # Errors
///
/// Returns an error if the operation fails.
pub(crate) fn put_colors(
    package: &mut OpcPackage,
    theme_name: &str,
    colors: &Palette,
) -> Result<()> {
    let uri = uri(theme_name, "theme part")?;
    require_type(package, &uri, ct::OFC_THEME)?;
    let original = package.get_part(&uri)?.blob().to_vec();
    let fragment = codec::encode_palette_fragment(colors, codec::Limits::DEFAULT)?;
    crate::opened::property_guard::theme(&original, b"clrScheme", &fragment)?;
    let patched =
        codec::replace_scheme(&original, b"clrScheme", &fragment, codec::Limits::DEFAULT)?;
    if codec::read_for_edit(&patched, codec::Limits::DEFAULT)?.colors != *colors {
        return Err(invalid("color palette did not survive theme read-back"));
    }
    // A palette that patches to the stored bytes publishes nothing, so an
    // exact no-op keeps a signed package byte for byte.
    if patched == original {
        return validate_graph(package, true);
    }
    refuse_signed_change(package)?;
    package.get_part_mut(&uri)?.set_blob(patched);
    settle_unsigned_change(package)?;
    validate_graph(package, true)
}

/// Replace only the font set of an existing theme part.
///
/// A change to a signed package is refused with
/// [`OpcError::SignedSourceRequiresExplicitPolicy`](litchi_opc::OpcError::SignedSourceRequiresExplicitPolicy)
/// before anything is mutated: remove the signature explicitly
/// first, with [`Package::unsign`](crate::Package::unsign) or, on a raw
/// package, [`OpcPackage::unsign`](litchi_opc::OpcPackage::unsign). An exact
/// no-op keeps the signature.
///
/// # Errors
///
/// Returns an error if the operation fails.
pub(crate) fn put_fonts(package: &mut OpcPackage, theme_name: &str, fonts: &FontSet) -> Result<()> {
    let uri = uri(theme_name, "theme part")?;
    require_type(package, &uri, ct::OFC_THEME)?;
    let original = package.get_part(&uri)?.blob().to_vec();
    let fragment = codec::encode_fonts_fragment(fonts, codec::Limits::DEFAULT)?;
    crate::opened::property_guard::theme(&original, b"fontScheme", &fragment)?;
    let patched =
        codec::replace_scheme(&original, b"fontScheme", &fragment, codec::Limits::DEFAULT)?;
    if codec::read_for_edit(&patched, codec::Limits::DEFAULT)?.fonts != *fonts {
        return Err(invalid("font set did not survive theme read-back"));
    }
    // A font set that patches to the stored bytes publishes nothing, so an
    // exact no-op keeps a signed package byte for byte.
    if patched == original {
        return validate_graph(package, true);
    }
    refuse_signed_change(package)?;
    package.get_part_mut(&uri)?.set_blob(patched);
    settle_unsigned_change(package)?;
    validate_graph(package, true)
}

/// Create or replace a slide/layout theme override.
///
/// A change to a signed package is refused with
/// [`OpcError::SignedSourceRequiresExplicitPolicy`](litchi_opc::OpcError::SignedSourceRequiresExplicitPolicy)
/// before anything is mutated: remove the signature explicitly
/// first, with [`Package::unsign`](crate::Package::unsign) or, on a raw
/// package, [`OpcPackage::unsign`](litchi_opc::OpcPackage::unsign). An exact
/// no-op keeps the signature.
///
/// # Errors
///
/// Returns an error if the operation fails.
pub(crate) fn put_override(
    package: &mut OpcPackage,
    parent_name: &str,
    value: &Override,
) -> Result<String> {
    let parent_uri = uri(parent_name, "theme override parent")?;
    let parent = package.get_part(&parent_uri)?;
    if !matches!(parent.content_type(), ct::PML_SLIDE | ct::PML_SLIDE_LAYOUT) {
        return Err(invalid("theme overrides attach only to slides and layouts"));
    }
    let xml = codec::encode_override(value, codec::Limits::DEFAULT)?;
    let existing = first_internal(parent.rels(), is_override_rel);
    if let Some(relationship) = existing {
        let target = relationship.target_partname()?;
        require_type(package, &target, ct::OFC_THEME_OVERRIDE)?;
        // An override that encodes to the stored bytes publishes nothing, so
        // an exact no-op keeps a signed package byte for byte.
        if package.get_part(&target)?.blob() == xml.as_slice() {
            if codec::read_override(&xml, codec::Limits::DEFAULT)? != *value {
                return Err(invalid("theme override did not survive read-back"));
            }
            return Ok(target.to_string());
        }
        refuse_signed_change(package)?;
        package.get_part_mut(&target)?.set_blob(xml);
        if codec::read_override(package.get_part(&target)?.blob(), codec::Limits::DEFAULT)?
            != *value
        {
            return Err(invalid("theme override did not survive read-back"));
        }
        settle_unsigned_change(package)?;
        return Ok(target.to_string());
    }
    let target = next_part_uri(package, "/ppt/theme/themeOverride", ".xml")?;
    refuse_signed_change(package)?;
    package.add_part(Box::new(BlobPart::new(
        target.clone(),
        ct::OFC_THEME_OVERRIDE.to_owned(),
        xml,
    )));
    let reference = target.relative_ref(parent_uri.base_uri());
    package
        .get_part_mut(&parent_uri)?
        .relate_to(&reference, rt::THEME_OVERRIDE);
    if codec::read_override(package.get_part(&target)?.blob(), codec::Limits::DEFAULT)? != *value {
        return Err(invalid("theme override did not survive read-back"));
    }
    settle_unsigned_change(package)?;
    Ok(target.to_string())
}

/// Read an optional override attached to a slide or layout.
///
/// # Errors
///
/// Returns an error if the input cannot be read or is malformed.
pub fn load_override(package: &OpcPackage, parent_name: &str) -> Result<Option<Override>> {
    let parent_uri = uri(parent_name, "theme override parent")?;
    let parent = package.get_part(&parent_uri)?;
    let Some(relationship) = first_internal(parent.rels(), is_override_rel) else {
        return Ok(None);
    };
    let target = relationship.target_partname()?;
    require_type(package, &target, ct::OFC_THEME_OVERRIDE)?;
    Ok(Some(codec::read_override(
        package.get_part(&target)?.blob(),
        codec::Limits::DEFAULT,
    )?))
}

/// Remove an override and delete its part when no other parent references it.
///
/// A change to a signed package is refused with
/// [`OpcError::SignedSourceRequiresExplicitPolicy`](litchi_opc::OpcError::SignedSourceRequiresExplicitPolicy)
/// before anything is mutated: remove the signature explicitly
/// first, with [`Package::unsign`](crate::Package::unsign) or, on a raw
/// package, [`OpcPackage::unsign`](litchi_opc::OpcPackage::unsign). An exact
/// no-op keeps the signature.
///
/// # Errors
///
/// Returns an error if the operation fails.
pub(crate) fn remove_override(package: &mut OpcPackage, parent_name: &str) -> Result<bool> {
    let parent_uri = uri(parent_name, "theme override parent")?;
    let parent = package.get_part(&parent_uri)?;
    let Some(relationship) = first_internal(parent.rels(), is_override_rel) else {
        return Ok(false);
    };
    let target = relationship.target_partname()?;
    let id = relationship.r_id().to_owned();
    refuse_signed_change(package)?;
    package.get_part_mut(&parent_uri)?.rels_mut().remove(&id);
    if !package.inbound(&target).any() {
        package.remove_part(&target);
    }
    settle_unsigned_change(package)?;
    Ok(true)
}

/// Validate theme relationships, theme parts, and slide/layout overrides.
///
/// # Errors
///
/// Returns an error if the input cannot be read or is malformed.
pub fn validate(package: &OpcPackage) -> Result<()> {
    validate_graph(package, false)
}

fn validate_graph(package: &OpcPackage, editing: bool) -> Result<()> {
    for part in package.iter_parts() {
        if part.content_type() == ct::PML_SLIDE_MASTER {
            let mut themes = part
                .rels()
                .iter()
                .filter(|r| is_theme_rel(r.reltype()) && !r.is_external());
            let Some(theme) = themes.next() else {
                return Err(invalid(format!(
                    "slide master '{}' has no theme relationship",
                    part.partname()
                )));
            };
            if themes.next().is_some() {
                return Err(invalid(format!(
                    "slide master '{}' has multiple theme relationships",
                    part.partname()
                )));
            }
            let target = theme.target_partname()?;
            require_type(package, &target, ct::OFC_THEME)?;
            let read = if editing {
                codec::read_for_edit
            } else {
                codec::read
            };
            let _ = read(package.get_part(&target)?.blob(), codec::Limits::DEFAULT)?;
        }
        if matches!(part.content_type(), ct::PML_SLIDE | ct::PML_SLIDE_LAYOUT) {
            for relationship in part.rels().iter().filter(|r| is_override_rel(r.reltype())) {
                if relationship.is_external() {
                    return Err(invalid("theme override relationships must be internal"));
                }
                let target = relationship.target_partname()?;
                require_type(package, &target, ct::OFC_THEME_OVERRIDE)?;
                let xml = package.get_part(&target)?.blob();
                if editing {
                    codec::validate_retained_override(xml, codec::Limits::DEFAULT)?;
                } else {
                    codec::read_override(xml, codec::Limits::DEFAULT)?;
                }
            }
        }
    }
    Ok(())
}

/// The theme part a presentation's colors and fonts come from: the
/// presentation's own theme, else the first slide master's. Among multiple
/// presentation links prefer the first master's theme, then file order.
///
/// # Errors
///
/// Returns an error for a malformed presentation part, master list or
/// relationship target.
pub fn presentation_theme(package: &OpcPackage) -> Result<Option<PackURI>> {
    let main = package.main_document_part()?;
    presentation_target(main.rels(), &|| first_master_theme(package))
}

pub(crate) fn first_master_theme(package: &OpcPackage) -> Result<Option<PackURI>> {
    resolve_master_theme(package.main_document_part()?, &|uri| {
        let master = package
            .part_metadata(uri)
            .ok_or_else(|| Error::Relationship("missing first slide master".into()))?;
        Ok((master.content_type(), master.rels()))
    })
}

/// Resolve only the first listed master. The relationship catalog suffices
/// for both owners, even when a later master cannot be loaded.
pub(crate) fn resolve_master_theme<'a>(
    root: &dyn litchi_opc::Part,
    lookup: &dyn Fn(&PackURI) -> Result<(&'a str, &'a Relationships)>,
) -> Result<Option<PackURI>> {
    let presentation = crate::parts::PresentationPart::from_part(root)?;
    let Some(first) = presentation.font_master_references()?.into_iter().next() else {
        return Ok(None);
    };
    let relationship = root
        .rels()
        .get(&first)
        .filter(|rel| {
            !rel.is_external()
                && matches!(
                    rel.reltype(),
                    rt::SLIDE_MASTER
                        | "http://purl.oclc.org/ooxml/officeDocument/relationships/slideMaster"
                )
        })
        .ok_or_else(|| {
            Error::Relationship(format!(
                "missing or invalid first slide-master relationship '{first}'"
            ))
        })?;
    let (kind, rels) = lookup(&relationship.target_partname()?)?;
    if kind != ct::PML_SLIDE_MASTER {
        return Err(Error::Relationship("invalid first slide master".into()));
    }
    theme_target(rels)
}

/// What the caller already knows about this presentation's theme.
#[derive(Clone, Copy, Debug)]
#[non_exhaustive]
pub enum ThemeRead<'a> {
    /// No read attempted. Resolve the first master's theme normally.
    Unread,
    /// The theme was absent or its optional read failed.
    Unavailable,
    /// The parsed theme of the same presentation.
    Parsed(&'a Theme),
}

impl<'a> From<Option<&'a Theme>> for ThemeRead<'a> {
    fn from(cached: Option<&'a Theme>) -> Self {
        cached.map_or(Self::Unread, Self::Parsed)
    }
}

pub(crate) fn master_font(
    root: &dyn litchi_opc::Part,
    master_theme: &PackURI,
    cached: ThemeRead<'_>,
    load: impl FnOnce() -> Result<Theme>,
) -> Result<Option<String>> {
    // Without a direct relationship, theme() already selected the first
    // master. A distinct master remains readable even if that lookup failed.
    if !matches!(cached, ThemeRead::Unread)
        && let Ok(target) = presentation_target(root.rels(), &|| Ok(Some(master_theme.clone())))
        && target.is_none_or(|uri| uri.is_equivalent_to(master_theme))
    {
        return Ok(match cached {
            ThemeRead::Parsed(theme) => Some(theme.fonts.minor().latin.clone()),
            _ => None,
        });
    }
    Ok(Some(load()?.fonts.minor().latin.clone()))
}

fn first_internal(rels: &Relationships, matches: fn(&str) -> bool) -> Option<&Relationship> {
    rels.iter()
        .filter(|r| !r.is_external() && matches(r.reltype()))
        .min_by_key(|r| r.source_order_key())
}

pub(crate) fn theme_target(rels: &Relationships) -> Result<Option<PackURI>> {
    first_internal(rels, is_theme_rel)
        .map(Relationship::target_partname)
        .transpose()
        .map_err(Into::into)
}

fn presentation_themes(rels: &Relationships) -> impl Iterator<Item = &Relationship> {
    rels.iter()
        .filter(|rel| !rel.is_external() && is_theme_rel(rel.reltype()))
}

fn has_theme(rels: &Relationships, master: &PackURI) -> bool {
    presentation_themes(rels).any(|rel| {
        rel.target_partname()
            .is_ok_and(|target| target.is_equivalent_to(master))
    })
}

pub(crate) fn order_selects_theme(rels: &Relationships, first: Option<&Relationships>) -> bool {
    presentation_themes(rels).nth(1).is_some()
        && !first
            .and_then(|links| theme_target(links).ok().flatten())
            .is_some_and(|master| has_theme(rels, &master))
}

/// Resolve the first master only if the presentation has no direct theme
/// or competing links. A broken reference cannot safely break a tie.
pub(crate) fn presentation_target(
    rels: &Relationships,
    first_master: &dyn Fn() -> Result<Option<PackURI>>,
) -> Result<Option<PackURI>> {
    let mut themes = presentation_themes(rels);
    let Some(first) = themes.next() else {
        return first_master();
    };
    if themes.next().is_none() {
        return Ok(Some(first.target_partname()?));
    }
    if let Some(master) = first_master()?
        && has_theme(rels, &master)
    {
        return Ok(Some(master));
    }
    theme_target(rels)
}

/// Allocate the first free numbered part name, ignoring ASCII case
/// as required by ECMA-376 Part 2 §9.1.1.1.2.
///
/// # Errors
///
/// Returns an error if the operation fails.
pub fn next_part_uri(package: &OpcPackage, prefix: &str, suffix: &str) -> Result<PackURI> {
    let mut index = 1u32;
    loop {
        let candidate = PackURI::new(format!("{prefix}{index}{suffix}")).map_err(Error::Uri)?;
        if package.part_metadata(&candidate).is_none() {
            return Ok(candidate);
        }
        index = index
            .checked_add(1)
            .ok_or_else(|| invalid("theme part index overflow"))?;
    }
}

fn require_type(package: &OpcPackage, uri: &PackURI, expected: &str) -> Result<()> {
    let part = package.get_part(uri)?;
    if part.content_type() != expected {
        return Err(Error::ContentType {
            expected: expected.to_owned(),
            actual: part.content_type().to_owned(),
        });
    }
    Ok(())
}

fn uri(value: &str, label: &str) -> Result<PackURI> {
    let _ = label;
    PackURI::new(value).map_err(Error::Uri)
}
fn is_theme_rel(value: &str) -> bool {
    matches!(value, rt::THEME | STRICT_THEME_REL)
}
fn is_override_rel(value: &str) -> bool {
    matches!(value, rt::THEME_OVERRIDE | STRICT_OVERRIDE_REL)
}
fn invalid(message: impl Into<String>) -> Error {
    Error::Invalid(message.into())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::shape::theme::{Color, Face, FontSet, Palette, Slot};

    fn palette() -> Palette {
        Slot::ALL
            .into_iter()
            .fold(Palette::new("Office"), |palette, slot| {
                palette.with(slot, Color::rgb("4F81BD").unwrap())
            })
    }

    #[test]
    fn theme_overrides_follow_the_same_order_on_read_edit_and_removal() {
        for ty in [ct::PML_SLIDE, ct::PML_SLIDE_LAYOUT, ct::PML_SLIDE_MASTER] {
            for _ in 0..24 {
                let mut package = OpcPackage::new();
                let parent = PackURI::new("/ppt/parent.xml").unwrap();
                package.add_part(Box::new(BlobPart::new(
                    parent.clone(),
                    ty.to_owned(),
                    Vec::new(),
                )));
                let first = Override::new().colors(palette());
                let other = Override::new()
                    .colors(palette().with(Slot::Accent1, Color::rgb("112233").unwrap()));
                for (id, value) in [("z", &other), ("a", &first)] {
                    let target = format!("theme/{id}.xml");
                    let part = PackURI::new(format!("/ppt/{target}")).unwrap();
                    let bytes = codec::encode_override(value, codec::Limits::DEFAULT).unwrap();
                    package.add_part(Box::new(BlobPart::new(
                        part,
                        ct::OFC_THEME_OVERRIDE.into(),
                        bytes,
                    )));
                    package
                        .get_part_mut(&parent)
                        .unwrap()
                        .rels_mut()
                        .add_relationship(rt::THEME_OVERRIDE.into(), target, id.into(), false);
                }
                assert_eq!(
                    load_override(&package, parent.as_str()).unwrap(),
                    Some(first)
                );
                if ty != ct::PML_SLIDE_MASTER {
                    assert_eq!(
                        put_override(&mut package, parent.as_str(), &other).unwrap(),
                        "/ppt/theme/a.xml"
                    );
                }
                remove_override(&mut package, parent.as_str()).unwrap();
                assert!(package.get_part(&parent).unwrap().rels().get("z").is_some());
            }
        }
    }

    #[test]
    fn unavailable_shared_theme_is_not_loaded_again() {
        let package = crate::Package::new().unwrap();
        let opc = package.opc().unwrap();
        let root = opc.main_document_part().unwrap();
        let target = first_master_theme(opc).unwrap().unwrap();
        let font = master_font(root, &target, ThemeRead::Unavailable, || {
            panic!("shared theme was already read")
        })
        .unwrap();
        assert_eq!(font, None);
        assert!(package.default_font(None).unwrap().is_some());
    }

    #[test]
    fn add_and_load_theme_uses_direct_opc_graph() {
        let mut package = OpcPackage::new();
        let theme = add(
            &mut package,
            "Office",
            &palette(),
            &FontSet::new("Office", Face::new("Aptos"), Face::new("Aptos")),
        )
        .unwrap();
        assert_eq!(load(&package, &theme.part_name).unwrap().name, "Office");
    }
}
