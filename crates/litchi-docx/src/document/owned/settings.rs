//! Document settings and East Asian paragraph defaults, edited in place.

use super::super::{Error, Refusal, Result};
use super::{Edit, stories::SETTINGS_ORDER};
use crate::part_scan::{self, Child, Tree, rewrite_children};
use crate::settings::{
    COMPATIBILITY_MODE_SETTING_NAME, COMPATIBILITY_SETTING_URI, DocumentSettings, ProtectionType,
};
use crate::styles::Defaults;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};

const STRICT_SETTINGS: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/settings";
const FLAGS: &[&str] = &[
    "embedTrueTypeFonts",
    "embedSystemFonts",
    "saveSubsetFonts",
    "mirrorMargins",
    "gutterAtTop",
    "bookFoldPrinting",
    "evenAndOddHeaders",
    "updateFields",
    "autoHyphenation",
    "trackRevisions",
    "displayBackgroundShape",
    "removePersonalInformation",
    "removeDateAndTime",
    "printFormsData",
];

const READ_ONLY: &[&str] = &["bookFoldRevPrinting", "doNotDisplayPageBoundaries"];

fn flag_names() -> impl Iterator<Item = &'static str> {
    FLAGS.iter().chain(READ_ONLY).copied()
}

/// One document preference. Flags only change Word's instructions for the document.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum Setting {
    /// A supported on/off element by XML local name, including paragraph defaults.
    Toggle(&'static str, bool),
    /// Character compression for East Asian text, as an ST_CharacterSpacing token.
    CharacterSpacing(&'static str),
    /// The Word compatibility mode.
    CompatibilityMode(i32),
    /// Default tab interval in twips, up to 32767.
    DefaultTabStop(u16),
}

impl Setting {
    /// Parse a Word compatibility mode for writing.
    ///
    /// # Errors
    /// Returns an invalid-value refusal for an unsupported mode.
    pub fn compatibility_mode(text: &str) -> crate::Result<Self> {
        checked_mode(text.trim().parse().ok()).map(Self::CompatibilityMode)
    }
}

// [MS-DOCX] 2.3.5 restricts authored values. Keep unknown stored values readable.
fn checked_mode(mode: Option<i32>) -> crate::Result<i32> {
    match mode {
        Some(value @ (11 | 12 | 14 | 15)) => Ok(value),
        _ => Err(crate::Error::refused(
            litchi_core::edit::RefusalKind::InvalidValue,
            "compatibility.mode",
            "compatibility mode must be 11, 12, 14 or 15",
        )),
    }
}

/// Direct settings in the related settings part, without applying defaults.
#[derive(Debug, Default)]
pub struct Preferences {
    flags: [Option<bool>; FLAGS.len() + READ_ONLY.len()],
    /// Character compression token.
    pub character_spacing: Option<String>,
    /// The value of the named compatibility setting.
    pub compatibility_mode: Option<String>,
    /// Number of sheets per booklet.
    pub book_fold_printing_sheets: Option<i64>,
    /// Editing restriction declared by documentProtection.
    pub protection: Option<ProtectionType>,
    /// Whether document protection is enforced by the package edit policy.
    pub protection_enforced: bool,
}

impl Preferences {
    /// The explicit value of an on/off setting, by XML local name.
    pub fn flag(&self, name: &str) -> Option<bool> {
        self.flags[flag_names().position(|key| key == name)?]
    }

    pub(crate) fn target(
        rels: &litchi_opc::Relationships,
    ) -> crate::Result<Option<litchi_opc::PackURI>> {
        rels.iter()
            .find(|r| !r.is_external() && matches!(r.reltype(), rt::SETTINGS | STRICT_SETTINGS))
            .map(litchi_opc::rel::Relationship::target_partname)
            .transpose()
            .map_err(crate::Error::from)
    }

    pub(crate) fn read(xml: &[u8]) -> crate::Result<Self> {
        let tree = scan(xml)?;
        let attr = |i, key: &[u8]| attribute(&tree, i, key).map(|(_, v)| v);
        let child = |name: &[u8]| tree.child(0, name);
        let val = |name: &[u8]| attr(child(name)?, b"val");
        let (protection, protection_enforced) = match child(b"documentProtection") {
            Some(i) => {
                DocumentSettings::protection_values(attr(i, b"edit"), attr(i, b"enforcement"))?
            },
            None => (None, false),
        };
        let mode = child(b"compat").and_then(|i| mode_entry(&tree, i));
        let mut flags = [None; FLAGS.len() + READ_ONLY.len()];
        for (flag, key) in flags.iter_mut().zip(flag_names()) {
            if let Some(i) = child(key.as_bytes()) {
                *flag = DocumentSettings::toggle(attr(i, b"val")).ok();
            }
        }
        Ok(Self {
            flags,
            character_spacing: val(b"characterSpacingControl").map(str::to_owned),
            compatibility_mode: mode.and_then(|i| attr(i, b"val")).map(str::to_owned),
            book_fold_printing_sheets: val(b"bookFoldPrintingSheets").and_then(|s| s.parse().ok()),
            protection,
            protection_enforced,
        })
    }
}

fn namespace<'a>(tree: &'a Tree, mut i: usize, prefix: &[u8]) -> Option<&'a [u8]> {
    loop {
        let e = &tree.elements[i];
        if let Some((_, ns)) = e
            .declarations
            .iter()
            .find(|(p, _)| p.as_deref().unwrap_or_default() == prefix)
        {
            return Some(ns);
        }
        i = e.parent?;
    }
}

fn word(tree: &Tree, i: usize, prefix: &[u8]) -> bool {
    matches!(
        namespace(tree, i, prefix),
        Some(crate::settings::TRANSITIONAL_WORD_NAMESPACE | crate::settings::STRICT_WORD_NAMESPACE)
    )
}

// Default namespaces apply to elements only. In particular neither a bare
// val nor an extension's val is the WordprocessingML attribute.
pub(crate) fn attribute<'a>(tree: &'a Tree, i: usize, key: &[u8]) -> Option<(&'a str, &'a str)> {
    tree.elements[i]
        .attributes
        .iter()
        .find_map(|(name, value)| {
            let qname = quick_xml::name::QName(name);
            if qname.local_name().as_ref() == key && word(tree, i, qname.prefix()?.into_inner()) {
                Some((std::str::from_utf8(name).ok()?, value.as_str()))
            } else {
                None
            }
        })
}

fn mode_entry(tree: &Tree, compat: usize) -> Option<usize> {
    crate::settings::compatibility_mode_entry(tree.children(compat).filter_map(|i| {
        let e = &tree.elements[i];
        if !e.is(b"compatSetting") {
            return None;
        }
        Some((attribute(tree, i, b"name")?.1, i))
    }))
}

pub(crate) fn scan(xml: &[u8]) -> crate::Result<Tree> {
    let mut tree = part_scan::scan_qualified(xml, 2, |_| true)?;
    for i in 0..tree.elements.len() {
        let e = &tree.elements[i];
        if !matches!(e.local.as_ref(), b"mathPr" | b"schemaLibrary") && !word(&tree, i, &e.prefix) {
            tree.elements[i].local = Box::default();
        }
    }
    if !tree.root()?.is(b"settings") {
        return Err(crate::Error::InvalidFormat(
            "unexpected Word settings root".into(),
        ));
    }
    Ok(tree)
}

impl Edit<crate::Package> {
    /// Stage document preferences, creating missing settings and styles parts.
    ///
    /// # Errors
    /// Returns an error for invalid names or values, malformed XML or package errors.
    pub fn set_preferences(&mut self, changes: &[Setting]) -> Result<&mut Self> {
        self.set_preferences_with_defaults(changes, None)
    }

    /// Stage preferences and optional document defaults in the same edit.
    /// East Asian paragraph flags override the supplied defaults. When
    /// omitted, the current styles part supplies the defaults.
    ///
    /// # Errors
    /// Returns an error for invalid preferences or an unreadable or unwritable part.
    pub fn set_preferences_with_defaults(
        &mut self,
        changes: &[Setting],
        mut defaults: Option<Defaults>,
    ) -> Result<&mut Self> {
        let mut flags = Vec::new();
        let mut mode = None;
        for &change in changes {
            match change {
                Setting::Toggle(key, on) if FLAGS.contains(&key) => {
                    flags.push((key, on.then(String::new)))
                },
                Setting::CompatibilityMode(value) => {
                    mode = Some(checked_mode(Some(value))?.to_string())
                },
                Setting::CharacterSpacing(
                    value @ ("compressPunctuation"
                    | "compressPunctuationAndJapaneseKana"
                    | "doNotCompress"),
                ) => flags.push(("characterSpacingControl", Some(value.to_owned()))),
                Setting::DefaultTabStop(value @ 0..=32767) => {
                    flags.push(("defaultTabStop", Some(value.to_string())))
                },
                // ECMA-376 §17.7.5.2 stores these in pPrDefault.
                Setting::Toggle(
                    key @ ("kinsoku" | "overflowPunct" | "autoSpaceDE" | "autoSpaceDN"),
                    on,
                ) => {
                    let defaults = match &mut defaults {
                        Some(defaults) => defaults,
                        None => defaults.insert(
                            self.style_catalog()?
                                .map(|catalog| catalog.document_defaults())
                                .transpose()?
                                .unwrap_or_default(),
                        ),
                    };
                    let paragraph = &mut defaults.paragraph;
                    let flag = match key {
                        "kinsoku" => &mut paragraph.kinsoku,
                        "overflowPunct" => &mut paragraph.overflow_punctuation,
                        "autoSpaceDE" => &mut paragraph.auto_space_east_asian_latin,
                        _ => &mut paragraph.auto_space_east_asian_numbers,
                    };
                    *flag = Some(on);
                },
                _ => {
                    return Err(Error::Refused {
                        position: 0,
                        reason: Refusal::InvalidPropertyValue,
                    });
                },
            }
        }
        if let Some(defaults) = defaults {
            self.set_document_defaults(&defaults)?;
        }
        if flags.is_empty() && mode.is_none() {
            return Ok(self);
        }
        let (rel, ns) = if self.is_strict()? {
            (STRICT_SETTINGS, super::stories::STRICT_WORD_NAMESPACE)
        } else {
            (rt::SETTINGS, super::stories::WORD_NAMESPACE)
        };
        let part = self.related_part(rel)?;
        let xml = match &part {
            Some((name, _)) => self
                .part_payload(name)?
                .ok_or_else(|| crate::Error::PartNotFound(name.clone()))?,
            None => std::sync::Arc::new(format!(r#"<w:settings xmlns:w="{ns}"/>"#).into_bytes()),
        };
        let updated = settings_xml(&xml, &flags, mode.as_deref())?;
        if *xml != updated {
            if let Some((name, _)) = part {
                self.replace_part(&name, updated)?;
            } else {
                self.stage_related_part(
                    rel,
                    ("", "settings", ".xml"),
                    true,
                    ct::WML_SETTINGS,
                    updated,
                )?;
            }
        }
        Ok(self)
    }
}

fn settings_xml(
    xml: &[u8],
    changes: &[(&'static str, Option<String>)],
    mode: Option<&str>,
) -> crate::Result<Vec<u8>> {
    let mut tree = scan(xml)?;
    let mut children = Vec::new();
    for &(local, ref value) in changes.iter().rev() {
        if children.iter().any(|e: &Child| e.local == local) {
            continue;
        }
        let bytes = leaf(xml, &tree, 0, local, value.as_deref())?;
        children.push(Child { local, bytes });
    }
    if let Some(mode) = mode {
        // CT_Compat ends with a repeatable compatSetting. Select by name,
        // preserving the other entries and all compatibility flags.
        let compat = tree.child(0, b"compat");
        if let Some(at) = compat {
            let selected = mode_entry(&tree, at);
            for (i, e) in tree.elements.iter_mut().enumerate() {
                if e.is(b"compatSetting") && Some(i) != selected {
                    e.local = Box::default();
                }
            }
        }
        let local = "compatSetting";
        let bytes = leaf(xml, &tree, compat.unwrap_or(0), local, Some(mode))?;
        let entry = Child { local, bytes };
        let compat = if let Some(at) = compat {
            let e = &tree.elements[at];
            let next = rewrite_children(xml, &tree, at, "compat", &[entry], &[local])?;
            next[e.start..next.len() - (xml.len() - e.end)].to_vec()
        } else {
            part_scan::wrap(
                &tree.elements[0].prefix,
                "compat",
                entry.bytes.as_deref().unwrap_or_default(),
            )
        };
        children.push(Child {
            local: "compat",
            bytes: Some(compat),
        });
    }
    rewrite_children(xml, &tree, 0, "settings", &children, SETTINGS_ORDER)
}

fn leaf(
    xml: &[u8],
    tree: &Tree,
    at: usize,
    local: &str,
    value: Option<&str>,
) -> crate::Result<Option<Vec<u8>>> {
    if let Some(i) = tree.child(at, local.as_bytes()) {
        let e = &tree.elements[i];
        let val_attr = attribute(tree, i, b"val");
        let old = &xml[e.start..e.tag_end];
        let val = value.unwrap_or("0");
        let old_val = val_attr.map(|(_, v)| v);
        let toggle = FLAGS.contains(&local);
        if old_val == Some(val)
            || (toggle && DocumentSettings::toggle(old_val).ok() == Some(val != "0"))
        {
            return Ok(Some(xml[e.start..e.end].to_vec()));
        }
        // A plain false flag is removed. Preserve any extension payload on
        // the element by expressing false explicitly in that case.
        if value.is_none()
            && e.attributes.len() == usize::from(val_attr.is_some())
            && e.tag_end == e.close
        {
            return Ok(None);
        }
        let key;
        let mut declaration = None;
        let name = if let Some((name, _)) = val_attr {
            name
        } else {
            let (prefix, declare) = part_scan::property_prefix(&e.prefix, &mut tree.bindings(i))?;
            declaration = declare;
            key = part_scan::qualified(&prefix, "val");
            &key
        };
        let mut tag =
            crate::picture_spans::with_attribute(old, name, if val.is_empty() { "1" } else { val })
                .ok_or_else(|| crate::Error::InvalidFormat("invalid settings tag".into()))?;
        if let Some(declaration) = declaration {
            let pos = 1 + e.local.len();
            tag.splice(pos..pos, declaration.bytes());
        }
        tag.extend_from_slice(&xml[e.tag_end..e.end]);
        return Ok(Some(tag));
    }
    let Some(value) = value else {
        return Ok(None);
    };
    let (prefix, declare) =
        part_scan::property_prefix(&tree.elements[at].prefix, &mut tree.bindings(at))?;
    let p = String::from_utf8_lossy(&prefix);
    let mut tag = format!("<{p}:{local}");
    if let Some(declaration) = declare {
        tag.push_str(&declaration);
    }
    if local == "compatSetting" {
        tag.push_str(&format!(
            r#" {p}:name="{COMPATIBILITY_MODE_SETTING_NAME}" {p}:uri="{COMPATIBILITY_SETTING_URI}""#
        ));
    }
    if !value.is_empty() {
        tag.push_str(&format!(r#" {p}:val="{value}""#));
    }
    tag.push_str("/>");
    Ok(Some(tag.into_bytes()))
}

// A settings edit that only removes the tracking switch is a review action.
// Verify the exact bytes even for replayed patches. Document protection still
// applies, and no content operations qualify.
impl super::super::Patch {
    pub(crate) fn disables_tracking(&self, opc: &litchi_opc::OpcPackage) -> crate::Result<bool> {
        let [super::super::Operation::ChangeGraph { change, forward }] = self.operations() else {
            return Ok(false);
        };
        let [part] = change.replaced.as_ref() else {
            return Ok(false);
        };
        if !change.relationships.is_empty()
            || !change.parts.is_empty()
            || !change.part_relationships.is_empty()
            || self.source().xml_bytes() != self.target().xml_bytes()
        {
            return Ok(false);
        }
        let main = opc.main_document_part()?;
        let Some(target) = Preferences::target(main.rels())? else {
            return Ok(false);
        };
        if target.as_str() != part.name {
            return Ok(false);
        }
        let (before, after) = if *forward {
            (&part.before, &part.after)
        } else {
            (&part.after, &part.before)
        };
        let source = opc.get_part(&target)?.blob();
        if before.as_slice() != source {
            return Ok(false);
        }
        let disabled = settings_xml(source, &[("trackRevisions", None)], None)?;
        Ok(disabled == **after)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    const W: &str = super::super::stories::WORD_NAMESPACE;

    #[test]
    fn scoped_settings_preserve_extensions_and_other_compatibility_flags() {
        let other = r#"<x:compatSetting x:name="other" x:uri="urn:other" x:val="1"/>"#;
        let extension = r#"<w14:docId w14:val="00005678"/><w15:other><w15:item /></w15:other>"#;
        let settings = format!(
            r#"<x:settings xmlns:x="{W}" xmlns:w14="urn:14" xmlns:w15="urn:15"><x:zoom x:percent="100"/><x:doNotDisplayPageBoundaries x:val="0"/><x:bookFoldRevPrinting/><x:bookFoldPrintingSheets x:val="6"/><x:compat>{other}<x:compatSetting x:name="compatibilityMode" x:uri="{COMPATIBILITY_SETTING_URI}" w14:val="99" x:val="14"/></x:compat><x:rsids/>{extension}</x:settings>"#
        );
        let package = crate::Builder::new().unwrap().build().unwrap();
        let mut edit = package.edit().unwrap();
        let (name, _) = edit.related_part(rt::SETTINGS).unwrap().unwrap();
        edit.replace_part(&name, settings.into_bytes()).unwrap();
        edit.set_preferences(&[
            Setting::Toggle("updateFields", true),
            Setting::CompatibilityMode(15),
            Setting::Toggle("printFormsData", true),
        ])
        .unwrap();
        let xml = edit.part_payload(&name).unwrap().unwrap();
        let p = Preferences::read(&xml).unwrap();
        assert_eq!(p.compatibility_mode.as_deref(), Some("15"));
        assert_eq!(p.flag("bookFoldRevPrinting"), Some(true));
        assert_eq!(p.flag("doNotDisplayPageBoundaries"), Some(false));
        assert_eq!(p.book_fold_printing_sheets, Some(6));
        let text = std::str::from_utf8(&xml).unwrap();
        assert!(text.contains(extension) && text.contains(other));
        assert!(text.contains(r#"w14:val="99" x:val="15""#));
        assert!(text.contains("<x:updateFields/><x:compat>"));
        assert!(text.contains("<x:printFormsData/><x:bookFoldRevPrinting/>"));
    }

    #[test]
    fn equivalent_toggle_spellings_preserve_the_entire_part() {
        let xml = format!(
            r#"<w:styles xmlns:w="{W}"><w:docDefaults><w:pPrDefault><w:pPr><w:kinsoku/><w:overflowPunct w:val="off"/><w:autoSpaceDE w:val="true"/><w:autoSpaceDN w:val="0"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>"#
        );
        let mut edit = crate::Package::new().unwrap().edit().unwrap();
        let (name, _) = edit.related_part(rt::STYLES).unwrap().unwrap();
        edit.replace_part(&name, xml.as_bytes().to_vec()).unwrap();
        edit.set_preferences(&[
            Setting::Toggle("kinsoku", true),
            Setting::Toggle("overflowPunct", false),
            Setting::Toggle("autoSpaceDE", true),
            Setting::Toggle("autoSpaceDN", false),
        ])
        .unwrap();
        assert_eq!(
            edit.part_payload(&name).unwrap().unwrap().as_slice(),
            xml.as_bytes()
        );
        let settings = format!(
            r#"<w:settings xmlns:w="{W}"><w:autoHyphenation w:val="false"/><w:updateFields w:val="on"/></w:settings>"#
        );
        let changes = [
            ("autoHyphenation", None),
            ("updateFields", Some(String::new())),
        ];
        assert_eq!(
            settings_xml(settings.as_bytes(), &changes, None).unwrap(),
            settings.as_bytes()
        );
    }

    #[test]
    fn default_namespace_requires_a_prefixed_word_attribute() {
        for (binding, prefix) in [("", "w"), (W, "w"), ("urn:foreign", "ww")] {
            let decl = if binding.is_empty() {
                String::new()
            } else {
                format!(r#" xmlns:w="{binding}""#)
            };
            let xml = format!(
                r#"<settings xmlns="{W}"{decl}><updateFields xmlns:x="urn:x" x:a="1" val="0"/><compat/></settings>"#
            );
            let mut edit = crate::Package::new().unwrap().edit().unwrap();
            let (part, _) = edit.related_part(rt::SETTINGS).unwrap().unwrap();
            assert_eq!(
                Preferences::read(xml.as_bytes())
                    .unwrap()
                    .flag("updateFields"),
                Some(true)
            );
            edit.replace_part(&part, xml.into_bytes()).unwrap();
            edit.set_preferences(&[
                Setting::Toggle("updateFields", false),
                Setting::CompatibilityMode(15),
            ])
            .unwrap();
            let xml = edit.part_payload(&part).unwrap().unwrap();
            let text = std::str::from_utf8(&xml).unwrap();
            assert!(text.contains(r#"x:a="1" val="0""#));
            assert!(text.contains(&format!(r#"{prefix}:val="0""#)), "{text}");
            let prefs = Preferences::read(&xml).unwrap();
            assert_eq!(prefs.flag("updateFields"), Some(false));
            assert_eq!(prefs.compatibility_mode.as_deref(), Some("15"));
            edit.commit().unwrap();
        }
    }

    #[test]
    fn unknown_stored_compatibility_modes_are_read_only() {
        let xml = format!(
            r#"<w:settings xmlns:w="{W}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="{COMPATIBILITY_SETTING_URI}" w:val="99"/></w:compat></w:settings>"#
        );
        assert_eq!(
            Preferences::read(xml.as_bytes())
                .unwrap()
                .compatibility_mode
                .as_deref(),
            Some("99")
        );
        let mut edit = crate::Package::new().unwrap().edit().unwrap();
        let err = edit
            .set_preferences(&[Setting::CompatibilityMode(99)])
            .err()
            .unwrap();
        assert!(err.to_string().contains("11, 12, 14 or 15"));
    }

    #[test]
    fn tracking_policy_and_projection_require_qualified_values() {
        for (attrs, active) in [
            (r#"val="false""#, true),
            (r#"x:val="false""#, false),
            (r#"val="false" x:val="true""#, true),
        ] {
            let xml = format!(
                r#"<settings xmlns="{W}" xmlns:x="{W}"><trackRevisions {attrs}/></settings>"#
            );
            let mut edit = crate::Package::new().unwrap().edit().unwrap();
            let (name, _) = edit.related_part(rt::SETTINGS).unwrap().unwrap();
            edit.replace_part(&name, xml.into_bytes()).unwrap();
            let package = edit.commit().unwrap().into_package();
            assert_eq!(
                package.preferences().unwrap().flag("trackRevisions"),
                Some(active)
            );
            assert_eq!(package.check_document_edit_policy().is_err(), active);
            let source = crate::source_backed::Package::from_reader(std::io::Cursor::new(
                package.to_bytes().unwrap(),
            ))
            .unwrap();
            assert_eq!(
                source.preferences().unwrap().flag("trackRevisions"),
                Some(active)
            );
            assert_eq!(source.check_document_edit_policy().is_err(), active);
        }
    }

    #[test]
    fn bare_protection_marker_matches_edit_admission() {
        let mut edit = crate::Package::new().unwrap().edit().unwrap();
        let (name, _) = edit.related_part(rt::SETTINGS).unwrap().unwrap();
        let xml = format!(r#"<w:settings xmlns:w="{W}"><w:documentProtection/></w:settings>"#);
        edit.replace_part(&name, xml.into_bytes()).unwrap();
        let package = edit.commit().unwrap().into_package();
        let prefs = package.preferences().unwrap();
        assert_eq!(prefs.protection, None);
        assert!(prefs.protection_enforced);
        assert!(package.check_document_edit_policy().is_err());
    }

    #[test]
    fn document_protection_is_read_even_when_not_enforced() {
        for (attr, enforced) in [
            ("", true),
            ("w:enforcement='0'", false),
            ("w:enforcement='1'", true),
        ] {
            let xml = format!(
                r#"<w:settings xmlns:w="{W}"><w:documentProtection w:edit="comments" {attr}/></w:settings>"#
            );
            let p = Preferences::read(xml.as_bytes()).unwrap();
            assert_eq!(p.protection, Some(ProtectionType::Comments));
            assert_eq!(p.protection_enforced, enforced);
        }
    }
}
