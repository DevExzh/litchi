//! Table looks refer to shared styles, which in turn can inherit cell
//! properties, fonts and colours. Keep those definitions together with
//! the tables so that Word can still evaluate the conditional formatting.
use super::{Arc, Docx, OpcPackage, Result, Stories, admission::error, part, rt};
use crate::format::docx::{nav, parts};
use litchi_docx::styles::{Type, catalog::Catalog};

// Compare the reader's projection on both sides. The markup compatibility
// pass may have expanded empty tags from the stored template.
fn template_section(xml: &[u8]) -> Result<bool> {
    static BLANK: std::sync::OnceLock<Vec<u8>> = std::sync::OnceLock::new();
    if let Some(blank) = BLANK.get() {
        return Ok(xml == blank);
    }
    let blank = litchi_docx::Package::new()?.document()?.body_blocks()?;
    let Some(section) = blank.nth(
        litchi_docx::BlockKind::SectionProperties,
        litchi_core::Position::new(0),
    ) else {
        return Ok(false);
    };
    Ok(xml == BLANK.get_or_init(|| section.xml_bytes().to_vec()))
}

impl Docx {
    pub(crate) fn dump_layout(&self) -> Result<bool> {
        use litchi_docx::BlockKind::{SectionProperties, Table};
        use memchr::memmem::find;
        let body = nav::load_body(self)?;
        let section = body.nth(SectionProperties, litchi_core::Position::new(0));
        // A section with references already travels with its headers.
        if let Some(section) = &section {
            let xml = section.xml_bytes();
            if (find(xml, b"pgSz").is_some() || find(xml, b"pgMar").is_some())
                && find(xml, b"Reference").is_none()
                && !template_section(xml)?
            {
                return Ok(true);
            }
        }
        if body.count(Table) != 0
            && parts::source_or(self, |p| p.preferences(), |p| p.preferences())
                .ok()
                .is_none_or(|p| p.compatibility_mode.is_some_and(|mode| mode != "14"))
        {
            return Ok(true);
        }
        let Some(styles) = parts::styles(self)? else {
            return Ok(false);
        };
        if body.count(Table) != 0 {
            let mut tables = styles
                .entries()
                .iter()
                .filter(|s| s.kind() == Some(Type::Table))
                .peekable();
            if tables.peek().is_some()
                && (tables.any(|s| s.is_default())
                    || body
                        .iter()
                        .any(|b| b.kind() == Table && find(b.xml_bytes(), b"tblStyle").is_some()))
            {
                return Ok(true);
            }
        }
        // A language setting already has a compact command of its own.
        if section.is_some() && find(styles.xml(), b"docDefaults").is_some() {
            let blank = litchi_docx::builder::generate_styles_xml(&[])?;
            if !styles
                .xml()
                .starts_with(blank.trim_end_matches("</w:styles>").as_bytes())
            {
                let Ok(mut source) = styles.document_defaults() else {
                    // Leave unsupported values to the checked XML import.
                    return Ok(true);
                };
                source.run.language = None;
                let template = Catalog::from_xml(Arc::new(blank.into_bytes()))?;
                return Ok(source != template.document_defaults()?);
            }
        }
        Ok(false)
    }

    pub(crate) fn imported_style_ids(&self, known: &mut Vec<String>) -> Result<()> {
        if let Some(styles) = parts::styles(self)? {
            known.extend(styles.entries().iter().map(|s| s.id().to_owned()));
        }
        Ok(())
    }
}

impl Stories {
    pub(super) fn preferences(
        &mut self,
        doc: &Docx,
        losses: &mut super::Losses,
        selection: super::Selection,
    ) -> Result<()> {
        use crate::Key;
        if self.headers || selection.styled() {
            let prefs = match parts::source_or(doc, |p| p.preferences(), |p| p.preferences()) {
                Ok(prefs) => prefs,
                Err(e) if self.headers || e.code() == crate::Code::IoError => return Err(e),
                Err(_) => {
                    losses.mode = true;
                    return Ok(());
                },
            };
            let even = self.headers && prefs.flag("evenAndOddHeaders") == Some(true);
            // Word uses the mode to position table borders and balance
            // columns, even with identical style and section markup.
            // Removing the settings part already restores Word's implicit
            // mode. With a settings part, override the template's mode 14.
            let mode = prefs.compatibility_mode.unwrap_or_else(|| "12".into());
            if selection.styled() && self.props.get(Key::wire("settings")).is_none() && mode != "14"
            {
                if litchi_docx::document::Setting::compatibility_mode(&mode).is_ok() {
                    // These are template defaults. Sending an unconditional
                    // set before the import would override a customized target.
                    let value = if even { format!("{mode},even") } else { mode };
                    return self.push("settings".into(), value);
                } else {
                    losses.mode = true;
                }
            }
            if even {
                self.settings.push(Key::wire("evenAndOddHeaders"), true);
            }
        }
        Ok(())
    }
}

/// Replace only untouched template parts. An existing document or a
/// previous batch item can supply its own styles, theme and settings.
pub(super) fn install(
    destination: Option<(&mut OpcPackage, &litchi_docx::Package)>,
    key: &str,
    xml: Option<&str>,
    warnings: &mut Vec<crate::Error>,
    append: bool,
) -> Result<usize> {
    let mut merged_bytes = 0;
    let mut data = xml.map(|s| Arc::new(s.as_bytes().to_vec()));
    let mut styles = None;
    let (name, relation) = match key {
        "styles" => {
            if let Some(data) = &data {
                styles = Some(
                    Catalog::from_xml(Arc::clone(data))
                        .map_err(|_| error(key, "invalid DOCX style definitions"))?,
                );
            }
            ("styles.xml", rt::STYLES)
        },
        "theme" => {
            use litchi_drawingml::theme::codec;
            if let Some(data) = &data {
                codec::read_with_format_scheme(data, codec::Limits::DEFAULT)
                    .map_err(|_| error(key, "invalid DOCX theme"))?;
            }
            ("theme/theme1.xml", rt::THEME)
        },
        _ => {
            if let Some(value) = xml {
                use litchi_docx::document::Setting;
                let mode = value.strip_suffix(",even").unwrap_or(value);
                let mode_setting = Setting::compatibility_mode(mode)
                    .map_err(|_| error(key, "invalid Word compatibility mode"))?;
                let Some((_, fresh)) = destination.as_ref().filter(|_| !append) else {
                    return Ok(0);
                };
                let mut edit = fresh.edit()?;
                let preferences = [mode_setting, Setting::Toggle("evenAndOddHeaders", true)];
                edit.set_preferences(&preferences[..1 + usize::from(mode != value)])?;
                data = Some(
                    edit.part_payload("/word/settings.xml")?
                        .ok_or_else(super::invalid)?,
                );
            }
            ("settings.xml", rt::SETTINGS)
        },
    };
    let Some((opc, fresh)) = destination else {
        return Ok(0);
    };
    let original = fresh.opc_package().get_part(&part(name)?)?;
    let changed = || {
        error(
            key,
            "cannot resolve the destination template part for replay",
        )
    };
    let main = opc.main_document_part()?;
    if !main.rels().iter().any(|r| r.reltype() == relation) {
        if let Some(data) = data {
            let owner = main.partname().clone();
            let target = part(name)?;
            if opc.contains_part(&target) {
                return Err(changed());
            }
            merged_bytes = data.len();
            opc.try_add_owned_xml_part_bytes(target, original.content_type().to_owned(), data)?;
            opc.get_part_mut(&owner)?.relate_to(name, relation);
        }
        return Ok(merged_bytes);
    }
    let rel = main
        .rels()
        .part_with_reltype(relation)
        .map_err(|_| changed())?;
    let target = rel.target_partname().map_err(|_| changed())?;
    let current = opc.get_part(&target)?;
    if append
        || target != *original.partname()
        || current.content_type() != original.content_type()
        || current.blob() != original.blob()
        || !current.rels().is_empty()
    {
        // Existing settings, themes and defaults take precedence. The
        // document may refer to new styles, so retain those definitions.
        let Some(source) = styles else { return Ok(0) };
        let existing = Catalog::from_xml(current.blob_arc()).map_err(|_| changed())?;
        let Some(merged) = existing.with_missing_styles(&source, &mut |id| {
            warnings.push(
                crate::Error::new(
                    crate::Code::UnsupportedProperty,
                    format!("kept the destination definition of style '{id}'"),
                )
                .with_property_wire("styles"),
            );
        })?
        else {
            return Ok(0);
        };
        merged_bytes = merged.len();
        data = Some(Arc::new(merged));
    }
    if let Some(data) = data {
        let before = current.blob_arc();
        opc.try_replace_owned_xml_part_bytes(&target, &before, data)
            .map_err(|_| changed())?;
    } else {
        let (id, owner) = (rel.r_id().to_owned(), main.partname().clone());
        opc.get_part_mut(&owner)?.rels_mut().remove(&id);
        let uses = |r: &litchi_opc::Relationship| {
            !r.is_external() && r.target_partname().is_ok_and(|p| p == target)
        };
        if !opc.rels().iter().any(uses) && !opc.iter_parts().any(|p| p.rels().iter().any(uses)) {
            opc.remove_part(&target);
        }
    }
    Ok(merged_bytes)
}
