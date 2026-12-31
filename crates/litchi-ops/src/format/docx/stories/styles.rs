//! Table looks refer to shared styles, which in turn can inherit cell
//! properties, fonts and colours. Keep those definitions together with
//! the tables so that Word can still evaluate the conditional formatting.
use super::{Arc, Docx, OpcPackage, Result, Stories, admission::error, part, rt};
use crate::format::docx::{nav, parts};
use litchi_docx::styles::{Type, catalog::Catalog};

impl Docx {
    pub(crate) fn has_styled_tables(&self) -> Result<bool> {
        Ok(
            nav::load_body(self)?.count(litchi_docx::BlockKind::Table) != 0
                && parts::styles(self)?.is_some_and(|styles| {
                    styles
                        .entries()
                        .iter()
                        .any(|s| s.kind() == Some(Type::Table))
                }),
        )
    }

    pub(crate) fn imported_style_ids(&self, known: &mut Vec<String>) -> Result<()> {
        if let Some(styles) = parts::styles(self)? {
            known.extend(styles.entries().iter().map(|s| s.id().to_owned()));
        }
        Ok(())
    }
}

impl Stories {
    pub(super) fn preferences(&mut self, doc: &Docx) -> Result<()> {
        use crate::Key;
        if self.headers || self.has_styles() {
            let prefs = parts::source_or(doc, |p| p.preferences(), |p| p.preferences())?;
            if self.headers && prefs.flag("evenAndOddHeaders") == Some(true) {
                self.settings.push(Key::wire("evenAndOddHeaders"), true);
            }
            // Word uses the mode to position table borders and balance
            // columns, even with identical style and section markup.
            if self.has_styles()
                && let Some(mode) = prefs.compatibility_mode
                && mode != "14"
                && litchi_docx::document::Setting::compatibility_mode(&mode).is_ok()
            {
                self.settings.push(Key::wire("compatibility.mode"), mode);
            }
        }
        Ok(())
    }
}

/// Replace only the two template parts of a fresh document. An earlier
/// style edit in the batch must never be overwritten by a later import.
pub(super) fn install(opc: Option<&mut OpcPackage>, key: &str, xml: &str) -> Result<()> {
    let data = Arc::new(xml.as_bytes().to_vec());
    let (name, relation) = if key == "styles" {
        Catalog::from_xml(Arc::clone(&data))
            .map_err(|_| error(key, "invalid DOCX style definitions"))?;
        ("styles.xml", rt::STYLES)
    } else {
        use litchi_drawingml::theme::codec;
        codec::read_with_format_scheme(&data, codec::Limits::DEFAULT)
            .map_err(|_| error(key, "invalid DOCX theme"))?;
        ("theme/theme1.xml", rt::THEME)
    };
    if let Some(opc) = opc {
        let fresh = litchi_docx::Package::new()?;
        let original = fresh.opc_package().get_part(&part(name)?)?;
        let changed = || error(key, "replay requires the unmodified DOCX template part");
        let target = opc
            .main_document_part()?
            .rels()
            .part_with_reltype(relation)
            .and_then(|rel| rel.target_partname())
            .map_err(|_| changed())?;
        if target != *original.partname()
            || opc.get_part(&target)?.content_type() != original.content_type()
        {
            return Err(changed());
        }
        opc.try_replace_owned_xml_part_bytes(&target, original.blob(), data)
            .map_err(|_| changed())?;
    }
    Ok(())
}
