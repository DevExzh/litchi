//! Form bindings and listener targets that use the workbook's sheet names.
use super::{Change, Grid, Origin, Result, Splice, database, invalid, put, sf};
use crate::advanced::{
    DRAW, FORM, OFFICE, SCRIPT, TABLE, XLINK, attribute_field, resolved_attribute,
};
use litchi_odf_common::namespace::PRESENTATIONNS;

impl Grid<'_> {
    pub(super) fn control(
        &self,
        i: usize,
        change: Change<'_>,
        selected: bool,
        edits: &mut Vec<Splice>,
    ) -> Result<bool> {
        let s = &self.spans[i];
        let field = |ns, local| resolved_attribute(self.xml, self.spans, i, ns, local);
        let copy = selected && matches!(change, Change::Copy(_));
        match (s.namespace.as_deref(), s.local.as_str()) {
            (Some(OFFICE), "forms" | "event-listeners") => return Ok(true),
            (Some(FORM), _) | (Some(DRAW), "control") => {
                if copy {
                    let name = field(FORM, "name")?
                        .or(field(FORM, "id")?)
                        .or(field(DRAW, "control")?)
                        .unwrap_or_else(|| s.local.clone());
                    return invalid(format!(
                        "Copying the sheet would duplicate the form control '{name}'. Copy the cells and add a separate control"
                    ));
                }
            },
            (Some(SCRIPT | PRESENTATIONNS | OFFICE), "event-listener") => {
                let procedure = field(SCRIPT, "macro-name")?;
                let href = field(XLINK, "href")?;
                if procedure.is_some() || !href.as_deref().is_some_and(|t| t.starts_with('#')) {
                    if matches!(change, Change::Drop) {
                        return Ok(false);
                    }
                    let event = procedure
                        .or(href)
                        .or(field(SCRIPT, "event-name")?)
                        .unwrap_or_else(|| s.local.clone());
                    return invalid(format!(
                        "Cannot update ODS event listeners for '{event}'. Detach the listener before editing sheets"
                    ));
                }
            },
            _ => return Ok(false),
        }
        // Edits inside the selected sheet apply only to the new fragment.
        let change = match change {
            Change::Copy(name) if selected => Change::Rename(name),
            Change::Rename(_) | Change::Drop => change,
            _ => return Ok(true),
        };
        let raw = &self.xml[s.start..s.tag_end];
        let mut tag = None;
        for (key, value) in sf::tag_parts(raw)?.1 {
            let Some((_, local)) = key.split_once(':') else {
                continue;
            };
            let ns = match local {
                "linked-cell" | "source-cell-range" => FORM,
                "end-cell-address" => TABLE,
                "href" if value.starts_with('#') => XLINK,
                _ => continue,
            };
            if attribute_field(self.xml, self.spans, i, ns, local, true)?.as_ref() != Some(&key) {
                continue;
            }
            let addr = if ns == XLINK { &value[1..] } else { &value };
            let mut new = self
                .addresses(addr, change, Origin::default(), false)
                .map_err(|_| {
                    sf::invalid_error(format!(
                        "The {} target {key}='{value}' cannot follow the edit. Retarget it first",
                        s.local
                    ))
                })?;
            if ns == XLINK && addr == new && self.targets_sheet(addr) {
                // The target needs a spelling that this edit cannot keep:
                // percent-encoded, or a name with spaces but no quotes.
                return invalid(format!(
                    "The {} target {key}='{value}' cannot follow the edit. Retarget it first",
                    s.local
                ));
            }
            if addr != new {
                if ns == XLINK {
                    new.insert(0, '#');
                }
                tag = Some(database::replace(
                    tag.as_deref().unwrap_or(raw),
                    &key,
                    &new,
                )?);
            }
        }
        if let Some(tag) = tag {
            put(edits, s.start..s.tag_end, tag);
        }
        Ok(true)
    }

    /// Whether a link target names the edited sheet after decoding.
    fn targets_sheet(&self, target: &str) -> bool {
        let mut parts = target.split('%');
        let mut bytes = parts.next().unwrap_or_default().as_bytes().to_vec();
        for part in parts {
            match part
                .get(..2)
                .and_then(|hex| u8::from_str_radix(hex, 16).ok())
            {
                Some(byte) => {
                    bytes.push(byte);
                    bytes.extend_from_slice(&part.as_bytes()[2..]);
                },
                None => {
                    bytes.push(b'%');
                    bytes.extend_from_slice(part.as_bytes());
                },
            }
        }
        let decoded = String::from_utf8_lossy(&bytes);
        [target, &decoded].into_iter().any(|target| {
            let sheet = target.rsplit_once('.').map_or(target, |(sheet, _)| sheet);
            let sheet = sheet.strip_prefix('$').unwrap_or(sheet);
            self.is_sheet(&sheet.trim_matches('\'').replace("''", "'"))
        })
    }
}
