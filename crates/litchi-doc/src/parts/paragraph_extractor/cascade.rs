//! Character style resolution for extracted runs.

use super::{Arc, CharacterFormat, CharacterProperties, Result, StyleSheet};
use crate::parts::chp::RunModifiers;
use crate::sprm::Grpprl;
use crate::sprm_operations::{SPRM_C_ISTD, get_sprm_type};

impl CharacterFormat {
    pub(super) fn cascaded(
        &self,
        stylesheet: Option<&StyleSheet>,
        table: &[u8],
        paragraph: &Arc<[u8]>,
    ) -> Result<(Arc<CharacterProperties>, RunModifiers)> {
        // With no direct style switch the bytes of the two style layers
        // completely determine the result. Cache one ordinary paragraph
        // style per direct format. Table conditions use their own cascade.
        // Keep long inherited groups transient when many distinct CHPX runs
        // select different paragraph styles in succession.
        const MAX_CACHED_STYLE_BYTES: usize = 128;
        let cacheable =
            table.is_empty() && self.direct_only && paragraph.len() <= MAX_CACHED_STYLE_BYTES;
        if cacheable {
            if paragraph.is_empty() {
                return Ok((Arc::clone(&self.properties), self.modifiers));
            }
            if let Some((bytes, resolved, modifiers)) = self.styled.get()
                && (Arc::ptr_eq(bytes, paragraph) || bytes.as_ref() == paragraph.as_ref())
            {
                return Ok((Arc::clone(resolved), *modifiers));
            }
        }
        let mut modifiers = self.modifiers;
        let resolved = Arc::new(cascade_with_modifiers(
            stylesheet,
            table,
            paragraph,
            &self.properties,
            &self.direct_grpprl,
            &mut modifiers,
        )?);
        if cacheable && self.styled.get().is_none() {
            let _ = self
                .styled
                .set((Arc::clone(paragraph), Arc::clone(&resolved), modifiers));
        }
        Ok((resolved, modifiers))
    }
}

#[cfg(test)]
pub(crate) fn cascade_character_properties(
    stylesheet: Option<&StyleSheet>,
    paragraph_style_chpx: &[u8],
    direct_properties: &CharacterProperties,
    direct_grpprl: &[u8],
) -> Result<CharacterProperties> {
    cascade_character_properties_with_table(
        stylesheet,
        &[],
        paragraph_style_chpx,
        direct_properties,
        direct_grpprl,
    )
}

pub(crate) fn cascade_character_properties_with_table(
    stylesheet: Option<&StyleSheet>,
    table_style_chpx: &[u8],
    paragraph_style_chpx: &[u8],
    direct_properties: &CharacterProperties,
    direct_grpprl: &[u8],
) -> Result<CharacterProperties> {
    cascade_with_modifiers(
        stylesheet,
        table_style_chpx,
        paragraph_style_chpx,
        direct_properties,
        direct_grpprl,
        &mut RunModifiers::default(),
    )
}

pub(super) fn cascade_with_modifiers(
    stylesheet: Option<&StyleSheet>,
    table_style_chpx: &[u8],
    paragraph_style_chpx: &[u8],
    direct_properties: &CharacterProperties,
    direct_grpprl: &[u8],
    modifiers: &mut RunModifiers,
) -> Result<CharacterProperties> {
    if stylesheet.is_none() && table_style_chpx.is_empty() && paragraph_style_chpx.is_empty() {
        return Ok(direct_properties.clone());
    }
    // These style and CHPX bytes were already decoded at open by the
    // stylesheet and CHPX bin-table parses, which recorded any operand
    // repair in the document report; this lazy cascade applies the same
    // repairs without recording them a second time.
    let mut repairs = crate::leniency::ToleranceReport::default();
    let (mut paragraph_baseline, _, mut inherited) =
        CharacterProperties::decode_chpx(table_style_chpx, &mut repairs)?;
    for sprm in Grpprl::parse(paragraph_style_chpx)?.iter() {
        CharacterProperties::apply_sprm(
            &mut paragraph_baseline,
            &sprm,
            &mut repairs,
            &mut inherited,
        )?;
    }
    *modifiers = inherited;
    let mut current = paragraph_baseline.clone();
    let sprms = Grpprl::parse(direct_grpprl)?;
    for sprm in sprms.iter() {
        if get_sprm_type(sprm.opcode) != 2 {
            continue;
        }
        if sprm.opcode == SPRM_C_ISTD {
            let requested = sprm.operand_word().ok_or_else(|| {
                crate::package::Error::Corrupted("sprmCIstd is missing its style index".to_string())
            })?;
            let style_chpx = stylesheet
                .map(|styles| styles.resolve_character_style_sprms(requested))
                .transpose()?
                .map(|(_, character)| character)
                .unwrap_or_default();
            *modifiers = inherited;
            let mut styled = paragraph_baseline.clone();
            for style_sprm in Grpprl::parse(&style_chpx)?.iter() {
                CharacterProperties::apply_sprm(&mut styled, &style_sprm, &mut repairs, modifiers)?;
            }
            styled.style_index = Some(requested);
            preserve_character_style_state(&current, &mut styled);
            current = styled;
        } else {
            CharacterProperties::apply_sprm(&mut current, &sprm, &mut repairs, modifiers)?;
        }
    }
    Ok(current)
}

fn preserve_character_style_state(
    previous: &CharacterProperties,
    styled: &mut CharacterProperties,
) {
    styled.is_revision_deleted = previous.is_revision_deleted;
    styled.deletion_author_index = previous.deletion_author_index;
    styled.deletion_timestamp = previous.deletion_timestamp;
    styled.deletion_revision_id = previous.deletion_revision_id;
    styled.deletion_revision_save_id = previous.deletion_revision_save_id;
    styled.is_bidi = previous.is_bidi;
    styled.is_complex_scripts = previous.is_complex_scripts;
    styled.is_revision_inserted = previous.is_revision_inserted;
    styled.revision_author_index = previous.revision_author_index;
    styled.revision_timestamp = previous.revision_timestamp;
    styled.revision_id = previous.revision_id;
    styled.is_spec = previous.is_spec;
    styled.is_data = previous.is_data;
    styled.is_ole2 = previous.is_ole2;
    styled.is_obj = previous.is_obj;
    styled.pic_offset = previous.pic_offset;
    styled.obj_offset = previous.obj_offset;
    styled.has_formatting_revision = previous.has_formatting_revision;
    styled.formatting_revision_author_index = previous.formatting_revision_author_index;
    styled.formatting_revision_timestamp = previous.formatting_revision_timestamp;
    styled.script_hint = previous.script_hint;
    styled.highlight = previous.highlight;
    styled.insertion_revision_save_id = previous.insertion_revision_save_id;
    styled.formatting_revision_save_id = previous.formatting_revision_save_id;
    styled.display_field_revision = previous.display_field_revision.clone();
}
