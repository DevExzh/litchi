//! The entries of the `forms` view: content controls in document order, then
//! legacy form fields, as OfficeCLI lists them.

use super::super::control::SDT_PROPS;
use super::super::marks;
use super::super::nav::Nav;
use super::super::spec::index_of;
use super::{Docx, Result, props};
use crate::format::forms::Form;
use crate::query::inspect::Inspect;

const TYPE: usize = index_of(SDT_PROPS, "type");
const ALIAS: usize = index_of(SDT_PROPS, "alias");
const TAG: usize = index_of(SDT_PROPS, "tag");
const CHECKED: usize = index_of(SDT_PROPS, "checked");
const COMBO: usize = index_of(SDT_PROPS, "comboBox.lastValue");
const DATE: usize = index_of(SDT_PROPS, "date.fullDate");
const DROPDOWN: usize = index_of(SDT_PROPS, "dropDown.lastValue");

pub(super) fn list(docx: &Docx) -> Result<Vec<Form>> {
    let nav = Nav::new(docx);
    let mut forms = Vec::new();
    let mut walk = nav.query("sdt")?;
    while let Some(hit) = walk.next_hit() {
        let hit = hit?;
        let mut format = nav.format(hit.node())?;
        let mut text = |index| {
            format
                .get(index)
                .map(|value| value.to_string())
                .filter(|value| !value.is_empty())
        };
        let checked = text(CHECKED).map(|value| value == "true");
        forms.push(Form {
            path: hit.path().to_string(),
            kind: text(TYPE).unwrap_or_default().into(),
            name: text(ALIAS).or_else(|| text(TAG)),
            value: props::text(hit.node())?
                .filter(|value| !value.is_empty())
                .map(|value| value.to_string())
                .or_else(|| text(COMBO))
                .or_else(|| text(DROPDOWN))
                .or_else(|| text(DATE)),
            checked,
        });
    }
    forms.extend(marks::form_view(docx)?);
    Ok(forms)
}
