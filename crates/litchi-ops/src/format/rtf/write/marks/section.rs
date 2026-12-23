//! Unified section property assignments.
use super::{Props, Result, admit_keys, boolean, integer, invalid, spec, token, twips};
use litchi_rtf::edit::SectionValue;
use litchi_rtf::{PageOrientation, SectionBreakType, VerticalAlignment};

/// The page-setup values `props` sets on a section.
pub(super) fn section_values(props: &Props<'_>) -> Result<Vec<SectionValue>> {
    let specs = spec::SECTION_PROPS;
    admit_keys(props, specs, false)?;
    let mut values = Vec::new();
    for (key, value) in props.iter() {
        let key = specs
            .iter()
            .find(|spec| spec.name.eq_ignore_ascii_case(key.as_str()))
            .map_or("", |spec| spec.name);
        values.push(match key {
            "type" => SectionValue::BreakType(match token(specs, key, value)? {
                "continuous" => SectionBreakType::Continuous,
                "nextColumn" => SectionBreakType::Column,
                "evenPage" => SectionBreakType::EvenPage,
                "oddPage" => SectionBreakType::OddPage,
                _ => SectionBreakType::Page,
            }),
            "pageWidth" => SectionValue::PageWidth(twips(specs, key, value)?),
            "pageHeight" => SectionValue::PageHeight(twips(specs, key, value)?),
            "orientation" => SectionValue::Orientation(match token(specs, key, value)? {
                "landscape" => PageOrientation::Landscape,
                _ => PageOrientation::Portrait,
            }),
            "marginTop" => SectionValue::MarginTop(twips(specs, key, value)?),
            "marginBottom" => SectionValue::MarginBottom(twips(specs, key, value)?),
            "marginLeft" => SectionValue::MarginLeft(twips(specs, key, value)?),
            "marginRight" => SectionValue::MarginRight(twips(specs, key, value)?),
            "marginHeader" => SectionValue::HeaderDistance(twips(specs, key, value)?),
            "marginFooter" => SectionValue::FooterDistance(twips(specs, key, value)?),
            "marginGutter" => SectionValue::MarginGutter(twips(specs, key, value)?),
            "columns" => SectionValue::Columns(
                u16::try_from(integer(specs, key, value)?)
                    .map_err(|_error| invalid(key, "RTF section columns run from 1 to 64"))?,
            ),
            "columnSpace" => SectionValue::ColumnSpacing(twips(specs, key, value)?),
            "titlePage" => SectionValue::TitlePage(boolean(specs, key, value)?),
            "vAlign" => SectionValue::VerticalAlignment(match token(specs, key, value)? {
                "center" => VerticalAlignment::Center,
                "both" => VerticalAlignment::Justify,
                "bottom" => VerticalAlignment::Bottom,
                _ => VerticalAlignment::Top,
            }),
            _ => {
                return Err(invalid(key, "the RTF section property is not writable"));
            },
        });
    }
    Ok(values)
}
