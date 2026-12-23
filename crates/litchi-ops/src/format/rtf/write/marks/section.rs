//! Unified section property assignments.
use litchi_rtf::edit::SectionValue;
use litchi_rtf::{
    PageNumberFormat as Format, PageOrientation, SectionBreakType,
    SectionLineNumberRestart as Restart, TextDirection, VerticalAlignment,
};

use super::super::update::unsupported;
use super::{
    Code, Commit, Error, Path, Props, Result, Rtf, SemanticLimits, boolean, integer, invalid, spec,
    token, twips,
};
use crate::format::rtf::parts::page_number_format;

static ALIASES: [(&str, usize); 6] = [
    ("dir", 17),
    ("bidi", 17),
    ("pageNumberFormat", 15),
    ("pageNumberFmt", 15),
    ("pageNumberStart", 16),
    ("pageNumStart", 16),
];

fn resolve(name: &str) -> Option<usize> {
    spec::SECTION_PROPS
        .iter()
        .position(|p| p.access.set && p.name.eq_ignore_ascii_case(name))
        .or_else(|| {
            ALIASES
                .iter()
                .find(|(a, _)| a.eq_ignore_ascii_case(name))
                .map(|p| p.1)
        })
}

pub(super) fn section_values(
    props: &Props<'_>,
    package: &litchi_rtf::Package,
    index: usize,
) -> Result<Vec<SectionValue>> {
    let old = &package.sections()[index].properties;
    let specs = spec::SECTION_PROPS;
    let mut values = Vec::new();
    let mut seen = 0u32;
    let mut line_restart = None;
    for (name, value) in props.iter() {
        let i = resolve(name.as_str()).ok_or_else(|| {
            unsupported(
                name.as_str(),
                "the requested RTF section property is not writable",
            )
        })?;
        let key = specs[i].name;
        let bad = || invalid(name.as_str(), "invalid or repeated RTF section setting");
        let repeated = seen & (1 << i) != 0;
        if repeated && !matches!(i, 15..=17 | 19..=23) {
            return Err(bad());
        }
        seen |= 1 << i;
        let n = || integer(specs, key, value).map_err(|_| bad());
        let count = || u16::try_from(n()?).map_err(|_| bad());
        let setting = match i {
            15 => {
                let s = value.as_text().ok_or_else(bad)?;
                if !repeated && page_number_format(old.page_number_format).eq_ignore_ascii_case(s) {
                    continue;
                }
                static FORMATS: [Format; 5] = [
                    Format::Decimal,
                    Format::UpperRoman,
                    Format::LowerRoman,
                    Format::UpperLetter,
                    Format::LowerLetter,
                ];
                SectionValue::PageFormat(
                    FORMATS
                        .iter()
                        .copied()
                        .find(|f| page_number_format(*f).eq_ignore_ascii_case(s))
                        .ok_or_else(bad)?,
                )
            },
            16 => {
                let v = i32::try_from(n()?).map_err(|_| bad())?;
                if !repeated
                    && v == old.page_number_start
                    && old.page_number_restart == Some(litchi_rtf::PageNumberRestart::Restart)
                {
                    continue;
                }
                if v < 0 {
                    return Err(bad());
                }
                SectionValue::PageStart(v)
            },
            17 => {
                let rtl = if name.eq_ignore_ascii_case("bidi")
                    && !value.as_text().is_some_and(|s| {
                        s.eq_ignore_ascii_case("rtl") || s.eq_ignore_ascii_case("ltr")
                    }) {
                    value.with_coerced(crate::value::ValueType::Bool, |v| match v {
                        Some(crate::value::Scalar::Bool(v)) => Ok(v),
                        _ => Err(bad()),
                    })?
                } else {
                    token(specs, key, value).map_err(|_| bad())? == "rtl"
                };
                let d = if rtl {
                    TextDirection::RightToLeft
                } else {
                    TextDirection::LeftToRight
                };
                if !repeated && old.direction == Some(d) {
                    continue;
                }
                SectionValue::Direction(d)
            },
            19 => {
                let r = match token(specs, key, value).map_err(|_| bad())? {
                    "restartSection" => Restart::Section,
                    "restartPage" => Restart::Page,
                    _ => Restart::Continuous,
                };
                line_restart = Some(name.as_str());
                if !repeated && old.line_numbering.restart == Some(r) {
                    continue;
                }
                SectionValue::LineRestart(r)
            },
            20 => {
                let v = count()?;
                if v == 0 {
                    return Err(bad());
                }
                if !repeated && old.line_numbering.increment == Some(v) {
                    continue;
                }
                SectionValue::LineCount(v)
            },
            21 => {
                let v = i32::try_from(n()?).map_err(|_| bad())?;
                if !(0..=31_680).contains(&v) {
                    return Err(bad());
                }
                if !repeated && old.line_numbering.distance == Some(v) {
                    continue;
                }
                SectionValue::LineDistance(v)
            },
            22 => {
                let v = count()?;
                if !repeated && old.paper_source.first == Some(v) {
                    continue;
                }
                SectionValue::FirstTray(v)
            },
            23 => {
                let v = count()?;
                if !repeated && old.paper_source.other == Some(v) {
                    continue;
                }
                SectionValue::OtherTray(v)
            },
            0 => SectionValue::BreakType(match token(specs, key, value)? {
                "continuous" => SectionBreakType::Continuous,
                "nextColumn" => SectionBreakType::Column,
                "evenPage" => SectionBreakType::EvenPage,
                "oddPage" => SectionBreakType::OddPage,
                _ => SectionBreakType::Page,
            }),
            1 => SectionValue::PageWidth(twips(specs, key, value)?),
            2 => SectionValue::PageHeight(twips(specs, key, value)?),
            3 => SectionValue::Orientation(match token(specs, key, value)? {
                "landscape" => PageOrientation::Landscape,
                _ => PageOrientation::Portrait,
            }),
            4 => SectionValue::MarginTop(twips(specs, key, value)?),
            5 => SectionValue::MarginBottom(twips(specs, key, value)?),
            6 => SectionValue::MarginLeft(twips(specs, key, value)?),
            7 => SectionValue::MarginRight(twips(specs, key, value)?),
            8 => SectionValue::HeaderDistance(twips(specs, key, value)?),
            9 => SectionValue::FooterDistance(twips(specs, key, value)?),
            10 => SectionValue::MarginGutter(twips(specs, key, value)?),
            11 => SectionValue::Columns(
                u16::try_from(integer(specs, key, value)?)
                    .map_err(|_error| invalid(key, "RTF section columns run from 1 to 64"))?,
            ),
            12 => SectionValue::ColumnSpacing(twips(specs, key, value)?),
            14 => SectionValue::TitlePage(boolean(specs, key, value)?),
            18 => SectionValue::VerticalAlignment(match token(specs, key, value)? {
                "center" => VerticalAlignment::Center,
                "both" => VerticalAlignment::Justify,
                "bottom" => VerticalAlignment::Bottom,
                _ => VerticalAlignment::Top,
            }),
            _ => {
                return Err(invalid(key, "the RTF section property is not writable"));
            },
        };
        if repeated {
            return Err(unsupported(
                name.as_str(),
                "conflicting RTF section assignments",
            ));
        }
        setting
            .check_inheritance(package, index)
            .map_err(|reason| unsupported(name.as_str(), reason))?;
        values.push(setting);
    }
    if seen == 0 {
        return Err(Error::new(
            Code::InvalidArgument,
            "expected an RTF section property",
        ));
    }
    // A restart needs an interval. Resolve it after the whole call so an
    // explicit count wins regardless of key order.
    if let Some(name) = line_restart
        && old.line_numbering.increment.is_none()
        && seen & (1 << 20) == 0
    {
        let setting = SectionValue::LineCount(1);
        setting
            .check_inheritance(package, index)
            .map_err(|reason| unsupported(name, reason))?;
        values.push(setting);
    }
    Ok(values)
}

pub(in crate::format::rtf::write) fn path(path: &Path<'_>, props: &Props<'_>) -> Option<usize> {
    let [step] = path.steps() else { return None };
    if !path.is_absolute()
        || !step.name().eq_ignore_ascii_case("section")
        || !props
            .iter()
            .all(|(k, _)| matches!(resolve(k.as_str()), Some(15..=17 | 19..=23)))
    {
        return None;
    }
    Some(step.index()?.get())
}

pub(in crate::format::rtf::write) struct Batch {
    pub(in crate::format::rtf::write) first: usize,
    items: Vec<(usize, Vec<SectionValue>)>,
    seen: Vec<bool>,
    commands: Vec<usize>,
}

impl Batch {
    pub(in crate::format::rtf::write) fn new(file: &Rtf, first: usize) -> Self {
        Self {
            first,
            items: Vec::new(),
            commands: Vec::new(),
            seen: vec![false; file.0.package.sections().len()],
        }
    }

    pub(in crate::format::rtf::write) fn push(
        &mut self,
        command: usize,
        file: &Rtf,
        index: usize,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<bool>> {
        if self.items.len() >= limits.max_expanded_targets().min(4096)
            || self.seen.get(index) != Some(&false)
        {
            return Ok(None);
        }
        let values = section_values(props, &file.0.package, index)?;
        let changed = !values.is_empty();
        self.seen[index] = true;
        if changed {
            self.items.push((index, values));
            self.commands.push(command);
        }
        Ok(Some(changed))
    }

    pub(in crate::format::rtf::write) fn commit(
        self,
        file: &Rtf,
        limits: &SemanticLimits,
    ) -> Result<(Rtf, Commit)> {
        let result = publish(file, self.items, &self.commands, limits)?;
        Ok((result.after.clone(), result))
    }
}

pub(super) fn publish(
    file: &Rtf,
    updates: Vec<(usize, Vec<SectionValue>)>,
    commands: &[usize],
    limits: &SemanticLimits,
) -> Result<Commit> {
    let native = super::super::native_edit(file, limits)?
        .commit_sections(updates)
        .map_err(|e| super::super::update::error(e, commands))?;
    super::super::publish_format(file, native, limits)
}
