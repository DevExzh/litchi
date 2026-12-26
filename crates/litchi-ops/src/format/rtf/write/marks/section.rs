//! Unified section property assignments.
use litchi_rtf::edit::SectionValue;
use litchi_rtf::{
    PageNumberFormat as Format, PageOrientation, SectionBreakType,
    SectionLineNumberRestart as Restart, TextDirection, VerticalAlignment,
};

use super::super::update::unsupported;
use super::{Code, Commit, Error, Path, Props, Result, Rtf, SemanticLimits, invalid, spec};
use crate::format::rtf::parts::page_number_format;
use crate::props::{CoerceScratch, safe_coerce_error};
use crate::value::{Scalar, ValueType};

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

pub(in crate::format::rtf::write) fn section_values(
    props: &Props<'_>,
    package: &litchi_rtf::Package,
    index: usize,
) -> Result<Vec<SectionValue>> {
    let defaults = litchi_rtf::SectionProperties::default();
    let old = package
        .sections()
        .get(index)
        .map_or(&defaults, |section| &section.properties);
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
        let bad = || invalid(name.as_str(), "invalid or repeated RTF section setting");
        let repeated = seen & (1 << i) != 0;
        if repeated && !matches!(i, 15..=17 | 19..=23) {
            return Err(bad());
        }
        seen |= 1 << i;
        // The lookup above already selected the property's wire type.
        // Only the boolean spelling of the direction alias needs a different one.
        let ty = if i == 17
            && name.eq_ignore_ascii_case("bidi")
            && !value
                .as_text()
                .is_some_and(|s| s.eq_ignore_ascii_case("rtl") || s.eq_ignore_ascii_case("ltr"))
        {
            ValueType::Bool
        } else {
            specs[i].ty
        };
        let mut scratch = CoerceScratch::new();
        let scalar = value
            .coerce(ty, &mut scratch)
            .map_err(|e| {
                safe_coerce_error(e)
                    .with_property_wire(name.as_str().to_owned())
                    .with_format(litchi_core::FileFormat::Rtf)
            })?
            .ok_or_else(bad)?;
        let setting = match (i, scalar) {
            (15, Scalar::Text(s)) => {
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
            (16, Scalar::Int(n)) => {
                let v = i32::try_from(n).map_err(|_| bad())?;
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
            (17, scalar) => {
                let rtl = match scalar {
                    Scalar::Bool(v) => v,
                    Scalar::Token(token) => token == "rtl",
                    _ => return Err(bad()),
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
            (19, Scalar::Token(token)) => {
                let r = match token {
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
            (20, Scalar::Int(n)) => {
                let v = u16::try_from(n).map_err(|_| bad())?;
                if v == 0 {
                    return Err(bad());
                }
                if !repeated && old.line_numbering.increment == Some(v) {
                    continue;
                }
                SectionValue::LineCount(v)
            },
            (21, Scalar::Int(n)) => {
                let v = i32::try_from(n).map_err(|_| bad())?;
                if !(0..=31_680).contains(&v) {
                    return Err(bad());
                }
                if !repeated && old.line_numbering.distance == Some(v) {
                    continue;
                }
                SectionValue::LineDistance(v)
            },
            (22, Scalar::Int(n)) => {
                let v = u16::try_from(n).map_err(|_| bad())?;
                if !repeated && old.paper_source.first == Some(v) {
                    continue;
                }
                SectionValue::FirstTray(v)
            },
            (23, Scalar::Int(n)) => {
                let v = u16::try_from(n).map_err(|_| bad())?;
                if !repeated && old.paper_source.other == Some(v) {
                    continue;
                }
                SectionValue::OtherTray(v)
            },
            (0, Scalar::Token(token)) => SectionValue::BreakType(match token {
                "continuous" => SectionBreakType::Continuous,
                "nextColumn" => SectionBreakType::Column,
                "evenPage" => SectionBreakType::EvenPage,
                "oddPage" => SectionBreakType::OddPage,
                _ => SectionBreakType::Page,
            }),
            (_, Scalar::Length(length)) => {
                let n = length.checked_twips().ok_or_else(bad)?;
                match i {
                    1 => SectionValue::PageWidth(n),
                    2 => SectionValue::PageHeight(n),
                    4 => SectionValue::MarginTop(n),
                    5 => SectionValue::MarginBottom(n),
                    6 => SectionValue::MarginLeft(n),
                    7 => SectionValue::MarginRight(n),
                    8 => SectionValue::HeaderDistance(n),
                    9 => SectionValue::FooterDistance(n),
                    10 => SectionValue::MarginGutter(n),
                    12 => SectionValue::ColumnSpacing(n),
                    _ => return Err(bad()),
                }
            },
            (3, Scalar::Token(token)) => SectionValue::Orientation(match token {
                "landscape" => PageOrientation::Landscape,
                _ => PageOrientation::Portrait,
            }),
            (11, Scalar::Int(n)) => SectionValue::Columns(
                u16::try_from(n)
                    .map_err(|_| invalid("columns", "RTF section columns run from 1 to 64"))?,
            ),
            (14, Scalar::Bool(on)) => SectionValue::TitlePage(on),
            (18, Scalar::Token(token)) => SectionValue::VerticalAlignment(match token {
                "center" => VerticalAlignment::Center,
                "both" => VerticalAlignment::Justify,
                "bottom" => VerticalAlignment::Bottom,
                _ => VerticalAlignment::Top,
            }),
            _ => return Err(bad()),
        };
        if repeated {
            return Err(unsupported(
                name.as_str(),
                "conflicting RTF section assignments",
            ));
        }
        if index >= package.sections().len() {
            setting.validate().map_err(|_| bad())?;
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
