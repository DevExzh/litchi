//! One native data-bar edit per run of direct worksheet commands.
use super::{
    Arg, CfKey, Code, Commit, FileFormat, Formatting, Item, Nav, NewNode, NodePlacement, Operation,
    Parent, Path, Predicate, Props, Result, Rule, RuleKind, SemanticLimits, TargetArg, Xlsx, admit,
    appearance, apply_cf, authored, cf_element, cf_ranges, cf_request, error, feature_path,
    features, invalid, parent, part_edit_options, split,
};
use crate::{path::PathArg, registry::Access};
use litchi_xlsx::{
    Package, Rgb,
    conditional_formatting::edit::{DataBarStyle, DataBars},
};

fn extended(key: CfKey) -> bool {
    matches!(
        key,
        CfKey::NegativeColor | CfKey::AxisColor | CfKey::AxisPosition | CfKey::Direction
    )
}

pub(super) fn requested(props: &Props<'_>) -> bool {
    props.iter().any(|(k, _)| {
        features::CF_TABLE
            .lookup(k.as_str())
            .is_some_and(|(_, e)| matches!(e.access,Access::SetAndAdd(key) if extended(key)))
    })
}

pub(super) fn assign(
    style: &mut DataBarStyle,
    key: CfKey,
    name: &'static str,
    arg: &Arg,
) -> Result<()> {
    match key {
        CfKey::NegativeColor | CfKey::AxisColor => {
            let Arg::Color(color) = arg else {
                return Err(invalid(name, "expected an RGB color"));
            };
            let crate::value::Base::Rgb(rgb) = color.base() else {
                return Err(invalid(name, "expected an RGB color"));
            };
            if !color.transforms().is_empty() || rgb.alpha() != 255 {
                return Err(invalid(name, "expected an opaque RGB color"));
            }
            let value = Some(Rgb::new(rgb.red(), rgb.green(), rgb.blue()));
            if key == CfKey::NegativeColor {
                style.negative = value;
            } else {
                style.axis = value;
            }
        },
        CfKey::AxisPosition => {
            style.position = Some(
                arg.text()
                    .unwrap_or_default()
                    .parse()
                    .map_err(|_| invalid(name, "expected automatic, middle or none"))?,
            )
        },
        CfKey::Direction => {
            style.direction = Some(
                arg.text()
                    .unwrap_or_default()
                    .parse()
                    .map_err(|_| invalid(name, "expected context, leftToRight or rightToLeft"))?,
            )
        },
        _ => {
            return Err(error(
                Code::InvalidArgument,
                "set data-bar styling separately from classic rule properties",
            ));
        },
    }
    Ok(())
}

pub(crate) struct Run {
    base: Xlsx,
    source: Package,
    bars: DataBars,
    pub(crate) first: usize,
    limits: SemanticLimits,
}

impl Run {
    /// `limits` bounds the workbook images this run needs at a time.
    pub(crate) fn new(file: &Xlsx, limits: SemanticLimits, first: usize) -> Result<Self> {
        let maximum = limits.max_snapshot_bytes();
        let source = file.editor_for_write_with_snapshot_limit(maximum)?;
        let bars = source
            .edit_conditional_formats_with_options(part_edit_options(&source, maximum))?
            .data_bars();
        Ok(Self {
            base: file.clone(),
            source,
            bars,
            first,
            limits,
        })
    }

    /// Whether the worksheet holds a conditional format at `index`.
    pub(crate) fn holds(&mut self, sheet: usize, index: usize) -> Result<bool> {
        Ok(index < self.bars.len(sheet).map_err(authored)?)
    }

    pub(crate) fn add(
        &mut self,
        sheet: usize,
        reference: Option<&str>,
        props: &Props<'_>,
    ) -> Result<Path<'static>> {
        appearance::check_staged(
            props,
            size_of::<DataBarStyle>(),
            &self.limits,
            FileFormat::Xlsx,
        )?;
        let mut request = cf_request(
            super::rule_formula::Edit::Add(&|| self.base.rule_sheet(sheet)),
            props,
            None,
            self.source.workbook_ref().external_reference_ids().len(),
        )?;
        for (key, _) in props.iter() {
            let (_, entry) = features::CF_TABLE.resolve(key.as_str())?;
            match entry.access {
                Access::Add(CfKey::Type)
                | Access::SetAndAdd(
                    CfKey::Ref
                    | CfKey::StopIfTrue
                    | CfKey::Color
                    | CfKey::Min
                    | CfKey::Max
                    | CfKey::MinLength
                    | CfKey::MaxLength
                    | CfKey::ShowValue,
                ) => {},
                Access::SetAndAdd(k) if extended(k) => {},
                _ => {
                    return Err(invalid(
                        entry.spec.name,
                        "this property does not apply to a data bar",
                    ));
                },
            }
        }
        if request
            .kind
            .as_ref()
            .is_some_and(|k| k.kind != RuleKind::DataBar)
            || request.bar == DataBarStyle::default()
        {
            return Err(invalid("type", "these settings require a data bar"));
        }
        let ranges = match request.ranges.take() {
            Some(ranges) => ranges,
            None => cf_ranges("ref", reference.unwrap_or("A1:A10"))?,
        };
        let mut rule = Rule::new(RuleKind::DataBar, 1).map_err(authored)?;
        apply_cf(&mut rule, &request, &ranges, true)?;
        let group = Formatting::new(ranges, vec![rule]).map_err(authored)?;
        let index = self
            .bars
            .append(sheet, group, request.bar)
            .map_err(authored)?;
        Ok(feature_path(sheet, "cf", Some(index)))
    }

    pub(crate) fn set(&mut self, sheet: usize, index: usize, props: &Props<'_>) -> Result<bool> {
        appearance::check_staged(
            props,
            size_of::<DataBarStyle>(),
            &self.limits,
            FileFormat::Xlsx,
        )?;
        let mut style = DataBarStyle::default();
        for (key, name, arg) in admit(&features::CF_TABLE, Operation::Set, props)? {
            assign(&mut style, key, name, &arg)?;
        }
        self.bars.set(sheet, index, style).map_err(authored)
    }

    pub(crate) fn commit(self) -> Result<(Xlsx, Commit)> {
        let (after, changed, charge) = split(self.bars.commit().map_err(authored)?);
        let commit = self.base.publish_with_limit(
            self.source,
            after,
            changed,
            charge,
            self.limits.max_snapshot_bytes(),
        )?;
        Ok((self.base, commit))
    }
}

pub(crate) fn add_target(
    file: &Xlsx,
    path: &PathArg<'_>,
    node: &NewNode<'_>,
) -> Result<Option<(usize, Option<String>)>> {
    if !matches!(cf_element(node.kind_name()), Some("" | "dataBar"))
        || !matches!(node.placement(), None | Some(NodePlacement::End))
        || !requested(node.props())
    {
        return Ok(None);
    }
    let Parent { sheet, reference } = parent(&crate::path::resolve::get(&Nav::new(file), path)?)?;
    Ok(Some((sheet, reference)))
}

pub(crate) fn set_target(
    file: &Xlsx,
    target: &TargetArg<'_>,
    props: &Props<'_>,
) -> Result<Option<(usize, usize)>> {
    let Some(path) = target.path() else {
        return Ok(None);
    };
    let [sheet, step] = path.path().steps() else {
        return Ok(None);
    };
    if !path.is_absolute()
        || !(step.name().eq_ignore_ascii_case("cf")
            || step.name().eq_ignore_ascii_case("conditionalformatting"))
        || !requested(props)
    {
        return Ok(None);
    }
    let index = match step.predicates() {
        [] => 0,
        [Predicate::Index(n)] => n.get(),
        _ => return Ok(None),
    };
    crate::path::arg::validate(path)?;
    let parent = Path::from_steps([sheet.clone()]);
    let node = crate::path::resolve::get(&Nav::new(file), &parent.into())?;
    if !matches!(node.item(), Item::Sheet(_)) {
        return Ok(None);
    }
    Ok(Some((node.sheet_position(), index)))
}
