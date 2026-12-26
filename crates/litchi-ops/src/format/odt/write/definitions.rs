//! Append an automatic list style from the shared Word level seeds.
use super::{
    Code, Edit, LimitKind, NewNode, Odt, Path, PathArg, Placement, Position, Predicate, Props,
    Result, SemanticLimits, Step, bound, levels, refusal, spec, staging_error,
};
use crate::format::word::numbering::LEVEL_SEEDS;
use levels::{invalid, unsupported};

#[cold]
pub(super) fn append(
    file: &Odt,
    edit: &mut Edit,
    parent: &PathArg<'_>,
    node: &NewNode<'_>,
    offset: usize,
    limits: &SemanticLimits,
) -> Result<Path<'static>> {
    if !(parent.path().steps().is_empty() || parent.to_string().eq_ignore_ascii_case("/numbering"))
        || !matches!(node.placement(), None | Some(Placement::End))
    {
        return Err(refusal(
            Code::UnsupportedCapability,
            "numbering definitions and instances are added under /numbering",
        ));
    }
    let mut groups: [Props<'_>; 9] = Default::default();
    let mut name = None;
    let mut kind = None;
    let mut format = None;
    let mut size = 0usize;
    for (k, v) in node.props() {
        let raw = k.as_str();
        size = size.saturating_add(v.as_text().map_or(0, str::len));
        bound(LimitKind::StagedBytes, size, limits.max_staged_bytes())?;
        let text = || {
            v.as_text()
                .filter(|s| !s.trim().is_empty())
                .ok_or_else(|| invalid(raw))
        };
        if raw.eq_ignore_ascii_case("type") {
            let value = spec::MULTI_LEVEL_TYPE
                .get(text()?)
                .ok_or_else(|| invalid(raw))?;
            if value == "hybridMultilevel" || kind.replace(value).is_some() {
                return Err(unsupported(raw));
            }
        } else if raw.eq_ignore_ascii_case("name") {
            let value = text()?;
            if !litchi_odt::body::ListLevelUpdate::valid_text(value) {
                return Err(invalid(raw));
            }
            if name.replace(value).is_some() {
                return Err(unsupported(raw));
            }
        } else {
            let i = if let Some(index) = LEVEL_SEEDS
                .iter()
                .position(|s| s.name.eq_ignore_ascii_case(raw))
            {
                index / 12
            } else if super::paragraph::matches_any(raw, "format text start indent") {
                if raw.eq_ignore_ascii_case("format") {
                    format = Some(levels::format(text()?, raw)?);
                }
                0
            } else {
                return Err(unsupported(raw));
            };
            groups[i].push(crate::Key::wire(raw), v.reborrow());
        }
    }
    let count = if kind == Some("singleLevel") {
        1
    } else {
        groups
            .iter()
            .rposition(|g| !g.is_empty())
            .filter(|n| *n > 0)
            .map_or(9, |n| n + 1)
    };
    let mut updates = Vec::with_capacity(count);
    for (i, props) in groups.iter().enumerate() {
        if i >= count {
            if let Some((k, _)) = props.iter().next() {
                return Err(unsupported(k.as_str()));
            }
        } else {
            updates.push(levels::parse(
                file,
                None,
                i as u16 + 1,
                props,
                Some(format.unwrap_or("1")),
            )?);
        }
    }
    let index = super::super::parts::body_list_count(file)? + offset;
    edit.add_list_style(index, name, &updates)
        .map_err(staging_error)?;
    Ok(Path::from_steps([
        Step::new("numbering"),
        Step::new("abstractNum").with(Predicate::Index(Position::new(index))),
    ]))
}

impl super::Node<'_> {
    // Only definitions the same seed parser accepts can enter a replay batch.
    pub(crate) fn list_seeds(
        &self,
        blank: litchi_odt::body::Body<'_>,
        limit: usize,
        originals: &mut Vec<u32>,
    ) -> Result<(Vec<Props<'static>>, bool)> {
        let mut definitions = Vec::new();
        let body = self.odt.body()?;
        let Some(parts) = body.list_definitions() else {
            return Ok((definitions, false));
        };
        let defaults = blank.list_definitions();
        let mut skipped = false;
        let mut left = 65536usize;
        'style: for list in parts.list_styles() {
            if definitions.len() >= limit || left == 0 {
                skipped = true;
                break;
            }
            if list.index() == 0
                && defaults
                    .and_then(|p| p.list_styles().next())
                    .is_some_and(|default| list.same_declaration(default))
            {
                continue;
            }
            let name = list.name();
            if name.as_ref().is_some_and(|n| body.implicit_list(n)) {
                continue;
            }
            let count = list.levels().len();
            if !(1..=9).contains(&count) {
                skipped = true;
                continue;
            }
            let mut props = Props::new();
            let key = crate::Key::wire;
            props.push(
                key("type"),
                if count == 1 {
                    "singleLevel"
                } else {
                    "multilevel"
                },
            );
            if let Some(name) = list
                .display_name()
                .or(name)
                .filter(|n| !n.trim().is_empty())
            {
                if let Some(rest) = left.checked_sub(64 + name.len()) {
                    left = rest;
                    props.push(key("name"), name.into_owned());
                } else {
                    skipped = true;
                }
            }
            for (i, level) in list.levels().enumerate() {
                if usize::from(level.level()) != i + 1
                    || level.kind() == litchi_odt::body::parts::ListLevelKind::Image
                {
                    skipped = true;
                    continue 'style;
                }
                let mut seeds = Props::with_capacity(6);
                let mut check = false;
                use crate::PropValue;
                use crate::node::Value;
                for (j, index) in [2, 3, 1, 6, 7, 4, 5, 8, 9, 10, 11, 12]
                    .into_iter()
                    .enumerate()
                {
                    if index == 8 && !level.has_label_format() {
                        break;
                    }
                    let Some(v) = super::super::parts::level_value(level, index) else {
                        continue;
                    };
                    // Charge the original setting even if the constructor
                    // supplies it by default. Keep scalar values typed.
                    left = left.saturating_sub(64);
                    let value = match v {
                        Value::Int(n) => {
                            left = left.saturating_sub(6);
                            if matches!((index, n), (1, 1) | (7, 360))
                                || index == 6 && n == 720 * (i as i64 + 1)
                            {
                                continue;
                            }
                            check |= match index {
                                1 => !(0..=32767).contains(&n),
                                6 => !(-31680..=31680).contains(&n),
                                _ => !(0..=31680).contains(&n),
                            };
                            PropValue::Int(n)
                        },
                        Value::Token(t) => {
                            left = left.saturating_sub(t.len());
                            if index == 5 && t == "tab" {
                                continue;
                            }
                            PropValue::from(t)
                        },
                        Value::Bool(flag) => PropValue::Bool(flag),
                        other => {
                            let text = match other {
                                Value::Text(v) => v.into_owned(),
                                v => v.to_string(),
                            };
                            left = left.saturating_sub(text.len());
                            check |= match index {
                                2 => levels::format(&text, "format").is_err(),
                                3 => {
                                    level.kind() != litchi_odt::body::parts::ListLevelKind::Number
                                        || i != 0
                                        || text.split_once("%1").is_none_or(|(pre, post)| {
                                            pre.contains('%')
                                                || post.contains('%')
                                                || post.starts_with(|c: char| c.is_ascii_digit())
                                        })
                                },
                                _ => true,
                            };
                            PropValue::from(text)
                        },
                    };
                    seeds.push(key(LEVEL_SEEDS[i * 12 + j].name), value);
                }
                if left == 0 {
                    skipped = true;
                    break 'style;
                }
                if check && levels::parse(self.odt, None, level.level(), &seeds, Some("1")).is_err()
                {
                    skipped = true;
                    continue 'style;
                }
                for (k, v) in seeds {
                    props.push(k, v);
                }
            }
            originals.push(list.index() as u32);
            definitions.push(props);
        }
        Ok((definitions, skipped))
    }
}
