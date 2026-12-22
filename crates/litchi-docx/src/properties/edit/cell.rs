use super::{
    Change, Children, Kind, Plan, Refusal, SpliceError, border_plan, field, shading_plan,
    single_value, splice, toggle,
};
use crate::properties::{Cell, parse_cell};

const EDGES: &[&str] = &[
    "top", "start", "left", "bottom", "end", "right", "insideH", "insideV", "tl2br", "tr2bl",
];

pub(crate) fn splice_cell(
    xml: &[u8],
    current: &Cell,
    target: &Cell,
    inherited: &[(Option<Vec<u8>>, Vec<u8>)],
) -> Result<Option<Vec<u8>>, SpliceError> {
    if current == target {
        return Ok(None);
    }
    let mut changes = Vec::new();
    field(
        &mut changes,
        "gridSpan",
        &current.grid_span,
        &target.grid_span,
        |span| Ok(single_value(Kind::Exact, span.to_string())),
    )?;
    if current.borders != target.borders {
        let old = current.borders.unwrap_or_default();
        let new = target.borders.unwrap_or_default();
        let mut sides = Vec::new();
        for (local, from, to) in [
            ("top", old.top, new.top),
            ("start", old.start, new.start),
            ("left", old.left, new.left),
            ("bottom", old.bottom, new.bottom),
            ("end", old.end, new.end),
            ("right", old.right, new.right),
            ("insideH", old.inside_horizontal, new.inside_horizontal),
            ("insideV", old.inside_vertical, new.inside_vertical),
            (
                "tl2br",
                old.top_left_to_bottom_right,
                new.top_left_to_bottom_right,
            ),
            (
                "tr2bl",
                old.top_right_to_bottom_left,
                new.top_right_to_bottom_left,
            ),
        ] {
            field(&mut sides, local, &from, &to, border_plan)?;
        }
        for side in &mut sides {
            side.holds = Some(&[]);
        }
        changes.push(Change {
            local: "tcBorders",
            plan: Some(Plan {
                attributes: Default::default(),
                children: Children::Container {
                    order: EDGES,
                    changes: sides,
                },
            }),
            holds: None,
        });
    }
    field(
        &mut changes,
        "shd",
        &current.shading,
        &target.shading,
        |s| Ok(shading_plan(s)),
    )?;
    toggle(&mut changes, "noWrap", current.no_wrap, target.no_wrap);
    toggle(&mut changes, "tcFitText", current.fit_text, target.fit_text);
    toggle(
        &mut changes,
        "hideMark",
        current.hide_mark,
        target.hide_mark,
    );
    for change in &mut changes {
        change.holds = Some(&[]);
    }
    let output = splice(
        xml,
        b"tc",
        "tcPr",
        super::layout::CELL_ORDER,
        &[
            b"tcBorders",
            b"gridSpan",
            b"shd",
            b"noWrap",
            b"tcFitText",
            b"hideMark",
        ],
        &[],
        &changes,
        inherited,
    )?;
    if parse_cell(&output, inherited)? != *target {
        return Err(Refusal::UnmodelledProperty.into());
    }
    Ok(Some(output))
}
