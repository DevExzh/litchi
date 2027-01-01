//! Unified writes of the element surface: slide comments (and,
//! as they land, table cells and hyperlinks).
//!
//! Every write resolves its targets against the read navigation, admits its
//! properties through the element's static registry, and stages one native
//! primary edit (`litchi_ppt::package::edit::Edit`), which owns record
//! placement, publication and read-back.

use litchi_core::{FileFormat, Position};
use litchi_ppt::comments::{CommentChange, DateTime, NewComment};
use litchi_ppt::text_edit::TextLanguage;

mod insert;
pub(super) use insert::{add_run, remove_text};

use super::super::Ppt;
use super::super::elements::Element;
use super::super::node::Node;
use super::super::spec::{CELL_WRITE_TABLE, COMMENT_WRITE_TABLE, CommentSetter, Kind};
use super::fonts::NewFonts;
use super::{
    WriteCommit, allocation, bound, finish_commit, master_from_emu, stage_structural,
    unsupported_target,
};
use crate::error::{Code, Error, Result};
use crate::placement::Placement;
use crate::props::Props;
use crate::registry::Operation;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::Scalar;

/// The assignments of one comment write.
#[derive(Default)]
struct CommentValues {
    text: Option<String>,
    author: Option<String>,
    initials: Option<String>,
    date: Option<DateTime>,
    x: Option<i32>,
    y: Option<i32>,
}

pub(super) fn invalid(message: &'static str) -> Error {
    Error::new(Code::InvalidValue, message).with_format(FileFormat::Ppt)
}

fn admit_comment(
    props: &Props<'_>,
    operation: Operation,
    limits: &SemanticLimits,
) -> Result<CommentValues> {
    let mut values = CommentValues::default();
    let mut assigned = 0_u32;
    let mut staged = 0_usize;
    for (key, value) in props.iter() {
        let (index, entry) = COMMENT_WRITE_TABLE.resolve(key.as_str()).map_err(|error| {
            error
                .with_format(FileFormat::Ppt)
                .with_property_wire(key.as_str().to_owned())
        })?;
        let bit = 1_u32 << index;
        if assigned & bit != 0 {
            return Err(Error::new(
                Code::InvalidArgument,
                "a PPT comment property was assigned more than once",
            )
            .with_format(FileFormat::Ppt)
            .with_property_wire(entry.spec.name));
        }
        assigned |= bit;
        entry
            .prepare(operation, value, |setter, scalar| {
                match (setter, scalar) {
                    (CommentSetter::X | CommentSetter::Y, Some(Scalar::Length(length))) => {
                        let master = master_from_emu(length.emu(), entry.spec.name)?;
                        let master = i32::try_from(master).map_err(|_error| {
                            invalid("the PPT comment anchor is outside the native range")
                                .with_property_wire(entry.spec.name)
                        })?;
                        if matches!(setter, CommentSetter::X) {
                            values.x = Some(master);
                        } else {
                            values.y = Some(master);
                        }
                    },
                    (CommentSetter::Date, Some(Scalar::Text(text))) => {
                        values.date = Some(DateTime::parse(text).ok_or_else(|| {
                            invalid("a PPT comment date is YYYY-MM-DD[THH:MM[:SS[.fff]]]")
                                .with_property_wire("date")
                                .with_suggestion("for example 2026-10-17T09:30:00")
                        })?);
                    },
                    (setter, Some(Scalar::Text(text))) => {
                        staged = staged.saturating_add(text.len());
                        bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
                        let mut owned = String::new();
                        owned
                            .try_reserve_exact(text.len())
                            .map_err(|source| allocation(source, "PPT comment text"))?;
                        owned.push_str(text);
                        match setter {
                            CommentSetter::Text => values.text = Some(owned),
                            CommentSetter::Author => values.author = Some(owned),
                            CommentSetter::Initials => values.initials = Some(owned),
                            CommentSetter::Date | CommentSetter::X | CommentSetter::Y => {
                                unreachable!("typed comment setters are matched above")
                            },
                        }
                    },
                    _ => unreachable!("PPT comment coercion returned an unexpected scalar"),
                }
                Ok(())
            })
            .map_err(|error| error.with_format(FileFormat::Ppt))?;
    }
    Ok(values)
}

/// The native target of one comment node.
fn comment_target(node: &Node<'_>) -> Result<(Position, Position)> {
    match node.element_item() {
        Some(Element::Comment { slide, index, .. }) => {
            Ok((Position::new(*slide), Position::new(*index)))
        },
        _ => Err(
            Error::new(Code::InternalError, "PPT comment target lost its comment")
                .with_format(FileFormat::Ppt),
        ),
    }
}

/// One admitted native operation. Resolving all target-specific values first
/// lets the caller check the complete request before eliding equal properties.
#[derive(Debug, Clone)]
pub(super) enum Action {
    Order(super::NativeTarget, Position),
    Connect(super::NativeTarget, litchi_ppt::slide_order::Attachment),
    Table(
        super::table::Address,
        litchi_ppt::slide_order::TableChange,
        &'static str,
    ),
    Comment(Position, Position, CommentChange),
    CellText(super::NativeTarget, Position, Position, String),
    CellRun(Box<super::table::CellRun>),
    CellStyle(
        super::NativeTarget,
        Position,
        Position,
        std::ops::Range<usize>,
        litchi_ppt::text_edit::TextStyle,
    ),
    Size(
        super::table::Address,
        litchi_ppt::slide_order::DrawingChange,
    ),
    CellDrawing(
        super::NativeTarget,
        Position,
        Position,
        Vec<litchi_ppt::slide_order::DrawingChange>,
    ),
    Language(super::NativeTarget, std::ops::Range<usize>, TextLanguage),
    Link(LinkOwner, Option<litchi_ppt::hyperlink::Click>),
    Run(
        super::NativeTarget,
        std::ops::Range<usize>,
        litchi_ppt::text_edit::TextStyle,
        Option<String>,
    ),
}

impl Action {
    pub(super) fn stage(
        self,
        edit: &mut litchi_ppt::package::edit::Edit,
    ) -> std::result::Result<(), litchi_ppt::package::edit::Error> {
        match self {
            Self::Comment(slide, comment, change) => edit.set_comment(slide, comment, &change),
            Self::Connect(target, line) => super::connector::stage(&line, edit, target),
            Self::Order(target, position) => edit.set_shape_order(target, position),
            Self::Table(target, change, _) => {
                edit.change_table_at(target.root, target.members(), change, None, &[])
            },
            Self::CellRun(run) => {
                edit.set_table_run(run.table.root, run.table.members(), run.cell, &run.change)
            },
            Self::CellText(target, row, col, text) => {
                edit.set_table_cell_text(target, row, col, &text)
            },
            Self::CellStyle(target, row, col, range, style) => {
                edit.set_text_style(target, Some((row, col)), range, &style)
            },
            Self::Size(target, change) => {
                if target.members().is_empty() {
                    edit.set_drawing(target.root, None, &[change])
                } else {
                    edit.set_group_member(target.root, target.members(), &[change], None)
                }
            },
            Self::CellDrawing(target, row, col, changes) => {
                edit.set_drawing(target, Some((row, col)), &changes)
            },
            Self::Language(target, range, language) => {
                edit.set_text_language(target, range, language)
            },
            Self::Link(owner, click) => owner.stage(edit, click.as_ref()),
            Self::Run(target, range, style, Some(text)) => {
                edit.replace_run(target, range, &text, &style)
            },
            Self::Run(target, range, style, None) => {
                edit.set_text_style(target, None, range, &style)
            },
        }
    }
}

/// Set the text or anchor of every selected comment in one native edit.
fn plan_comments(
    nodes: &[Node<'_>],
    assignments: &super::Assignments<'_>,
    limits: &SemanticLimits,
) -> Result<Vec<super::Plan>> {
    let mut targets = Vec::with_capacity(nodes.len());
    for (i, node) in nodes.iter().enumerate() {
        let values = admit_comment(&assignments.at(i), Operation::Set, limits)?;
        targets.push((
            comment_target(node)?,
            CommentChange {
                text: values.text,
                x: values.x,
                y: values.y,
            },
        ));
    }
    targets.sort_by_key(|t| t.0);
    Ok(targets
        .into_iter()
        .map(|((s, c), change)| super::Plan::Element(Action::Comment(s, c, change)))
        .collect())
}

/// Remove every selected comment in one native edit, last first so each
/// position still names the comment the caller selected.
pub(super) fn remove_comments(
    file: &Ppt,
    nodes: &[Node<'_>],
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let mut targets = nodes
        .iter()
        .map(comment_target)
        .collect::<Result<Vec<_>>>()?;
    targets.sort_unstable_by(|left, right| right.cmp(left));
    let native = stage_structural(file, targets.len(), limits, |edit| {
        for (slide, comment) in targets {
            edit.remove_comment(slide, comment)?;
        }
        Ok(())
    })?;
    file.check_source()?;
    finish_commit(file, native, limits)
}

/// Append one comment under a slide, as the PPTX `add comment` verb does:
/// `author` is required; `initials` default to the author's word initials,
/// `x`/`y` to the slide origin; `date` is never taken from the clock.
pub(super) fn add_comment(
    file: &Ppt,
    parent: &Node<'_>,
    node: &crate::NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    if parent.element() != Kind::Slide {
        return Err(
            Error::new(Code::UnsupportedType, "PPT comments require a slide parent")
                .with_format(FileFormat::Ppt),
        );
    }
    if !matches!(node.placement(), None | Some(Placement::End)) {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "PPT comment insertion supports end placement",
        )
        .with_format(FileFormat::Ppt)
        .with_suggestion("omit placement or use Placement::End"));
    }
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    let values = admit_comment(node.props(), Operation::Add, limits)?;
    let author = values.author.ok_or_else(|| {
        Error::new(Code::MissingProperty, "a PPT comment requires an author")
            .with_format(FileFormat::Ppt)
            .with_property_wire("author")
    })?;
    let initials = values.initials.unwrap_or_else(|| {
        author
            .split_whitespace()
            .filter_map(|word| word.chars().next())
            .collect()
    });
    let comment = NewComment {
        author,
        initials,
        text: values.text.unwrap_or_default(),
        date: values.date,
        x: values.x.unwrap_or(0),
        y: values.y.unwrap_or(0),
    };
    let slide = parent.slide_position().ok_or_else(|| {
        Error::new(Code::InternalError, "PPT slide parent has no position")
            .with_format(FileFormat::Ppt)
    })?;
    let mut position = Position::new(0);
    let native = stage_structural(file, 1, limits, |edit| {
        position = edit.add_comment(Position::new(slide), &comment)?;
        Ok(())
    })?;
    file.check_source()?;
    let commit = finish_commit(file, native, limits)?;
    Ok((
        commit,
        crate::path::Path::from_steps([
            crate::path::Step::new("slide")
                .with(crate::path::Predicate::Index(Position::new(slide))),
            crate::path::Step::new("comment").with(crate::path::Predicate::Index(position)),
        ]),
    ))
}

/// Row c1 through c20 select existing cells. Resolve all positions before
/// staging any text, so a shorter row or covered cell fails the entire call.
fn plan_rows(
    nodes: &[Node<'_>],
    assignments: &super::Assignments<'_>,
    limits: &SemanticLimits,
) -> Result<Vec<super::Plan>> {
    let mut staged = 0usize;
    let mut targets = Vec::new();
    for (i, node) in nodes.iter().enumerate() {
        // The registry has only c1 through c20. Index the assignments
        // directly so they stage in cell order independent of key order.
        let mut columns = [const { None }; 20];
        let mut size = None;
        let row = node.element() == Kind::Row;
        let props = assignments.at(i);
        for (key, value) in props.iter() {
            let (_, entry) = if row {
                super::super::spec::ROW_WRITE_TABLE.resolve(key.as_str())
            } else {
                super::super::spec::COLUMN_WRITE_TABLE.resolve(key.as_str())
            }
            .map_err(|e| e.with_format(FileFormat::Ppt))?;
            entry
                .prepare(Operation::Set, value, |col, scalar| {
                    if let Some(Scalar::Length(len)) = scalar {
                        let n = master_from_emu(len.emu(), entry.spec.name)?;
                        if n <= 0 || size.replace(n).is_some() {
                            return Err(invalid("expected one positive table dimension"));
                        }
                        return Ok(());
                    }
                    let Some(Scalar::Text(text)) = scalar else {
                        return Err(invalid("a row cell needs text"));
                    };
                    staged = staged.saturating_add(text.len());
                    bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
                    if columns[col]
                        .replace((key.as_str(), text.to_owned()))
                        .is_some()
                    {
                        return Err(invalid("a row cell was assigned twice"));
                    }
                    Ok(())
                })
                .map_err(|e| e.with_format(FileFormat::Ppt))?;
        }
        let target = super::table::target(node)?;
        if let Some(n) = size {
            use litchi_ppt::slide_order::DrawingChange;
            let n = i32::try_from(n).map_err(|_| invalid("table dimension is too large"))?;
            let n = super::table::local_size(node, row, n)?;
            let change = match node.element_item() {
                Some(Element::Row { row, .. }) => DrawingChange::ResizeRow(Position::new(*row), n),
                Some(Element::Column { column, .. }) => {
                    DrawingChange::ResizeColumn(Position::new(*column), n)
                },
                _ => return Err(unsupported_target("select a table row or column")),
            };
            targets.push(super::Plan::Element(Action::Size(target.clone(), change)));
        }
        let Some(Element::Row { row, .. }) = node.element_item() else {
            continue;
        };
        let table = super::super::elements::table(node)?;
        for (col, assignment) in columns.into_iter().enumerate() {
            let Some((key, text)) = assignment else {
                continue;
            };
            if table.cell_shape_id(*row, col).is_none() {
                return Err(covered_cell(table, *row, col, Code::UnsupportedProperty)
                    .with_property_wire(key));
            }
            if !target.members().is_empty() {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "ungroup the table before changing existing cell text",
                )
                .with_format(FileFormat::Ppt)
                .with_property_wire(key));
            }
            let text = super::table::cell_text(text, table.cell(*row, col));
            targets.push(super::Plan::Element(Action::CellText(
                target.root,
                Position::new(*row),
                Position::new(col),
                text,
            )));
        }
    }
    let count = targets.len();
    bound(
        LimitKind::ExpandedTargets,
        count,
        limits.max_expanded_targets(),
    )?;
    Ok(targets)
}

fn covered_cell(
    table: &litchi_ppt::shapes::shape_enum::TableShape,
    row: usize,
    col: usize,
    code: Code,
) -> Error {
    let Some((r, c, ..)) = table
        .merged_cells()
        .find(|&(r, c, w, h)| (r..r + h).contains(&row) && (c..c + w).contains(&col))
    else {
        return unsupported_target("the requested cell is absent");
    };
    Error::new(
        code,
        format!(
            "a merged cell covers this position. Edit tr[{}]/tc[{}]",
            r + 1,
            c + 1
        ),
    )
    .with_format(FileFormat::Ppt)
}

/// Set the text of every selected table cell in one native edit.
fn plan_cells(
    nodes: &[Node<'_>],
    assignments: &super::Assignments<'_>,
    limits: &SemanticLimits,
    fonts: &mut NewFonts,
) -> Result<Vec<super::Plan>> {
    for node in nodes {
        if let Some(Element::Cell { row, column, .. }) = node.element_item() {
            let table = super::super::elements::table(node)?;
            if table.cell_shape_id(*row, *column).is_none() {
                return Err(covered_cell(
                    table,
                    *row,
                    *column,
                    Code::UnsupportedCapability,
                ));
            }
        }
    }
    if assignments
        .props
        .iter()
        .any(|(k, _)| k.eq_ignore_ascii_case("colspan") || k.eq_ignore_ascii_case("rowspan"))
    {
        return super::table::merge(nodes, assignments.props);
    }
    let mut targets = Vec::with_capacity(nodes.len());
    let mut staged = 0usize;
    for (i, node) in nodes.iter().enumerate() {
        let props = assignments.at(i);
        if let Some((key, _)) = props.iter().find(|(k, _)| !k.eq_ignore_ascii_case("text"))
            && super::super::elements::table(node)?.has_hidden_edges()
        {
            // Validate each value before reporting a layout restriction.
            // There is no character range to assign on this path, so a
            // text replacement can still run when formatting is skipped.
            let (ordinary, ..) =
                body_values(node.file(), &[], Operation::Set, &props, limits, fonts)?;
            if !ordinary.is_empty() {
                super::admit_shape_props_from_table(&ordinary, &CELL_WRITE_TABLE, limits)?;
            }
            return Err(super::table::hidden_appearance(key.as_str()));
        }
        let formats = body_formats(
            std::slice::from_ref(node),
            &props,
            limits,
            &mut targets,
            fonts,
        )?;
        let (ordinary, spans) = formats
            .as_ref()
            .map_or((&props, &[][..]), |(rest, spans)| (rest, spans.as_slice()));
        let values = if ordinary.is_empty() {
            super::ShapeValues::default()
        } else {
            super::admit_shape_props_from_table(ordinary, &CELL_WRITE_TABLE, limits)?
        };
        staged = staged
            .saturating_add(values.charge())
            .saturating_add(size_of_val(spans));
        bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
        let (Some(target), Some(Element::Cell { row, column, .. })) =
            (node.native_shape_target(), node.element_item())
        else {
            return Err(unsupported_target(
                "set ungroup=true on the enclosing group before changing this member",
            ));
        };
        let row = Position::new(*row);
        let column = Position::new(*column);
        if let Some((_, start, len, format)) = spans.first() {
            targets.push(super::Plan::Element(Action::CellStyle(
                target,
                row,
                column,
                *start..*start + *len,
                *format,
            )));
        }
        if let Some(text) = values.text {
            let current = super::super::elements::table(node)?.cell(row.get(), column.get());
            targets.push(super::Plan::Element(Action::CellText(
                target,
                row,
                column,
                super::table::cell_text(text, current),
            )));
        }
        if !values.drawing.is_empty() {
            targets.push(super::Plan::Element(Action::CellDrawing(
                target,
                row,
                column,
                values.drawing,
            )));
        }
    }
    Ok(targets)
}

const NAMED_JUMPS: [(&str, litchi_ppt::hyperlink::InteractionJump); 5] = [
    (
        "firstslide",
        litchi_ppt::hyperlink::InteractionJump::FirstSlide,
    ),
    (
        "lastslide",
        litchi_ppt::hyperlink::InteractionJump::LastSlide,
    ),
    (
        "nextslide",
        litchi_ppt::hyperlink::InteractionJump::NextSlide,
    ),
    (
        "previousslide",
        litchi_ppt::hyperlink::InteractionJump::PreviousSlide,
    ),
    ("endshow", litchi_ppt::hyperlink::InteractionJump::EndShow),
];

/// The `link` text that sets this target in a deck with `slides` slides.
pub(crate) fn replayed_link(
    target: &litchi_ppt::hyperlink::Target,
    slides: usize,
) -> Option<String> {
    let text = crate::format::ppt::elements::link_text(target);
    match parse_link(&text, slides) {
        Ok(Some(parsed)) if parsed == *target => Some(text.into_owned()),
        _ => None,
    }
}

/// Parse the PPTX `link` vocabulary; `None` removes.
fn parse_link(value: &str, slides: usize) -> Result<Option<litchi_ppt::hyperlink::Target>> {
    use litchi_ppt::hyperlink::Target;

    let value = value.trim();
    if value.is_empty() || value.eq_ignore_ascii_case("none") {
        return Ok(None);
    }
    let lower = value.to_ascii_lowercase();
    let named = lower
        .strip_prefix("ppaction://hlinkshowjump?jump=")
        .unwrap_or(&lower);
    if let Some((_, jump)) = NAMED_JUMPS.iter().find(|(name, _)| *name == named) {
        return Ok(Some(Target::Jump(*jump)));
    }
    if let Some(number) = lower
        .strip_prefix("slide[")
        .and_then(|rest| rest.strip_suffix(']'))
    {
        let number: usize = number
            .parse()
            .map_err(|_error| invalid("a slide jump is slide[N]").with_property_wire("link"))?;
        if number == 0 || number > slides {
            return Err(Error::new(
                Code::OutOfRange,
                "the slide-jump target is past the last slide",
            )
            .with_format(FileFormat::Ppt)
            .with_property_wire("link")
            .with_suggestion("add the slide first, then set the link"));
        }
        return Ok(Some(Target::Slide(Position::new(number - 1))));
    }
    // OfficeCLI's scheme allow-list: refuse scripting and data schemes.
    let scheme = lower.split_once(':').map(|(scheme, _)| scheme);
    if matches!(
        scheme,
        Some("javascript" | "vbscript" | "data" | "file" | "jar")
    ) {
        return Err(invalid("the hyperlink scheme is not allowed")
            .with_property_wire("link")
            .with_suggestion(
                "use an http(s), mailto or relative target, slide[N], or a named action",
            ));
    }
    if lower.starts_with("ppaction://") {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "PPT hyperlinks support URL, slide and named slide-show jump targets",
        )
        .with_format(FileFormat::Ppt)
        .with_property_wire("link"));
    }
    if value.contains('\0') {
        return Err(invalid("a hyperlink holds no NUL character").with_property_wire("link"));
    }
    Ok(Some(Target::Url(value.to_owned())))
}

/// The admitted `link` and `tooltip` of a hyperlink add or set.
pub(super) struct LinkAssignment {
    pub(super) link: Option<Option<litchi_ppt::hyperlink::Target>>,
    pub(super) tooltip: Option<Option<String>>,
}

pub(super) fn admit_link(
    props: &Props<'_>,
    operation: Operation,
    slides: usize,
    limits: &SemanticLimits,
) -> Result<LinkAssignment> {
    use super::super::spec::{HYPERLINK_WRITE_TABLE, HyperlinkSetter};

    let mut out = LinkAssignment {
        link: None,
        tooltip: None,
    };
    let mut staged = 0_usize;
    for (key, value) in props.iter() {
        let (_, entry) = HYPERLINK_WRITE_TABLE
            .resolve(key.as_str())
            .map_err(|error| {
                error
                    .with_format(FileFormat::Ppt)
                    .with_property_wire(key.as_str().to_owned())
            })?;
        entry
            .prepare(operation, value, |setter, scalar| {
                let text = match scalar {
                    Some(Scalar::Text(text)) => text,
                    _ => "",
                };
                staged = staged.saturating_add(text.len());
                bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
                let duplicate = match setter {
                    HyperlinkSetter::Link => out.link.replace(parse_link(text, slides)?).is_some(),
                    HyperlinkSetter::Tooltip => {
                        if text.contains('\0') {
                            return Err(invalid("a tooltip holds no NUL character"));
                        }
                        out.tooltip
                            .replace((!text.is_empty()).then(|| text.to_owned()))
                            .is_some()
                    },
                };
                if duplicate {
                    return Err(Error::new(
                        Code::InvalidArgument,
                        "a hyperlink property was assigned more than once",
                    ));
                }
                Ok(())
            })
            .map_err(|error| {
                error
                    .with_format(FileFormat::Ppt)
                    .with_property_wire(key.as_str())
            })?;
    }
    Ok(out)
}

/// What one hyperlink write targets: a shape's click, or a click over a
/// UTF-16 range of its text.
#[derive(Debug, Clone, Copy)]
pub(super) struct LinkOwner {
    target: litchi_ppt::text_edit::Target,
    range: Option<(usize, usize)>,
}

impl LinkOwner {
    fn stage(
        self,
        edit: &mut litchi_ppt::package::edit::Edit,
        click: Option<&litchi_ppt::hyperlink::Click>,
    ) -> std::result::Result<(), litchi_ppt::package::edit::Error> {
        match self.range {
            None => edit.set_shape_hyperlink(self.target, click),
            Some((start, end)) => edit.set_text_hyperlink(self.target, start, end - start, click),
        }
    }
}

/// The native owner of one hyperlink node, or of a shape or run parent.
fn link_owner(node: &Node<'_>) -> Result<LinkOwner> {
    let target = node.native_shape_target().ok_or_else(|| {
        unsupported_target("set ungroup=true on the enclosing group before changing this member")
    })?;
    let range = match node.element_item() {
        Some(Element::Hyperlink { run, .. }) => *run,
        Some(Element::Run { piece, .. }) => Some((piece.start, piece.end)),
        _ => None,
    };
    Ok(LinkOwner { target, range })
}

/// Write `click` (`None` removes) on every owner in one native edit.
fn write_links(
    file: &Ppt,
    owners: Vec<(LinkOwner, Option<litchi_ppt::hyperlink::Click>)>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let native = stage_structural(file, owners.len(), limits, |edit| {
        for (owner, click) in &owners {
            owner.stage(edit, click.as_ref())?;
        }
        Ok(())
    })?;
    file.check_source()?;
    finish_commit(file, native, limits)
}

/// Set `link` and/or `tooltip` of every selected hyperlink: `link=none`
/// removes, a tooltip-only set keeps the target.
fn plan_hyperlinks(
    file: &Ppt,
    nodes: &[Node<'_>],
    assignments: &super::Assignments<'_>,
    limits: &SemanticLimits,
) -> Result<Vec<super::Plan>> {
    let mut owners = Vec::with_capacity(nodes.len());
    for (i, node) in nodes.iter().enumerate() {
        let assignment = admit_link(
            &assignments.at(i),
            Operation::Set,
            file.slide_count()?,
            limits,
        )?;
        let mut owner = link_owner(node)?;
        let current = match node.element_item() {
            Some(Element::Hyperlink { click, .. }) => Some(click.as_ref().clone()),
            Some(Element::Run { piece, body, .. }) => {
                if let Some(((start, end), click)) =
                    super::super::elements::run_action(node, super::super::nav::Links::Explicit)?
                {
                    if !piece.owns_link(body, start, end) {
                        return Err(unsupported_target(
                            "the text hyperlink spans a different run range",
                        ));
                    }
                    owner.range = Some((start, end));
                    Some(click)
                } else {
                    None
                }
            },
            _ => super::super::elements::shape_action(node)?,
        };
        let click = match &assignment.link {
            Some(None) if matches!(assignment.tooltip, Some(Some(_))) => {
                return Err(invalid("cannot remove a link and set its tooltip"));
            },
            Some(None) => None,
            Some(Some(target)) => Some(litchi_ppt::hyperlink::Click {
                target: target.clone(),
                tooltip: assignment
                    .tooltip
                    .clone()
                    .unwrap_or_else(|| current.and_then(|c| c.tooltip)),
            }),
            None => {
                let mut click = current
                    .and_then(litchi_ppt::hyperlink::ClickAction::resolved)
                    .ok_or_else(|| invalid("a tooltip requires an existing hyperlink"))?;
                if let Some(tip) = &assignment.tooltip {
                    click.tooltip = tip.clone();
                }
                Some(click)
            },
        };
        owners.push(super::Plan::Element(Action::Link(owner, click)));
    }
    Ok(owners)
}

/// Remove every selected hyperlink.
pub(super) fn remove_hyperlinks(
    file: &Ppt,
    nodes: &[Node<'_>],
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let owners = nodes
        .iter()
        .map(|node| link_owner(node).map(|target| (target, None)))
        .collect::<Result<Vec<_>>>()?;
    write_links(file, owners, limits)
}

/// `add(shape, hyperlink, {link, tooltip})`: attach a shape's click link.
pub(super) fn add_hyperlink(
    file: &Ppt,
    parent: &Node<'_>,
    node: &crate::NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    let shape_parent = parent.element() == Kind::Shape && parent.element_item().is_none();
    if !shape_parent && parent.element() != Kind::Run {
        return Err(Error::new(
            Code::UnsupportedType,
            "a PPT hyperlink requires a shape or run parent",
        )
        .with_format(FileFormat::Ppt));
    }
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    let assignment = admit_link(node.props(), Operation::Add, file.slide_count()?, limits)?;
    let Some(Some(target)) = assignment.link else {
        return Err(
            Error::new(Code::MissingProperty, "a PPT hyperlink needs its target")
                .with_format(FileFormat::Ppt)
                .with_property_wire("link")
                .with_suggestion("link=https://example.com"),
        );
    };
    let click = litchi_ppt::hyperlink::Click {
        target,
        tooltip: assignment.tooltip.flatten(),
    };
    let commit = write_links(file, vec![(link_owner(parent)?, Some(click))], limits)?;
    let text = format!("{}/hyperlink", crate::node::Project::path(parent));
    let path = crate::path::Path::parse(&text)
        .map(crate::path::Path::into_owned)
        .map_err(|_error| {
            Error::new(Code::InternalError, "the hyperlink path does not parse")
                .with_format(FileFormat::Ppt)
        })?;
    Ok((commit, path))
}

struct RunValues {
    language: Option<TextLanguage>,
    style: litchi_ppt::text_edit::TextStyle,
    text: Option<String>,
    script: Option<Script>,
}

struct Script {
    subscript: bool,
    enabled: bool,
}

impl RunValues {
    fn style_at(&self, current: i16) -> litchi_ppt::text_edit::TextStyle {
        let mut style = self.style;
        if let Some(script) = &self.script {
            let active = if script.subscript {
                current < 0
            } else {
                current > 0
            };
            if active != script.enabled {
                style.baseline = Some(if !script.enabled {
                    0
                } else if script.subscript {
                    -25
                } else {
                    30
                });
            }
        }
        style
    }
}

fn admit_run(
    op: Operation,
    cell_run: bool,
    file: &Ppt,
    props: &Props<'_>,
    limits: &SemanticLimits,
    fonts: &mut NewFonts,
) -> Result<RunValues> {
    use super::super::spec::{RUN_WRITE_TABLE, RunSetter};
    let unsupported = |reason| Error::new(Code::UnsupportedProperty, reason);
    let mut style = litchi_ppt::text_edit::TextStyle::default();
    let format = &mut style.character;
    let mut script = None;
    let mut language = None;
    let mut text = None;
    let mut assigned = 0_u32;
    for (key, value) in props.iter() {
        let (index, entry) = RUN_WRITE_TABLE
            .resolve(key.as_str())
            .map_err(|error| super::text::property_error(key.as_str(), error))?;
        let bit = 1_u32 << index;
        if assigned & bit != 0 {
            return Err(Error::new(
                Code::InvalidArgument,
                "a PPT run property was assigned more than once",
            )
            .with_format(FileFormat::Ppt)
            .with_property_wire(entry.spec.name));
        }
        assigned |= bit;
        // Validate against the shared vocabulary before narrowing a valid
        // request to the single bit available in a binary character style.
        let mut entry = *entry;
        if entry.spec.name == "underline" {
            entry.spec.ty =
                crate::value::ValueType::Token(&crate::format::presentation_values::UNDERLINE);
        }
        entry
            .prepare(op, value, |setter, scalar| {
                match (setter, scalar) {
                    (RunSetter::Language, Some(Scalar::Text(tag))) => {
                        language = Some(TextLanguage::from_tag(tag).ok_or_else(|| {
                            if tag.trim().is_empty()
                                || tag.len() > 1024
                                || litchi_core::metadata::keywords::Lang::new(tag).is_err()
                            {
                                invalid("invalid proofing language tag")
                            } else {
                                unsupported(
                                    "no matching Windows language identifier for this PPT language",
                                )
                            }
                            .with_suggestion("for example en-US or ja-JP")
                        })?);
                    },
                    (RunSetter::Font, Some(Scalar::Text(name))) => {
                        if (cell_run || matches!(op, Operation::Add))
                            && name.len() <= 1024
                            && !name.contains(char::is_control)
                            && name.encode_utf16().count() > 31
                        {
                            return Err(unsupported(
                                "PPT typefaces are limited to 31 UTF-16 units",
                            ));
                        }
                        let index = fonts.index(file, name)?;
                        let slot = if entry.spec.name == "font.ea" {
                            &mut style.east_asian_font
                        } else {
                            &mut style.font
                        };
                        if slot.replace(index).is_some() {
                            return Err(invalid("the script typeface conflicts with font"));
                        }
                    },
                    (RunSetter::Baseline, Some(value)) => {
                        if script.is_some() || style.baseline.is_some() {
                            return Err(unsupported("conflicting PowerPoint property assignments"));
                        }
                        let n = match value {
                            Scalar::Text(s) => {
                                let value = s.trim();
                                let number = value.strip_suffix('%').unwrap_or(value);
                                let n = crate::value::parse_number(number)
                                    .ok()
                                    .filter(|n| n.abs() <= 100.0);
                                if matches!(value, "super" | "sub" | "none" | "false")
                                    || n.is_some_and(|n| n.fract() != 0.0)
                                {
                                    return Err(unsupported(
                                        "PPT baseline requires a whole percentage",
                                    ));
                                }
                                n.ok_or_else(|| {
                                    invalid(
                                        "baseline is an integral percentage between -100 and 100",
                                    )
                                })? as i16
                            },
                            Scalar::Bool(enabled) => {
                                script = Some(Script {
                                    subscript: entry.spec.name == "subscript",
                                    enabled,
                                });
                                return Ok(());
                            },
                            _ => {
                                return Err(invalid(
                                    "baseline is an integral percentage between -100 and 100",
                                ));
                            },
                        };
                        style.baseline = Some(n);
                    },
                    (RunSetter::Text, scalar) => {
                        let value = match scalar {
                            Some(Scalar::Text(value)) => value,
                            _ => "",
                        };
                        bound(
                            LimitKind::StagedBytes,
                            value.len(),
                            limits.max_staged_bytes(),
                        )?;
                        text = Some(value.to_owned());
                    },
                    (RunSetter::Bold, Some(Scalar::Bool(value))) => format.bold = Some(value),
                    (RunSetter::Italic, Some(Scalar::Bool(value))) => format.italic = Some(value),
                    (RunSetter::Underline, Some(Scalar::Token(value))) => {
                        format.underline = Some(match value {
                            "single" => true,
                            "none" => false,
                            _ => {
                                return Err(unsupported(
                                    "PPT supports only single underline or none",
                                ));
                            },
                        });
                    },
                    (RunSetter::Size, Some(Scalar::Length(length))) => {
                        let points = length.points();
                        if (cell_run || matches!(op, Operation::Add)) && points.fract() != 0.0 {
                            return Err(unsupported(
                                "a PPT run size must be a whole number of points",
                            ));
                        }
                        if !(1.0..=4000.0).contains(&points) || points.fract() != 0.0 {
                            return Err(invalid(
                                "a PPT run size is a whole number of points from 1 to 4000",
                            ));
                        }
                        // In range by the check above.
                        format.size = Some(points as u16);
                    },
                    (RunSetter::Color, Some(Scalar::Color(color))) => match color.base() {
                        crate::value::Base::Rgb(rgba)
                            if rgba.alpha() == 255 && color.transforms().is_empty() =>
                        {
                            format.color = Some([rgba.red(), rgba.green(), rgba.blue()]);
                        },
                        _ => {
                            if cell_run || matches!(op, Operation::Add) {
                                return Err(unsupported("a PPT run color is an opaque RGB color"));
                            }
                            return Err(invalid("a PPT run color is an opaque RGB color")
                                .with_suggestion("for example 1F4E79"));
                        },
                    },
                    _ => unreachable!("PPT run coercion returned an unexpected scalar"),
                }
                Ok(())
            })
            .map_err(|error| {
                error
                    .with_format(FileFormat::Ppt)
                    .with_property_wire(key.as_str())
            })?;
    }
    if text.as_deref() == Some("")
        && (language.is_some() || script.is_some() || style != Default::default())
    {
        return Err(invalid(
            "cannot apply run formatting to an empty replacement",
        ));
    }
    Ok(RunValues {
        language,
        style,
        text,
        script,
    })
}

fn spacing(text: &str) -> Result<i16> {
    let error =
        || invalid("PPT spacing requires a whole percentage or a length in eighths of a point");
    if let Some(percent) = text.strip_suffix('%') {
        let n = crate::value::parse_integer(percent).map_err(|_| error())?;
        return (0..=13200)
            .contains(&n)
            .then_some(n as i16)
            .ok_or_else(error);
    }
    let length = crate::value::Length::parse(text).map_err(|_| error())?;
    let eighths = length.points() * 8.0;
    let n = eighths.round();
    if !(0.0..=32768.0).contains(&n) || (eighths - n).abs() > 0.0004 {
        return Err(error());
    }
    Ok((-n) as i16)
}

fn paragraph_value(
    pf: &mut litchi_ppt::text_edit::ParagraphFormat,
    key: &str,
    v: Option<Scalar<'_>>,
) -> Result<()> {
    use litchi_ppt::text_run::{ParagraphAlignment as A, ParagraphTextDirection as D};
    match (key, v) {
        ("align", Some(Scalar::Token(t))) => {
            pf.alignment = Some(match t {
                "left" => A::Left,
                "center" => A::Center,
                "right" => A::Right,
                "justify" => A::Justify,
                "justLow" => A::JustifyLow,
                "dist" => A::Distributed,
                "thaiDist" => A::ThaiDistributed,
                _ => return Err(invalid("invalid paragraph alignment")),
            })
        },
        ("direction", Some(Scalar::Token(t))) => {
            pf.direction = Some(if t == "rtl" {
                D::RightToLeft
            } else {
                D::LeftToRight
            })
        },
        ("level", Some(Scalar::Int(n))) if (0..=4).contains(&n) => pf.level = Some(n as u16),
        ("lineSpacing", Some(Scalar::Text(s))) => pf.line = Some(spacing(s)?),
        ("spaceBefore", Some(Scalar::Text(s))) => pf.before = Some(spacing(s)?),
        ("spaceAfter", Some(Scalar::Text(s))) => pf.after = Some(spacing(s)?),
        ("list", Some(Scalar::Text(s))) => {
            pf.bullet = Some(match s {
                "none" => None,
                "bullet" => Some('•'),
                "dash" => Some('–'),
                "arrow" => Some('▶'),
                "check" => Some('✓'),
                "star" => Some('★'),
                _ if s.encode_utf16().count() == 1 => s.chars().next(),
                _ => {
                    return Err(invalid(
                        "supply a single bullet character, bullet, dash, arrow, check, star or none",
                    ));
                },
            })
        },
        _ => return Err(invalid("invalid PPT paragraph format")),
    }
    Ok(())
}

pub(super) type FormatSpan = (
    litchi_ppt::text_edit::Target,
    usize,
    usize,
    litchi_ppt::text_edit::TextStyle,
);

pub(super) fn body_values<'a>(
    file: &Ppt,
    nodes: &[Node<'_>],
    operation: Operation,
    props: &'a Props<'_>,
    limits: &SemanticLimits,
    fonts: &mut NewFonts,
) -> Result<(
    Props<'a>,
    litchi_ppt::text_edit::TextStyle,
    Option<TextLanguage>,
)> {
    let mut rest = Props::new();
    let mut character = Props::new();
    let mut pf = litchi_ppt::text_edit::ParagraphFormat::default();
    let mut assigned = 0u32;
    for (key, value) in props.iter() {
        if super::super::spec::is_character_key(key.as_str()) {
            if nodes.iter().any(|node| {
                !node
                    .property_kind()
                    .spec()
                    .props
                    .iter()
                    .any(|p| p.name.eq_ignore_ascii_case(key.as_str()))
            }) {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "this text format is not available on the selected element",
                )
                .with_format(FileFormat::Ppt)
                .with_property_wire(key.as_str().to_owned()));
            }
            if let Ok((i, entry)) = super::super::spec::PARAGRAPH_FORMAT_TABLE.resolve(key.as_str())
            {
                if assigned & (1 << i) != 0 {
                    return Err(invalid("duplicate paragraph format"));
                }
                assigned |= 1 << i;
                entry
                    .prepare(Operation::Set, value, |(), v| {
                        paragraph_value(&mut pf, entry.spec.name, v)
                    })
                    .map_err(|e| {
                        e.with_format(FileFormat::Ppt)
                            .with_property_wire(entry.spec.name)
                    })?;
                continue;
            }

            character.push(key.reborrow(), value.reborrow());
        } else {
            rest.push(key.reborrow(), value.reborrow());
        }
    }
    // Character ranges are measured on the current text, so a text
    // replacement in the same edit would format characters it then removes.
    if !nodes.is_empty()
        && rest
            .iter()
            .any(|(k, _)| k.as_str().eq_ignore_ascii_case("text"))
    {
        return Err(invalid(
            "set the text and its character formatting in separate edits",
        ));
    }
    let mut values = admit_run(operation, false, file, &character, limits, fonts)?;
    values.style.paragraph = pf;
    Ok((rest, values.style, values.language))
}

/// Select each shape's full UTF-16 range or one paragraph, including its mark.
pub(super) fn body_formats<'a>(
    nodes: &[Node<'_>],
    props: &'a Props<'_>,
    limits: &SemanticLimits,
    plans: &mut Vec<super::Plan>,
    fonts: &mut NewFonts,
) -> Result<Option<(Props<'a>, Vec<FormatSpan>)>> {
    if !props
        .iter()
        .any(|(k, _)| super::super::spec::is_character_key(k.as_str()))
        || !nodes.iter().all(|n| {
            matches!(
                n.property_kind(),
                Kind::Shape | Kind::Placeholder | Kind::Paragraph | Kind::Cell
            )
        })
    {
        return Ok(None);
    }
    let (rest, format, language) =
        body_values(nodes[0].file(), nodes, Operation::Set, props, limits, fonts)?;
    bound(
        LimitKind::StagedBytes,
        nodes.len().saturating_mul(size_of::<FormatSpan>()),
        limits.max_staged_bytes(),
    )?;
    let mut spans = Vec::with_capacity(nodes.len());
    for n in nodes {
        let target = n.native_shape_target().ok_or_else(|| {
            unsupported_target("the selected text body has no editable slide shape")
        })?;
        let shape = n
            .shape()
            .ok_or_else(|| unsupported_target("the selected shape has no text body"))?;
        let id = if let Some(Element::Cell { row, column, .. }) = n.element_item() {
            super::super::elements::table(n)?
                .cell_shape_id(*row, *column)
                .ok_or_else(|| unsupported_target("the cell has no local text body"))?
        } else {
            shape.id()
        };
        let body = n
            .file()
            .reader()?
            .shared_shape_text_runs(target.slide().get(), id)
            .map_err(|e| super::text_edit_error(e.into()))?
            .ok_or_else(|| unsupported_target("the selected shape has no local character runs"))?;
        let range = body
            .paragraph_range(n.paragraph_index())
            .ok_or_else(|| unsupported_target("the selected paragraph has no character range"))?;
        if format != Default::default() {
            spans.push((target, range.start, range.len(), format));
        }
        if let Some(language) = language {
            plans.push(super::Plan::Element(Action::Language(
                target, range, language,
            )));
        }
    }
    Ok(Some((rest, spans)))
}

/// Set the formatting and/or text of every selected run in one native edit.
///
/// Formatting splits the body's character runs at the run's ends. A text
/// replaces the run's characters within its shape's whole text, so a changed
/// length follows the shape-text closure rules: the other runs keep their
/// formatting, and a change that would cut a field, bookmark or hyperlink
/// range is refused.
fn plan_runs(
    file: &Ppt,
    nodes: &[Node<'_>],
    assignments: &super::Assignments<'_>,
    limits: &SemanticLimits,
    fonts: &mut NewFonts,
) -> Result<Vec<super::Plan>> {
    let mut ranges = Vec::with_capacity(nodes.len());
    let mut staged = 0usize;
    for (i, node) in nodes.iter().enumerate() {
        let Some(Element::Run {
            body, piece, cell, ..
        }) = node.element_item()
        else {
            return Err(unsupported_target("select a text run"));
        };
        let props = assignments.at(i);
        let values = admit_run(Operation::Set, cell.is_some(), file, &props, limits, fonts)?;
        staged = staged.saturating_add(values.text.as_ref().map_or(0, String::len));
        bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
        let (target, slot) = if let Some(pos) = cell {
            let table = super::table::target(node)?;
            let key = super::table::run_key(&props, values.text.as_deref())?;
            (table.root, Some((table, *pos, key)))
        } else {
            (
                node.native_shape_target().ok_or_else(|| {
                    unsupported_target(
                        "set ungroup=true on the enclosing group before changing this member",
                    )
                })?,
                None,
            )
        };
        let cf = &body.runs()[piece.format].format;
        let baseline = if values.script.is_some() && cf.position().is_none() {
            let reader = file.reader()?;
            reader.slide_at(target.slide().get())?.and_then(|slide| {
                body.effective_character(reader, &slide, piece.start)?
                    .position()
            })
        } else {
            cf.position()
        };
        let format = values.style_at(baseline.unwrap_or_default());
        if values.text.is_some() || values.language.is_some() || format != Default::default() {
            ranges.push((
                target,
                piece.start..piece.end,
                format,
                values.text,
                values.language,
                slot,
            ));
        }
    }
    // Work from the end of each body so earlier source spans stay valid.
    ranges.sort_unstable_by_key(|(target, range, ..)| {
        (
            target.slide(),
            target.shape(),
            std::cmp::Reverse(range.start),
        )
    });
    let mut plans = Vec::with_capacity(ranges.len());
    for (target, range, style, text, language, slot) in ranges {
        if let Some((table, cell, key)) = slot {
            let change = litchi_ppt::slide_order::TableRun {
                range,
                style,
                text,
                language,
            };
            let run = super::table::CellRun {
                table,
                cell,
                key,
                change,
            };
            plans.push(super::Plan::Element(Action::CellRun(Box::new(run))));
            continue;
        }
        let end = text
            .as_ref()
            .map_or(range.end, |s| range.start + s.encode_utf16().count());
        let start = range.start;
        if text.is_some() || style != Default::default() {
            plans.push(super::Plan::Element(Action::Run(
                target, range, style, text,
            )));
        }
        if let Some(language) = language {
            plans.push(super::Plan::Element(Action::Language(
                target,
                start..end,
                language,
            )));
        }
    }
    Ok(plans)
}

/// Dispatch a `set` whose targets are elements; `None` for other
/// targets. One call's targets share one element kind.
pub(super) fn plan(
    file: &Ppt,
    nodes: &[Node<'_>],
    assignments: &super::Assignments<'_>,
    limits: &SemanticLimits,
    fonts: &mut NewFonts,
) -> Option<Result<Vec<super::Plan>>> {
    let props = assignments.props;
    if nodes.iter().any(|n| n.property_kind() == Kind::Group)
        && let Some((key, _)) = props
            .iter()
            .find(|(k, _)| super::super::spec::is_link_key(k.as_str()))
    {
        return Some(Err(Error::new(
            Code::UnsupportedProperty,
            "group hyperlinks and tooltips are read-only",
        )
        .with_format(FileFormat::Ppt)
        .with_property_wire(key.as_str().to_owned())));
    }
    let kind = nodes.first()?.element();
    if kind == Kind::Run
        && nodes
            .iter()
            .any(|n| matches!(n.element_item(), Some(Element::Run { cell: Some(_), .. })))
        && let Some((key, _)) = props
            .iter()
            .find(|(k, _)| super::super::spec::is_link_key(k.as_str()))
    {
        return Some(Err(Error::new(
            Code::UnsupportedProperty,
            "edit cell hyperlinks in PowerPoint",
        )
        .with_format(FileFormat::Ppt)
        .with_property_wire(key.as_str())));
    }
    if matches!(
        kind,
        Kind::Shape | Kind::Picture | Kind::Placeholder | Kind::Run
    ) && props
        .iter()
        .any(|(k, _)| super::super::spec::is_link_key(k.as_str()))
    {
        if nodes.iter().any(|n| n.element() != kind)
            || props
                .iter()
                .any(|(k, _)| !super::super::spec::is_link_key(k.as_str()))
        {
            return Some(Err(unsupported_target(
                "set click links separately from other properties on one element kind",
            )));
        }
        return Some(plan_hyperlinks(file, nodes, assignments, limits));
    }

    if !matches!(
        kind,
        Kind::Comment | Kind::Row | Kind::Col | Kind::Cell | Kind::Hyperlink | Kind::Run
    ) {
        return None;
    }
    if nodes.iter().any(|node| node.element() != kind) {
        return Some(Err(unsupported_target(
            "one PPT write cannot mix element kinds",
        )));
    }
    Some(match kind {
        Kind::Comment => plan_comments(nodes, assignments, limits),
        Kind::Row | Kind::Col => plan_rows(nodes, assignments, limits),
        Kind::Cell => plan_cells(nodes, assignments, limits, fonts),
        Kind::Hyperlink => plan_hyperlinks(file, nodes, assignments, limits),
        _ => plan_runs(file, nodes, assignments, limits, fonts),
    })
}
