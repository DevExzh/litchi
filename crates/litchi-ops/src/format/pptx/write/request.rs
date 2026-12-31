//! Admission of a complete PPTX set. A property can own a slot, affect
//! another assignment and consume staging space even when its value is
//! already present in the source. Decide those facts before projecting a
//! request onto the individual native writers.
mod rules;

use super::super::{frame, spec::*};
use super::{Kind, bound, error, text};
use crate::format::metadata;
use crate::path::navigate::ElementKind as _;
use crate::registry::{Access, Operation};
use crate::target::TargetArg;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::{Code, PropValue, Props, Result};
use litchi_core::FileFormat;
use rules::*;
use std::mem::size_of;

#[derive(Clone, Copy, PartialEq, Eq)]
pub(in crate::format::pptx) enum Owner {
    Frame,
    Hyperlink,
    Theme,
    Body,
    // Image bytes and expanded table dividers are measured by the native
    // payload reader. Their entire allowance excludes the other fields.
    Payload,
}

pub(in crate::format::pptx) fn target_kind(target: &TargetArg<'_>) -> Option<Kind> {
    if metadata::is_root(target) || metadata::is_target(target) {
        return Some(Kind::Presentation);
    }
    let kind = |name: &str| Kind::VOCABULARY.canonical(name).and_then(Kind::from_name);
    if let Some(path) = target.path() {
        return kind(path.path().steps().last()?.name());
    }
    let mut names = target
        .query()?
        .query()?
        .alternatives()
        .iter()
        .map(|a| a.subject().element().name().and_then(kind));
    let first = names.next()??;
    names.all(|k| k == Some(first)).then_some(first)
}

/// Connector sides have OfficeCLI aliases in addition to their wire names.
pub(in crate::format::pptx) fn frame_key(key: &str) -> &str {
    if key.eq_ignore_ascii_case("startSide") {
        "fromSide"
    } else if key.eq_ignore_ascii_case("endSide") {
        "toSide"
    } else if key.eq_ignore_ascii_case("autoStart") {
        "autoPlay"
    } else {
        key
    }
}

/// Only the owning setter knows which keys are still being applied.
/// A whole drawing can move even when none of its properties are writable.
/// A direct shape with alternate text can still change its frame and paint.
pub(super) fn alternate<'a>(
    mut keys: impl Iterator<Item = &'a str>,
    err: crate::Error,
) -> crate::Error {
    let crate::error::Source::Pptx(litchi_pptx::Error::Refused(r)) = err.leaf() else {
        return err;
    };
    if err.property_wire().is_some() {
        return err;
    }
    let body = match r.operation() {
        "edit_alternate_content" => false,
        "edit_alternate_text" | "edit_line_text" => true,
        _ => return err,
    };
    let rejected = |key: &str| {
        if super::super::stacking::key(key) {
            return false;
        }
        if !body {
            return true;
        }
        body_key(key)
    };
    let Some(key) = keys.find(|k| rejected(k)) else {
        return err;
    };
    error(Code::UnsupportedProperty, r.reason()).with_property_wire(key)
}

/// Text assignments that belong to p:txBody, including the frame itself.
pub(in crate::format::pptx) fn body_key(key: &str) -> bool {
    match SHAPE_WRITE_TABLE.lookup(key).map(|(_, e)| e.access) {
        Some(Access::Set(s) | Access::SetAndAdd(s)) => match s {
            ShapeSetter::Text => true,
            ShapeSetter::Format(f) => !matches!(
                f,
                TextSetter::Style(_)
                    | TextSetter::Drawing(_)
                    | TextSetter::ShapeFill
                    | TextSetter::Geometry
                    | TextSetter::Adjustments
                    | TextSetter::Picture(_)
            ),
            _ => false,
        },
        _ => true,
    }
}

/// A warning can only remove an assignment if it names the supplied key.
pub(in crate::format::pptx) fn spelled(props: &Props<'_>, err: crate::Error) -> crate::Error {
    if let Some(key) = err.property_wire()
        && let Some((name, _)) = props.iter().find(|(k, _)| {
            frame_key(k.as_str()).eq_ignore_ascii_case(key)
                || (key == "zorder" && super::super::stacking::key(k.as_str()))
                || super::names_style(k.as_str(), key)
        })
        && key != name.as_str()
        // A repeated chart key already names the later assignment exactly.
        && !props.iter().any(|(k, _)| k.as_str() == key)
    {
        return err.with_property_wire(name.as_str());
    }
    err
}

fn canonical(kind: Kind, key: &str) -> &str {
    if kind == Kind::Connector {
        let key = frame_key(key);
        if let Some(p) = kind
            .spec()
            .props
            .iter()
            .find(|p| p.name.eq_ignore_ascii_case(key))
        {
            return p.name;
        }
    }
    if super::super::stacking::supported(kind) && super::super::stacking::key(key) {
        return "zorder";
    }
    macro_rules! lookup {
        ($table:expr) => {
            $table.lookup(key).map(|(_, entry)| entry.spec.name)
        };
    }
    match kind {
        Kind::Shape | Kind::Placeholder => lookup!(SHAPE_WRITE_TABLE),
        Kind::Run | Kind::LineBreak => lookup!(RUN_WRITE_TABLE),
        Kind::Cell => lookup!(CELL_WRITE_TABLE),
        Kind::Paragraph => lookup!(PARAGRAPH_WRITE_TABLE),
        Kind::Table => TABLE_WRITE_TABLE.name(key),
        Kind::Picture => lookup!(PICTURE_WRITE_TABLE),
        Kind::Ole => lookup!(frame::ole::TABLE),
        Kind::Hyperlink => lookup!(HYPERLINK_WRITE_TABLE),
        Kind::Chart => lookup!(CHART_WRITE_TABLE),
        Kind::Presentation => lookup!(SETTINGS),
        Kind::Theme => THEME_WRITE_TABLE.name(key),
        Kind::Equation => lookup!(EQUATION_WRITE_TABLE),
        Kind::Slide => SLIDE_WRITE_TABLE.name(key),
        Kind::Audio | Kind::Video | Kind::Media => lookup!(MEDIA_WRITE_TABLE),
        Kind::SmartArt => lookup!(SMARTART_WRITE_TABLE),
        Kind::Comment => lookup!(COMMENT_WRITE_TABLE),
        Kind::ModernComment => lookup!(MODERN_COMMENT_WRITE_TABLE),
        _ => None,
    }
    .or_else(|| kind.spec().prop(key).map(|(_, p)| p.name))
    .unwrap_or(key)
}

struct Field<'a> {
    key: &'a str,
    value: &'a PropValue<'a>,
}

impl Field<'_> {
    /// Use the registry's own text conversion, including its scratch buffer,
    /// so a typed property reserves exactly the bytes a text setter retains.
    fn with_text<T>(&self, f: impl FnOnce(Option<&str>) -> Result<T>) -> Result<T> {
        if matches!(self.value, PropValue::List(_)) {
            // Lists are reserved by metadata admission, not as scalars.
            return f(None);
        }
        self.value
            .with_coerced(crate::value::ValueType::Text, |value| match value {
                Some(crate::value::Scalar::Text(text)) => f(Some(text)),
                None => f(None),
                _ => unreachable!("text coercion produces a text scalar"),
            })
            .map_err(|e| e.with_property_wire(self.key.to_owned()))
    }

    fn bytes(&self) -> Result<usize> {
        if self.key == "tabs" {
            let count = match self.value {
                PropValue::List(items) => items.len(),
                PropValue::Text(text) => text.split(',').count(),
                PropValue::Null => 0,
                _ => 1,
            };
            return Ok(count.saturating_mul(size_of::<text::Tab>()));
        }
        self.with_text(|text| {
            Ok(text.map_or(0, |input| {
                if self.key == "adj" {
                    text::adjustment_charge(input)
                } else {
                    input.len()
                }
            }))
        })
    }
}

fn companion(field: &Field<'_>, required: &str) -> Result<bool> {
    if field.key.eq_ignore_ascii_case("autoFit") {
        // The registry also accepts aliases such as `shrink`.
        return SHAPE_WRITE_TABLE.resolve(field.key)?.1.prepare(
            Operation::Set,
            field.value,
            |_, v| Ok(matches!(v,Some(crate::value::Scalar::Token(t)) if t==required)),
        );
    }
    field.with_text(|text| Ok(text.is_some_and(|s| s.trim().eq_ignore_ascii_case(required))))
}

#[derive(Default)]
pub(in crate::format::pptx) struct Request {
    charges: [usize; 5],
    dependents: Vec<(usize, usize)>,
    // The paragraph mark remains a character target even when the local
    // paragraph override is filtered out as unchanged.
    pub(super) include_paragraph_mark: bool,
}

impl Request {
    pub(super) fn admit(kind: Kind, props: &Props<'_>, limits: &SemanticLimits) -> Result<Self> {
        Self::prepare(kind, props, limits, Operation::Set)
    }

    pub(in crate::format::pptx) fn for_add(
        kind: Kind,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Self> {
        Self::prepare(kind, props, limits, Operation::Add)
    }

    fn prepare(
        kind: Kind,
        props: &Props<'_>,
        limits: &SemanticLimits,
        operation: Operation,
    ) -> Result<Self> {
        let mut request = Self::default();
        let mut fields = Vec::new();
        fields
            .try_reserve_exact(props.len())
            .map_err(super::allocation)?;
        for (name, value) in props.iter() {
            let key = canonical(kind, name.as_str());
            if fields
                .iter()
                .any(|field: &Field<'_>| field.key.eq_ignore_ascii_case(key))
            {
                if kind == Kind::Chart {
                    return Err(crate::format::chart::Assigned::duplicate(
                        key,
                        name.as_str(),
                    ));
                }
                return Err(error(
                    Code::InvalidArgument,
                    "a property was assigned more than once",
                )
                .with_property_wire(key.to_owned()));
            }
            if key == "id" && (kind == Kind::Equation || super::super::stacking::supported(kind)) {
                return Err(error(
                    Code::UnsupportedProperty,
                    "drawing IDs are allocated automatically",
                )
                .with_property_wire(name.as_str()));
            }
            if kind == Kind::Connector && key.eq_ignore_ascii_case("text") {
                return Err(error(
                    Code::UnsupportedProperty,
                    "PowerPoint shows no text on a connector; put a text box beside it",
                )
                .with_property_wire(name.as_str()));
            }
            fields.push(Field { key, value });
        }
        if fields.len() > 1 {
            if kind == Kind::Group && matches!(operation, Operation::Set) {
                super::super::group::admit(props)?;
            }
            if matches!(kind, Kind::Shape | Kind::Placeholder | Kind::Cell) {
                for (key, opacity) in [("fill", "opacity"), ("line", "lineOpacity")] {
                    let assigned = |key| fields.iter().position(|f| f.key == key);
                    if let (Some(paint), Some(i)) = (assigned(key), assigned(opacity))
                        && super::paint::contradicts(fields[paint].value, fields[i].value)
                        && let Some((name, _)) = props.iter().nth(i)
                    {
                        return Err(error(
                            Code::UnsupportedProperty,
                            "the color already supplies an alpha channel",
                        )
                        .with_property_wire(name.as_str()));
                    }
                }
            }
            if matches!(kind, Kind::Slide | Kind::SlideMaster | Kind::SlideLayout) {
                crate::format::presentation_values::check_background_alpha(props)
                    .map_err(|e| e.with_format(FileFormat::Pptx))?;
            }
            // Explicit bounds and reflections override the frame inferred
            // from connector ends, even if they match the old frame.
            if kind == Kind::Connector
                && let Some(driver) = fields.iter().position(|f| {
                    matches!(
                        f.key,
                        "from" | "to" | "fromIdx" | "toIdx" | "fromSide" | "toSide"
                    )
                })
            {
                for (i, field) in fields.iter().enumerate() {
                    if matches!(
                        field.key,
                        "x" | "y" | "width" | "height" | "flipH" | "flipV"
                    ) {
                        request.dependents.push((driver, i));
                    }
                }
            }
            request.include_paragraph_mark = kind == Kind::Paragraph
                && fields
                    .iter()
                    .any(|field| PARAGRAPH_OVERRIDES.contains(&field.key));
            if kind == Kind::Cell
                && matches!(operation, Operation::Set)
                && fields.iter().any(|f| f.key == "text")
            {
                // Warning mode removes one key and retries. Follow the cell
                // registry in input order and report the caller's spelling.
                for (key, _) in props.iter() {
                    let name = key.as_str();
                    let (_, entry) = CELL_WRITE_TABLE.resolve(name).map_err(|err| {
                        err.with_format(FileFormat::Pptx)
                            .with_property_wire(name.to_owned())
                    })?;
                    if matches!(
                        entry.access,
                        Access::Set(
                            TextSetter::Baseline
                                | TextSetter::TextOutline(_)
                                | TextSetter::Script(_)
                        )
                    ) {
                        return Err(error(
                            Code::UnsupportedProperty,
                            "set this cell property separately from replacement text",
                        )
                        .with_property_wire(name.to_owned()));
                    }
                }
            }
            let replacements = match operation {
                Operation::Set => REPLACEMENT_RULES,
                _ => &[],
            };
            for owner in replacements
                .iter()
                .chain(RULES)
                .filter(|o| o.kinds.contains(&kind))
            {
                for rule in owner.rules {
                    request.check(rule, &fields)?;
                }
            }
        }
        if matches!(operation, Operation::Add) {
            request.charge_insert(kind, &fields)?;
        } else {
            request.charge(kind, props, &fields)?;
        }
        request.check_limit(limits)?;
        Ok(request)
    }

    fn check(&mut self, rule: &Rule, fields: &[Field<'_>]) -> Result<()> {
        let at = |name: &str| fields.iter().position(|f| f.key.eq_ignore_ascii_case(name));
        let get = |name: &str| at(name).map(|i| &fields[i]);
        let conflict = |key: &'static str, code| {
            error(code, "conflicting PowerPoint property assignments").with_property_wire(key)
        };
        match *rule {
            Rule::Alone(key) if at(key).is_some() => {
                return Err(error(
                    Code::UnsupportedProperty,
                    "speaker notes must be set separately",
                )
                .with_property_wire(key));
            },
            Rule::Exclusive(keys) if keys.iter().filter(|k| at(k).is_some()).count() > 1 => {
                return Err(error(
                    Code::InvalidArgument,
                    "an equation takes one of latex, omml and mtef",
                ));
            },
            Rule::Covers(key, parts, code)
                if at(key).is_some() && parts.iter().any(|k| at(k).is_some()) =>
            {
                return Err(conflict(key, code));
            },
            Rule::Paint(key, other) => {
                if let (Some(a), Some(b)) = (get(key), get(other)) {
                    let clears = |field: &Field<'_>| {
                        field.with_text(|v| {
                            Ok(v.is_none_or(|s| s.trim().eq_ignore_ascii_case("none")))
                        })
                    };
                    if !clears(a)? && (other != "pattern" || !clears(b)?) {
                        return Err(conflict(key, Code::UnsupportedProperty));
                    }
                }
            },
            Rule::Same(key, parts) => {
                if let Some(all) = get(key) {
                    for part in parts.iter().filter_map(|k| get(k)) {
                        if !all.with_text(|lhs| part.with_text(|rhs| Ok(lhs == rhs)))? {
                            return Err(conflict(key, Code::InvalidValue));
                        }
                    }
                }
            },
            Rule::Compound(key, parts) => {
                if let Some(field) = get(key) {
                    field.with_text(|raw| {
                        for (_, part) in raw.unwrap_or_default().split(':').skip(1).zip(parts) {
                            if at(part).is_some() {
                                return Err(conflict(part, Code::InvalidValue));
                            }
                        }
                        Ok(())
                    })?;
                }
            },
            Rule::Requires(keys, key, required) => {
                if let Some(field) = get(key)
                    && keys
                        .iter()
                        .filter_map(|k| get(k))
                        .any(|p| !p.value.is_null())
                    && !companion(field, required)?
                {
                    return Err(conflict(key, Code::InvalidValue));
                }
            },
            Rule::Retain(key, dependent) => {
                if let (Some(a), Some(b)) = (at(key), at(dependent)) {
                    self.dependents.push((a, b));
                }
            },
            _ => {},
        }
        Ok(())
    }
    pub(super) fn retain_dependents(&self, unchanged: &mut [bool]) {
        for &(parent, child) in &self.dependents {
            if !unchanged[parent] {
                unchanged[child] = false;
            }
        }
    }
    fn add(&mut self, owner: Owner, bytes: usize) {
        let total = &mut self.charges[owner as usize];
        *total = total.saturating_add(bytes);
    }
    /// Reserve every retained part of the insertion before any owner
    /// starts staging. The picture reader uses the balance for decoded
    /// image bytes, including when the source is a file rather than a URI.
    fn charge_insert(&mut self, kind: Kind, fields: &[Field<'_>]) -> Result<()> {
        if matches!(
            kind,
            Kind::Shape
                | Kind::Connector
                | Kind::Ole
                | Kind::Picture
                | Kind::Table
                | Kind::Media
                | Kind::SmartArt
                | Kind::Chart
                | Kind::Placeholder
        ) {
            self.add(Owner::Frame, size_of::<[i64; 4]>());
        }
        let mut format = matches!(kind, Kind::Run | Kind::Paragraph);
        for field in fields {
            if kind == Kind::Equation {
                // Geometry is reserved by the slide owner. A supplied ProgID
                // is emitted in its canonical spelling, independently of case.
                match field.key {
                    "x" | "y" | "width" | "height" | "size" => {},
                    "progId" => self.add(
                        Owner::Frame,
                        super::super::equations::MATHTYPE_PROG_ID.len(),
                    ),
                    _ => self.add(Owner::Body, field.bytes()?),
                }
                continue;
            }
            if kind == Kind::Table && matches!(field.key, "rows" | "cols") {
                TABLE_WRITE_TABLE.resolve(field.key)?.1.prepare(
                    Operation::Add,
                    field.value,
                    |_, value| {
                        if let Some(crate::value::Scalar::Int(count)) = value {
                            self.add(Owner::Body, count.to_string().len());
                        }
                        Ok(())
                    },
                )?;
                continue;
            }
            let bytes = field.bytes()?;
            if matches!(
                kind,
                Kind::Chart | Kind::Table | Kind::Media | Kind::SmartArt | Kind::Placeholder
            ) {
                match field.key {
                    "x" | "y" | "width" | "height" => {},
                    "src" | "poster" if kind == Kind::Media => {},
                    "name" => self.add(Owner::Frame, bytes),
                    _ => self.add(Owner::Body, bytes),
                }
                continue;
            }
            match field.key {
                "src" if kind == Kind::Picture => {},
                "src" | "preview" if kind == Kind::Ole => {},
                "x" | "y" | "width" | "height" => {},
                "link" | "tooltip" => self.add(Owner::Hyperlink, bytes),
                "name" | "alt" => self.add(Owner::Frame, bytes),
                "from" | "to" if kind == Kind::Connector => self.add(Owner::Frame, bytes),
                "text" => self.add(Owner::Body, bytes),
                key => {
                    format = true;
                    if matches!(
                        key,
                        "font"
                            | "font.latin"
                            | "font.ea"
                            | "font.cs"
                            | "lang"
                            | "tabs"
                            | "adj"
                            | "gradient"
                            | "lineGradient"
                    ) {
                        self.add(Owner::Body, bytes);
                    }
                },
            }
        }
        if format {
            self.add(Owner::Body, text::FORMAT_BYTES);
        }
        Ok(())
    }

    fn charge(&mut self, kind: Kind, props: &Props<'_>, fields: &[Field<'_>]) -> Result<()> {
        let mut metadata_fields = Props::new();
        let mut frame = false;
        let mut body = false;
        let mut format = false;
        let mut geometry = false;
        for ((key, value), field) in props.iter().zip(fields) {
            let k = field.key;
            let bytes = field.bytes()?;
            if kind == Kind::Presentation && SETTINGS.lookup(k).is_some() {
                self.add(Owner::Body, bytes);
            } else if kind == Kind::Presentation
                && !ROOT_THEME
                    .iter()
                    .any(|(name, _)| name.eq_ignore_ascii_case(k))
            {
                metadata_fields.push(key.reborrow(), value.reborrow());
            } else if matches!(kind, Kind::Presentation | Kind::Theme) {
                self.add(Owner::Theme, bytes);
            } else if matches!(
                kind,
                Kind::Hyperlink
                    | Kind::Run
                    | Kind::Shape
                    | Kind::Placeholder
                    | Kind::Picture
                    | Kind::Group
            ) && matches!(k, "link" | "tooltip")
            {
                self.add(Owner::Hyperlink, bytes);
            } else if frame::owns(kind, k) {
                frame = true;
                if matches!(k, "name" | "alt" | "from" | "to") {
                    self.add(Owner::Frame, bytes);
                }
            } else if matches!(
                kind,
                Kind::Shape
                    | Kind::Placeholder
                    | Kind::Run
                    | Kind::LineBreak
                    | Kind::Paragraph
                    | Kind::Cell
            ) {
                body = true;
                match k {
                    "x" | "y" | "width" | "height" => geometry = true,
                    "text" => self.add(Owner::Body, bytes),
                    _ => {
                        format = true;
                        if matches!(
                            k,
                            "font"
                                | "font.latin"
                                | "font.ea"
                                | "font.cs"
                                | "lang"
                                | "tabs"
                                | "adj"
                                | "gradient"
                                | "lineGradient"
                        ) {
                            self.add(Owner::Body, bytes);
                        }
                        if kind == Kind::Cell
                            && let Some((_, entry)) = CELL_WRITE_TABLE.lookup(k)
                            && let Access::Set(TextSetter::Border(edge))
                            | Access::SetAndAdd(TextSetter::Border(edge)) = entry.access
                        {
                            self.add(
                                Owner::Body,
                                text::border_charge(super::super::borders::edges(edge).len()),
                            );
                        }
                    },
                }
            } else if kind == Kind::Table && k == "colWidths" {
                let n = field.with_text(|v| Ok(v.map_or(0, |v| v.split([',', ';']).count())))?;
                self.add(Owner::Body, n.saturating_mul(size_of::<i64>()));
            } else if (kind == Kind::Picture && k == "src")
                || (kind == Kind::Ole && matches!(k, "src" | "preview"))
            {
                // The payload reader charges the decoded file against the balance.
            } else {
                self.add(Owner::Body, bytes);
            }
        }
        if !metadata_fields.is_empty() {
            let data = metadata::admit(&metadata_fields, FileFormat::Pptx)?;
            self.add(Owner::Body, data.retained_bytes());
        }
        if frame {
            self.add(Owner::Frame, frame::TARGET_BYTES);
        }
        if body {
            if matches!(kind, Kind::Shape | Kind::Placeholder) {
                self.add(Owner::Body, super::shape_charge(geometry));
            } else {
                format = true;
            }
            if format {
                self.add(Owner::Body, text::FORMAT_BYTES);
            }
        }
        Ok(())
    }

    pub(super) fn expand(&mut self, count: usize, limits: &SemanticLimits) -> Result<()> {
        bound(
            LimitKind::ExpandedTargets,
            count,
            limits.max_expanded_targets(),
        )?;
        for charge in &mut self.charges {
            *charge = charge.saturating_mul(count);
        }
        self.check_limit(limits)
    }
    pub(super) fn bytes(&self) -> usize {
        self.charges.iter().copied().fold(0, usize::saturating_add)
    }
    fn check_limit(&self, limits: &SemanticLimits) -> Result<()> {
        bound(
            LimitKind::StagedBytes,
            self.bytes(),
            limits.max_staged_bytes(),
        )
    }
    /// Each sub-writer can use its own reservation plus any unallocated
    /// space. It cannot spend the allowance of another writer.
    pub(in crate::format::pptx) fn limits(
        &self,
        owner: Owner,
        limits: &SemanticLimits,
    ) -> SemanticLimits {
        let other = self.bytes().saturating_sub(self.charges[owner as usize]);
        limits.with_staged_budget(limits.max_staged_bytes().saturating_sub(other))
    }
}
