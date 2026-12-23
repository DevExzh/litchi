//! Read-only Keynote drawable references and ownership.

use std::collections::{HashMap, HashSet};

use litchi_iwa_common::{
    WireLimits, decode_varint_from_bytes,
    wire::{RawWireFields, RawWireLimits, WireDescent, WireView, preflight_wire_tree},
};
use litchi_iwa_core::{ArchiveObject, FieldType, MessageInfo};

use super::{
    GROUP_MESSAGE_TYPE, MOVIE_MESSAGE_TYPE, PLACEHOLDER_MESSAGE_TYPE, Package, ReadError,
    ReadResult, SHAPE_INFO_MESSAGE_TYPE, SLIDE_MESSAGE_TYPE, SemanticBudget, SemanticPath,
    SlideRecord, map_wire_preflight_error, unique_payload,
};

const TABLE: u32 = 6_000;

pub(super) enum Drawable<'a> {
    Table(u64),
    Group(Vec<u64>),
    Movie(&'a [u8]),
    Placeholder(&'a [u8]),
    Shape(&'a [u8]),
    GroupedShape(Option<u64>),
    Other(Option<super::slide_drawable::Kind>),
}

// In a group the slide model exposes the ordered text, not child IDs.
// Keep adjacent uses of one storage compact until rendering, after checking
// the owner and declarations of every individual shape.
pub(super) enum GroupText {
    Storage {
        id: u64,
        owner: Option<u64>,
        occurrences: usize,
    },
    Table(u64),
}

pub(super) struct SlideDrawables {
    pub(super) owned: Vec<u64>,
    pub(super) movies: usize,
    pub(super) tables: usize,
    references: usize,
}

#[derive(Default)]
pub(super) struct Drawables<'a> {
    slides: HashMap<u64, SlideDrawables>,
    objects: HashMap<u64, Drawable<'a>>,
    groups: HashMap<u64, Vec<GroupText>>,
    pub(super) tables: Vec<(u64, u64, u64)>,
}

fn invalid() -> ReadError {
    ReadError::InvalidFormat("inconsistent Keynote drawable ownership".into())
}

fn allocation(amount: usize) -> ReadError {
    ReadError::Allocation {
        resource: "Keynote drawable references",
        amount,
    }
}

impl<'a> Drawables<'a> {
    pub(super) fn read(
        package: &'a Package,
        records: &[SlideRecord],
        budget: &mut SemanticBudget,
    ) -> ReadResult<Self> {
        let mut graph = Self::default();
        // Native identifiers are sparse. Address the visited flags by the
        // already validated object index, never by the serialized ID.
        let count = package.state.object_index.len();
        let mut seen = Vec::new();
        seen.try_reserve_exact(count)
            .map_err(|_| allocation(count))?;
        seen.resize(count, false);
        let limits = package.semantic_wire_limits()?;
        for (index, record) in records.iter().enumerate() {
            let id = record.slide_identifier;
            let path = SemanticPath::Slide { index };
            if let Some(slide) = graph.slides.get(&id) {
                // Repeated navigator positions reuse the proof but each
                // rendered occurrence still spends the traversal budget.
                budget.charge_references(slide.references, path)?;
                continue;
            }
            let before = budget.references;
            let slide = package.required_object(id, "Keynote slide")?;
            let payload = unique_payload(&slide.messages, &[SLIDE_MESSAGE_TYPE], "Keynote slide")?;
            let view = WireView::parse(payload, limits)
                .map_err(|e| map_wire_preflight_error(e, "Keynote slide", path))?;
            let owned = references(&view, 7, limits, budget, path)?;
            let order = references(&view, 42, limits, budget, path)?;
            let info = metadata(slide, SLIDE_MESSAGE_TYPE)?;
            let declared =
                validate_declarations(info, &[(&[7], &owned), (&[42], &order)], budget, path)?;
            // An older slide can omit some or all of the z-order for
            // ordinary media or placeholders. Every listed target must be
            // owned. Tables and groups also need a route back to the slide.
            let mut ordered = HashSet::new();
            ordered
                .try_reserve(order.len())
                .map_err(|_| allocation(order.len()))?;
            ordered.extend(order);
            if declared {
                validate_aggregate(info, &owned, budget, path)?;
            }
            let mut has_group = false;
            let mut movies = 0;
            let mut tables = 0;
            let previous_table_count = graph.tables.len();
            for &child in &owned {
                let object = claim(package, &mut seen, id, child)?;
                let mut kind = classify(object, id, false, limits, budget, path)?;
                let in_order = ordered.remove(&child);
                if !in_order && matches!(kind, Drawable::Table(_) | Drawable::Group(_)) {
                    return Err(invalid());
                }
                match &mut kind {
                    Drawable::Movie(_) => movies += 1,
                    Drawable::Table(model) => {
                        tables += 1;
                        graph.tables.try_reserve(1).map_err(|_| allocation(1))?;
                        graph.tables.push((id, child, *model));
                    },
                    Drawable::Group(children) => {
                        has_group = true;
                        graph.read_group(
                            package,
                            &mut seen,
                            child,
                            std::mem::take(children),
                            budget,
                            path,
                        )?;
                    },
                    _ => {},
                }
                graph.objects.try_reserve(1).map_err(|_| allocation(1))?;
                graph.objects.insert(child, kind);
            }
            if !ordered.is_empty() {
                return Err(invalid());
            }
            // A slide's aggregate can also record other uses of the same
            // media (for example shared posters). Prove exact aggregate
            // ownership for the declared lists and the table/group graph.
            let has_table = graph.tables.len() != previous_table_count;
            if !declared && (has_table || (has_group && !info.object_references.is_empty())) {
                validate_aggregate(info, &owned, budget, path)?;
            }
            graph.slides.try_reserve(1).map_err(|_| allocation(1))?;
            graph.slides.insert(
                id,
                SlideDrawables {
                    owned,
                    movies,
                    tables,
                    references: budget.references - before,
                },
            );
        }
        Ok(graph)
    }

    fn read_group(
        &mut self,
        package: &'a Package,
        seen: &mut [bool],
        root: u64,
        children: Vec<u64>,
        budget: &mut SemanticBudget,
        path: SemanticPath,
    ) -> ReadResult<()> {
        let limits = package.semantic_wire_limits()?;
        let mut stack = vec![(root, children.into_iter())];
        let mut items = Vec::new();
        while let Some((parent, children)) = stack.last_mut() {
            let Some(child) = children.next() else {
                stack.pop();
                continue;
            };
            let object = claim(package, seen, *parent, child)?;
            let mut owner = None;
            let storage = match classify(object, *parent, true, limits, budget, path)? {
                Drawable::Group(children) => {
                    stack.try_reserve(1).map_err(|_| allocation(1))?;
                    stack.push((child, children.into_iter()));
                    continue;
                },
                Drawable::Table(model) => {
                    self.tables.try_reserve(1).map_err(|_| allocation(1))?;
                    self.tables.push((*parent, child, model));
                    items.try_reserve(1).map_err(|_| allocation(1))?;
                    items.push(GroupText::Table(child));
                    continue;
                },
                Drawable::GroupedShape(id) => {
                    owner = Some(child);
                    id
                },
                Drawable::Placeholder(payload) => {
                    let id = super::decode_placeholder_storage_reference(payload, limits, path)?;
                    budget.charge_references(usize::from(id.is_some()), path)?;
                    id
                },
                _ => None,
            };
            if let Some(id) = storage {
                if let Some(GroupText::Storage {
                    id: previous,
                    occurrences,
                    ..
                }) = items.last_mut()
                    && *previous == id
                {
                    *occurrences += 1;
                } else {
                    items.try_reserve(1).map_err(|_| allocation(1))?;
                    items.push(GroupText::Storage {
                        id,
                        owner,
                        occurrences: 1,
                    });
                }
            }
        }
        self.groups.try_reserve(1).map_err(|_| allocation(1))?;
        self.groups.insert(root, items);
        Ok(())
    }

    pub(super) fn group(&self, id: u64) -> ReadResult<&[GroupText]> {
        self.groups.get(&id).map(Vec::as_slice).ok_or_else(invalid)
    }

    pub(super) fn slide(&self, id: u64) -> ReadResult<&SlideDrawables> {
        self.slides.get(&id).ok_or_else(invalid)
    }

    pub(super) fn get(&self, id: u64) -> ReadResult<&Drawable<'a>> {
        self.objects.get(&id).ok_or_else(invalid)
    }

    // Template placeholders can be addressed by role alone. Reuse the
    // classification when the same object also appears in the owned list.
    pub(super) fn placeholder(&self, id: u64) -> Option<&Drawable<'a>> {
        self.objects.get(&id)
    }
}

// The visited set includes non-text objects. Repeated or cyclic edges
// fail before a second message scan, even across different groups.
fn claim<'a>(
    package: &'a Package,
    seen: &mut [bool],
    parent: u64,
    id: u64,
) -> ReadResult<&'a ArchiveObject> {
    let (index, _, object) = package.indexed_object(id).ok_or_else(invalid)?;
    if parent == id || std::mem::replace(&mut seen[index], true) {
        return Err(invalid());
    }
    Ok(object)
}

fn metadata(object: &ArchiveObject, kind: u32) -> ReadResult<&MessageInfo> {
    let mut infos = object
        .archive_info
        .message_infos
        .iter()
        .filter(|info| info.type_ == kind);
    let info = infos.next().ok_or_else(invalid)?;
    if infos.next().is_some() {
        return Err(invalid());
    }
    Ok(info)
}

fn references(
    view: &WireView<'_>,
    number: u32,
    limits: WireLimits,
    budget: &mut SemanticBudget,
    path: SemanticPath,
) -> ReadResult<Vec<u64>> {
    let count = view
        .fields()
        .filter(|field| field.number() == number)
        .count();
    budget.charge_references(count, path)?;
    let mut ids = Vec::new();
    ids.try_reserve_exact(count)
        .map_err(|_| allocation(count))?;
    // Owned/group edges are checked by claim before following the target.
    // Z-order is a second list and has its own uniqueness requirement.
    let mut unique = HashSet::new();
    if number == 42 {
        unique.try_reserve(count).map_err(|_| allocation(count))?;
    }
    for field in view.fields().filter(|field| field.number() == number) {
        if field.wire_type() != 2 {
            return Err(invalid());
        }
        let id = local_reference(field.payload(), limits)
            .map_err(|e| map_wire_preflight_error(e, "Keynote drawable reference", path))?;
        if number == 42 && !unique.insert(id) {
            return Err(invalid());
        }
        ids.push(id);
    }
    Ok(ids)
}

fn validate_declarations(
    info: &MessageInfo,
    lists: &[(&[u32], &[u64])],
    budget: &mut SemanticBudget,
    path: SemanticPath,
) -> ReadResult<bool> {
    let mut any = false;
    for &(route, actual) in lists {
        let mut declared = false;
        for field in &info.field_infos {
            if field.path.as_slice() != route {
                continue;
            }
            budget.charge_references(
                field
                    .object_references
                    .len()
                    .saturating_add(field.data_references.len()),
                path,
            )?;
            if declared
                || (route == [1, 2] && actual.len() != 1)
                || field
                    .r#type
                    .is_some_and(|kind| kind != FieldType::ObjectReference)
                || !field.data_references.is_empty()
                || field.object_references != actual
            {
                return Err(invalid());
            }
            declared = true;
            any = true;
        }
    }

    Ok(any)
}

fn validate_aggregate(
    info: &MessageInfo,
    owned: &[u64],
    budget: &mut SemanticBudget,
    path: SemanticPath,
) -> ReadResult<()> {
    // The aggregate may include unrelated roles, but each declared
    // child must occur exactly once.
    budget.charge_references(info.object_references.len(), path)?;
    if info.object_references == owned {
        return Ok(());
    }
    let mut counts = HashMap::new();
    counts
        .try_reserve(owned.len())
        .map_err(|_| allocation(owned.len()))?;
    counts.extend(owned.iter().map(|&id| (id, 0usize)));
    for id in &info.object_references {
        if let Some(count) = counts.get_mut(id) {
            *count += 1;
        }
    }
    if counts.values().any(|&count| count != 1) {
        return Err(invalid());
    }
    Ok(())
}

fn classify<'a>(
    object: &'a ArchiveObject,
    parent: u64,
    grouped: bool,
    limits: WireLimits,
    budget: &mut SemanticBudget,
    path: SemanticPath,
) -> ReadResult<Drawable<'a>> {
    let mut kind = Drawable::Other(None);
    for message in &object.messages {
        let data = message.data.as_slice();
        let next = match message.type_ {
            PLACEHOLDER_MESSAGE_TYPE => Drawable::Placeholder(data),
            SHAPE_INFO_MESSAGE_TYPE if grouped => {
                let info = metadata(object, SHAPE_INFO_MESSAGE_TYPE)?;
                Drawable::GroupedShape(grouped_shape(data, info, parent, limits, budget, path)?)
            },
            SHAPE_INFO_MESSAGE_TYPE => Drawable::Shape(data),
            MOVIE_MESSAGE_TYPE => Drawable::Movie(data),
            TABLE => {
                // Inspect the model edge without constructing a field array
                // for every table. A drawable-only comment host has no model.
                let mut fields = 0;
                let mut has_drawable = false;
                let mut model = None;
                litchi_iwa_common::wire::visit_wire_fields(data, limits, |field| {
                    fields += 1;
                    match (field.number(), field.wire_type()) {
                        (1, 2) => has_drawable = true,
                        (2, 2) if model.is_none() => {
                            model = Some(local_reference(field.payload(data)?, limits)?)
                        },
                        (2, _) => {
                            return Err(litchi_iwa_common::Error::InvalidFormat(
                                "invalid Keynote table model edge".into(),
                            ));
                        },
                        _ => {},
                    }
                    Ok(())
                })
                .map_err(|e| map_wire_preflight_error(e, "Keynote table", path))?;
                if fields == 1
                    && has_drawable
                    && !metadata(object, TABLE)?
                        .field_infos
                        .iter()
                        .any(|field| field.path.as_slice() == [2])
                {
                    continue;
                }
                Drawable::Table(model.ok_or_else(invalid)?)
            },
            GROUP_MESSAGE_TYPE => {
                let view = WireView::parse(data, limits)
                    .map_err(|e| map_wire_preflight_error(e, "Keynote group", path))?;
                let mut supers = view.fields().filter(|f| f.number() == 1);
                let drawable = supers.next().ok_or_else(invalid)?;
                if drawable.wire_type() != 2 || supers.next().is_some() {
                    return Err(invalid());
                }
                let owner = WireView::parse(drawable.payload(), limits)
                    .map_err(|e| map_wire_preflight_error(e, "Keynote group parent", path))?;
                let parents = references(&owner, 2, limits, budget, path)?;
                if !parents.is_empty() && parents != [parent] {
                    return Err(invalid());
                }
                let children = references(&view, 2, limits, budget, path)?;
                let info = metadata(object, GROUP_MESSAGE_TYPE)?;
                validate_declarations(info, &[(&[1, 2], &parents)], budget, path)?;
                let declared = validate_declarations(info, &[(&[2], &children)], budget, path)?;
                if declared || !info.object_references.is_empty() {
                    validate_aggregate(info, &children, budget, path)?;
                }
                Drawable::Group(children)
            },
            _ => {
                if let Drawable::Other(embedded @ None) = &mut kind {
                    *embedded = super::slide_drawable::embedded_kind(message.type_);
                }
                continue;
            },
        };
        if !matches!(kind, Drawable::Other(_)) {
            return Err(invalid());
        }
        kind = next;
    }
    Ok(kind)
}

// Validate each shape's own edges before sharing any resolved storage.
// The parent is a back-reference, so it need not be a child in the
// aggregate. A field-local declaration, when present, must still match.
fn grouped_shape(
    data: &[u8],
    info: &MessageInfo,
    parent: u64,
    limits: WireLimits,
    budget: &mut SemanticBudget,
    path: SemanticPath,
) -> ReadResult<Option<u64>> {
    let mut shape = false;
    let mut drawable = false;
    let mut owner = None;
    let mut legacy = None;
    let mut storage = None;
    preflight_wire_tree(data, limits, |visit| {
        let field = visit.field();
        let invalid_edge =
            || litchi_iwa_common::Error::InvalidFormat("invalid Keynote shape reference".into());
        let selected = match (visit.path(), field.number()) {
            ([], 1) if !shape => {
                shape = true;
                return Ok(WireDescent::Descend);
            },
            ([1], 1) if !drawable => {
                drawable = true;
                return Ok(WireDescent::Descend);
            },
            ([], 1) | ([1], 1) => return Err(invalid_edge()),
            ([1, 1], 2) => &mut owner,
            ([], 2) => &mut legacy,
            ([], 4) => &mut storage,
            _ => return Ok(WireDescent::Skip),
        };
        if selected.is_some() || field.wire_type() != 2 {
            return Err(invalid_edge());
        }
        field.validate_canonical_framing()?;
        *selected = Some(local_reference(field.payload(), limits)?);
        Ok(WireDescent::Skip)
    })
    .map_err(|e| map_wire_preflight_error(e, "Keynote grouped shape", path))?;
    if !drawable
        || owner.is_some_and(|id| id != parent)
        || matches!((legacy, storage), (Some(a), Some(b)) if a != b)
    {
        return Err(invalid());
    }
    budget.charge_references(
        usize::from(owner.is_some())
            + usize::from(legacy.is_some())
            + usize::from(storage.is_some()),
        path,
    )?;
    let mut declared = [false; 3];
    for field in &info.field_infos {
        let (index, target) = match field.path.as_slice() {
            [1, 1, 2] => (0, owner),
            [2] => (1, legacy),
            [4] => (2, storage),
            _ => continue,
        };
        budget.charge_references(
            field
                .object_references
                .len()
                .saturating_add(field.data_references.len()),
            path,
        )?;
        if declared[index]
            || field
                .r#type
                .is_some_and(|t| t != FieldType::ObjectReference)
            || !field.data_references.is_empty()
            || field.object_references.as_slice() != [target.ok_or_else(invalid)?]
        {
            return Err(invalid());
        }
        declared[index] = true;
    }
    let selected = storage.or(legacy);
    if let Some(target) = selected
        && (!info.object_references.is_empty() || declared[1] || declared[2])
    {
        budget.charge_references(info.object_references.len(), path)?;
        if info
            .object_references
            .iter()
            .filter(|&&id| id == target)
            .count()
            != 1
        {
            return Err(invalid());
        }
    }
    Ok(selected)
}

// A local TSP.Reference may retain an old type tag, an explicit false
// external flag and opaque extensions. Editors have a narrower wire profile.
pub(super) fn local_reference(source: &[u8], limits: WireLimits) -> litchi_iwa_common::Result<u64> {
    let invalid =
        || litchi_iwa_common::Error::InvalidFormat("invalid Keynote local reference".into());
    // A canonical one-field reference has no optional or unknown fields.
    if let Some(payload) = source.strip_prefix(&[8])
        && let Ok((id, width)) = decode_varint_from_bytes(payload)
        && width == payload.len()
        && width == litchi_iwa_common::varint::encoded_len(id)
        && id != 0
        && source.len() <= limits.max_input_bytes()
        && source.len() <= limits.max_rewrite_work()
    {
        return Ok(id);
    }
    let raw = RawWireLimits::new(
        limits.max_input_bytes(),
        limits.max_fields(),
        limits.max_nesting(),
        limits.max_rewrite_work().min(RawWireLimits::MAX_WORK),
    )?;
    let mut fields = RawWireFields::new(source, raw);
    let mut id = None;
    let mut saw_kind = false;
    let mut saw_external = false;
    while let Some(field) = fields.next()? {
        if !matches!(field.number(), 1..=3) {
            continue;
        }
        if field.wire_type() != 0 || !field.key_is_canonical() || !field.value_is_canonical() {
            return Err(invalid());
        }
        let (value, _) = decode_varint_from_bytes(field.payload()).map_err(|_| invalid())?;
        match field.number() {
            1 if id.is_none() && value != 0 => id = Some(value),
            2 if !saw_kind && (value <= i32::MAX as u64 || value >= i32::MIN as i64 as u64) => {
                saw_kind = true
            },
            3 if !saw_external && value == 0 => saw_external = true,
            _ => return Err(invalid()),
        }
    }
    id.ok_or_else(invalid)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn local_edges_accept_extensions_and_reject_external_or_ambiguous_routes() {
        for extra in [
            &[0x10, 5, 0x18, 0][..],
            &[0x20, 1, 0x2b, 0x08, 9, 0x2c],
            &[
                0x10, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 1,
            ],
        ] {
            let bytes = [&[8, 7], extra].concat();
            assert_eq!(local_reference(&bytes, WireLimits::DEFAULT).unwrap(), 7);
        }
        for invalid in [
            &[8, 0][..],
            &[8, 7, 8, 7],
            &[8, 7, 24, 1],
            &[8, 7, 24, 0, 24, 0],
            &[8, 7, 16, 1, 16, 1],
            &[8, 7, 16, 0x80],
            &[8, 7, 0x2b, 8, 9],
        ] {
            assert!(local_reference(invalid, WireLimits::DEFAULT).is_err());
        }
    }
}
