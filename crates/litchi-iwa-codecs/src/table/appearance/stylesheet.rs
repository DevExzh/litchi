use super::{
    Budget, CHILDREN_PARENT_FIELD, CHILDREN_STYLE_FIELD, DecodeError, DecodeLimit, DecodeOptions,
    DecodeReport, IDENTIFIED_IDENTIFIER_FIELD, IDENTIFIED_STYLE_FIELD, MAX_REGISTRY_FACTS,
    SHEET_CHILDREN_FIELD, SHEET_IDENTIFIED_STYLES_FIELD, SHEET_PARENT_FIELD, SHEET_STYLES_FIELD,
    SHEET_VERSIONED_FIRST_FIELD, SHEET_VERSIONED_LAST_FIELD, StylesheetSnapshot,
    VERSIONED_CHILDREN_FIELD, VERSIONED_IDENTIFIED_STYLES_FIELD, VERSIONED_STYLES_FIELD,
    ensure_input, hash_identifier, parse_reference, scan_fields,
};

/// Decode one StylesheetArchive registry projection.
pub fn decode_stylesheet(
    source: &[u8],
    options: DecodeOptions,
) -> Result<StylesheetSnapshot<'_>, DecodeError> {
    Ok(decode_stylesheet_with_report(source, options)?.0)
}

/// Decode one StylesheetArchive registry projection with exact consumption.
pub fn decode_stylesheet_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(StylesheetSnapshot<'_>, DecodeReport), DecodeError> {
    ensure_input(source, options)?;
    let (snapshot, report) = scan_stylesheet(
        source,
        options.max_fields,
        options.max_work_bytes,
        options.recursion_limit,
        options.max_styles,
        None,
    )?;
    Ok((
        StylesheetSnapshot {
            source,
            style_count: snapshot.style_count,
            parent_identifier: snapshot.parent_identifier,
        },
        report,
    ))
}

#[derive(Debug, Clone, Copy)]
pub(super) struct StylesheetScan {
    pub(super) style_count: usize,
    pub(super) style_ids: [u64; MAX_REGISTRY_FACTS],
    pub(super) style_ids_len: usize,
    identified_name_hashes: [u64; MAX_REGISTRY_FACTS],
    identified_name_len: usize,
    identified_style_ids: [u64; MAX_REGISTRY_FACTS],
    identified_style_len: usize,
    child_edges: [(u64, u64); MAX_REGISTRY_FACTS],
    pub(super) child_edges_len: usize,
    pub(super) child_entry_parents: [u64; MAX_REGISTRY_FACTS],
    pub(super) child_entry_parent_len: usize,
    pub(super) parent_identifier: Option<u64>,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
}

impl StylesheetScan {
    pub(super) fn report(self, source_len: usize) -> DecodeReport {
        DecodeReport {
            input_bytes: source_len,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            ..Default::default()
        }
    }
}

pub(super) fn scan_stylesheet(
    source: &[u8],
    max_fields: usize,
    max_work: usize,
    max_depth: u32,
    max_styles: usize,
    reserved_style_identifier: Option<u64>,
) -> Result<(StylesheetScan, DecodeReport), DecodeError> {
    let options = DecodeOptions::new(
        source.len(),
        usize::MAX,
        max_fields,
        max_work,
        max_depth,
        max_styles,
    );
    let mut budget = Budget::new(options);
    let mut result = StylesheetScan {
        style_count: 0,
        style_ids: [0; MAX_REGISTRY_FACTS],
        style_ids_len: 0,
        identified_name_hashes: [0; MAX_REGISTRY_FACTS],
        identified_name_len: 0,
        identified_style_ids: [0; MAX_REGISTRY_FACTS],
        identified_style_len: 0,
        child_edges: [(0, 0); MAX_REGISTRY_FACTS],
        child_edges_len: 0,
        child_entry_parents: [0; MAX_REGISTRY_FACTS],
        child_entry_parent_len: 0,
        parent_identifier: None,
        fields: 0,
        work_bytes: 0,
        max_depth: 1,
    };
    let mut versioned_fields = [false; 16];
    scan_fields(source, 1, &mut budget, |field, budget| {
        match field.number {
            SHEET_STYLES_FIELD => {
                let id = parse_reference(field.length()?, 2, budget)?;
                if result.style_ids[..result.style_ids_len].contains(&id) {
                    return Err(DecodeError::invalid("duplicate stylesheet style"));
                }
                if result.style_count >= max_styles
                    || result.style_ids_len == result.style_ids.len()
                {
                    return Err(DecodeError::limit(DecodeLimit::Styles {
                        observed: result.style_count.saturating_add(1),
                        maximum: max_styles.min(MAX_REGISTRY_FACTS),
                    }));
                }
                result.style_ids[result.style_ids_len] = id;
                result.style_ids_len += 1;
                result.style_count += 1;
            },
            SHEET_IDENTIFIED_STYLES_FIELD => {
                let (name_hash, style_id) = parse_identified_entry(field.length()?, 2, budget)?;
                if result.identified_name_hashes[..result.identified_name_len].contains(&name_hash)
                {
                    return Err(DecodeError::invalid("duplicate identified style name"));
                }
                if result.identified_style_ids[..result.identified_style_len].contains(&style_id) {
                    return Err(DecodeError::invalid("duplicate identified style reference"));
                }
                if result.identified_name_len == MAX_REGISTRY_FACTS {
                    return Err(DecodeError::limit(DecodeLimit::Styles {
                        observed: result.identified_name_len.saturating_add(1),
                        maximum: max_styles.min(MAX_REGISTRY_FACTS),
                    }));
                }
                result.identified_name_hashes[result.identified_name_len] = name_hash;
                result.identified_style_ids[result.identified_style_len] = style_id;
                result.identified_name_len += 1;
                result.identified_style_len += 1;
            },
            SHEET_PARENT_FIELD => {
                if result.parent_identifier.is_some() {
                    return Err(DecodeError::invalid("duplicate stylesheet parent"));
                }
                result.parent_identifier = Some(parse_reference(field.length()?, 2, budget)?);
            },
            SHEET_CHILDREN_FIELD => {
                let (parent, children, children_len) =
                    parse_children_entry(field.length()?, 2, budget)?;
                if result.child_entry_parents[..result.child_entry_parent_len].contains(&parent) {
                    return Err(DecodeError::invalid(
                        "duplicate stylesheet parent-child entry",
                    ));
                }
                if result.child_entry_parent_len == MAX_REGISTRY_FACTS {
                    return Err(DecodeError::limit(DecodeLimit::Styles {
                        observed: result.child_entry_parent_len.saturating_add(1),
                        maximum: max_styles.min(MAX_REGISTRY_FACTS),
                    }));
                }
                result.child_entry_parents[result.child_entry_parent_len] = parent;
                result.child_entry_parent_len += 1;
                for child in children.into_iter().take(children_len) {
                    if result.child_edges[..result.child_edges_len].iter().any(
                        |(seen_parent, seen_child)| *seen_parent == parent && *seen_child == child,
                    ) {
                        return Err(DecodeError::invalid("duplicate stylesheet child edge"));
                    }
                    if result.child_edges[..result.child_edges_len].iter().any(
                        |(seen_parent, seen_child)| *seen_child == child && *seen_parent != parent,
                    ) {
                        return Err(DecodeError::invalid(
                            "stylesheet child has multiple parents",
                        ));
                    }
                    if result.child_edges_len == MAX_REGISTRY_FACTS {
                        return Err(DecodeError::limit(DecodeLimit::Styles {
                            observed: result.child_edges_len.saturating_add(1),
                            maximum: max_styles.min(MAX_REGISTRY_FACTS),
                        }));
                    }
                    result.child_edges[result.child_edges_len] = (parent, child);
                    result.child_edges_len += 1;
                }
            },
            SHEET_VERSIONED_FIRST_FIELD..=SHEET_VERSIONED_LAST_FIELD => {
                let index = usize::try_from(field.number - SHEET_VERSIONED_FIRST_FIELD)
                    .map_err(|_| DecodeError::invalid("versioned stylesheet field overflow"))?;
                if versioned_fields[index] {
                    return Err(DecodeError::invalid(
                        "duplicate versioned stylesheet registry",
                    ));
                }
                versioned_fields[index] = true;
                validate_versioned_styles(
                    field.length()?,
                    2,
                    budget,
                    max_styles,
                    reserved_style_identifier,
                )?;
            },
            _ => {},
        }
        Ok(())
    })?;
    for style_id in result.identified_style_ids[..result.identified_style_len].iter() {
        if !result.style_ids[..result.style_ids_len].contains(style_id) {
            return Err(DecodeError::invalid(
                "identified style is absent from stylesheet styles",
            ));
        }
    }
    for (parent, child) in result.child_edges[..result.child_edges_len].iter() {
        if !result.style_ids[..result.style_ids_len].contains(parent)
            || !result.style_ids[..result.style_ids_len].contains(child)
        {
            return Err(DecodeError::invalid(
                "stylesheet child edge references an unregistered style",
            ));
        }
    }
    if let Some(parent) = result.parent_identifier {
        if !result.style_ids[..result.style_ids_len].contains(&parent) {
            return Err(DecodeError::invalid(
                "stylesheet parent is absent from stylesheet styles",
            ));
        }
    }
    result.fields = budget.fields;
    result.work_bytes = budget.work;
    result.max_depth = budget.max_depth;
    Ok((result, result.report(source.len())))
}

fn validate_versioned_styles(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
    max_styles: usize,
    reserved_style_identifier: Option<u64>,
) -> Result<(), DecodeError> {
    let maximum = max_styles.min(MAX_REGISTRY_FACTS);
    let mut style_ids = [0u64; MAX_REGISTRY_FACTS];
    let mut style_ids_len = 0usize;
    let mut identified_name_hashes = [0u64; MAX_REGISTRY_FACTS];
    let mut identified_style_ids = [0u64; MAX_REGISTRY_FACTS];
    let mut identified_len = 0usize;
    let mut child_entry_parents = [0u64; MAX_REGISTRY_FACTS];
    let mut child_entry_parent_len = 0usize;
    let mut child_edges = [(0u64, 0u64); MAX_REGISTRY_FACTS];
    let mut child_edges_len = 0usize;

    scan_fields(source, depth, budget, |field, budget| {
        match field.number {
            VERSIONED_STYLES_FIELD => {
                let identifier = parse_reference(field.length()?, depth.saturating_add(1), budget)?;
                if reserved_style_identifier == Some(identifier) {
                    return Err(DecodeError::invalid(
                        "style identifier is reserved by a versioned registry",
                    ));
                }
                if style_ids[..style_ids_len].contains(&identifier) {
                    return Err(DecodeError::invalid("duplicate versioned stylesheet style"));
                }
                if style_ids_len >= maximum {
                    return Err(DecodeError::limit(DecodeLimit::Styles {
                        observed: style_ids_len.saturating_add(1),
                        maximum,
                    }));
                }
                style_ids[style_ids_len] = identifier;
                style_ids_len += 1;
            },
            VERSIONED_IDENTIFIED_STYLES_FIELD => {
                let (name_hash, style_id) =
                    parse_identified_entry(field.length()?, depth.saturating_add(1), budget)?;
                if identified_name_hashes[..identified_len].contains(&name_hash) {
                    return Err(DecodeError::invalid(
                        "duplicate versioned identified style name",
                    ));
                }
                if identified_style_ids[..identified_len].contains(&style_id) {
                    return Err(DecodeError::invalid(
                        "duplicate versioned identified style reference",
                    ));
                }
                if identified_len >= maximum {
                    return Err(DecodeError::limit(DecodeLimit::Styles {
                        observed: identified_len.saturating_add(1),
                        maximum,
                    }));
                }
                identified_name_hashes[identified_len] = name_hash;
                identified_style_ids[identified_len] = style_id;
                identified_len += 1;
            },
            VERSIONED_CHILDREN_FIELD => {
                let (parent, children, children_len) =
                    parse_children_entry(field.length()?, depth.saturating_add(1), budget)?;
                if child_entry_parents[..child_entry_parent_len].contains(&parent) {
                    return Err(DecodeError::invalid(
                        "duplicate versioned stylesheet parent-child entry",
                    ));
                }
                if child_entry_parent_len >= maximum {
                    return Err(DecodeError::limit(DecodeLimit::Styles {
                        observed: child_entry_parent_len.saturating_add(1),
                        maximum,
                    }));
                }
                child_entry_parents[child_entry_parent_len] = parent;
                child_entry_parent_len += 1;
                for child in children.into_iter().take(children_len) {
                    if child_edges[..child_edges_len]
                        .iter()
                        .any(|(seen_parent, seen_child)| {
                            *seen_parent == parent && *seen_child == child
                        })
                    {
                        return Err(DecodeError::invalid(
                            "duplicate versioned stylesheet child edge",
                        ));
                    }
                    if child_edges[..child_edges_len]
                        .iter()
                        .any(|(seen_parent, seen_child)| {
                            *seen_child == child && *seen_parent != parent
                        })
                    {
                        return Err(DecodeError::invalid(
                            "versioned stylesheet child has multiple parents",
                        ));
                    }
                    if child_edges_len >= maximum {
                        return Err(DecodeError::limit(DecodeLimit::Styles {
                            observed: child_edges_len.saturating_add(1),
                            maximum,
                        }));
                    }
                    child_edges[child_edges_len] = (parent, child);
                    child_edges_len += 1;
                }
            },
            _ => {},
        }
        Ok(())
    })?;

    for style_id in &identified_style_ids[..identified_len] {
        if !style_ids[..style_ids_len].contains(style_id) {
            return Err(DecodeError::invalid(
                "versioned identified style is absent from versioned styles",
            ));
        }
    }
    for (parent, child) in &child_edges[..child_edges_len] {
        if !style_ids[..style_ids_len].contains(parent)
            || !style_ids[..style_ids_len].contains(child)
        {
            return Err(DecodeError::invalid(
                "versioned child edge references an unregistered style",
            ));
        }
    }
    Ok(())
}

fn parse_identified_entry(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<(u64, u64), DecodeError> {
    let mut identifier_hash = None;
    let mut style_id = None;
    scan_fields(source, depth, budget, |field, budget| {
        match field.number {
            IDENTIFIED_IDENTIFIER_FIELD => {
                if identifier_hash.is_some() {
                    return Err(DecodeError::invalid(
                        "duplicate identified style identifier",
                    ));
                }
                let identifier = std::str::from_utf8(field.bytes()?)
                    .map_err(|_| DecodeError::invalid("invalid identified style identifier"))?;
                identifier_hash = Some(hash_identifier(identifier.as_bytes()));
            },
            IDENTIFIED_STYLE_FIELD => {
                if style_id.is_some() {
                    return Err(DecodeError::invalid("duplicate identified style reference"));
                }
                style_id = Some(parse_reference(
                    field.length()?,
                    depth.saturating_add(1),
                    budget,
                )?);
            },
            _ => {},
        }
        Ok(())
    })?;
    let (Some(identifier_hash), Some(style_id)) = (identifier_hash, style_id) else {
        return Err(DecodeError::invalid("identified style entry is incomplete"));
    };
    Ok((identifier_hash, style_id))
}

pub(super) fn parse_children_entry(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<(u64, [u64; MAX_REGISTRY_FACTS], usize), DecodeError> {
    let mut parent = false;
    let mut parent_identifier = 0;
    let mut children = [0u64; MAX_REGISTRY_FACTS];
    let mut children_len = 0usize;
    scan_fields(source, depth, budget, |field, budget| {
        match field.number {
            CHILDREN_PARENT_FIELD => {
                if parent {
                    return Err(DecodeError::invalid("duplicate style children parent"));
                }
                parent = true;
                parent_identifier =
                    parse_reference(field.length()?, depth.saturating_add(1), budget)?;
            },
            CHILDREN_STYLE_FIELD => {
                if children_len == MAX_REGISTRY_FACTS {
                    return Err(DecodeError::limit(DecodeLimit::Styles {
                        observed: children_len.saturating_add(1),
                        maximum: budget.options.max_styles.min(MAX_REGISTRY_FACTS),
                    }));
                }
                children[children_len] =
                    parse_reference(field.length()?, depth.saturating_add(1), budget)?;
                if children[..children_len].contains(&children[children_len]) {
                    return Err(DecodeError::invalid("duplicate style child reference"));
                }
                children_len += 1;
            },
            _ => {},
        }
        Ok(())
    })?;
    if !parent {
        return Err(DecodeError::invalid("style children entry has no parent"));
    }
    Ok((parent_identifier, children, children_len))
}
