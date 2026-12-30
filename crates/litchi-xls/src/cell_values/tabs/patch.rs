//! Durable semantic operations on the complete BoundSheet catalog.
use crate::cell_values::{
    Edit, Error, Result, Selector, SemanticPatch, Snapshot, patch_error, rename,
    semantic_patch_limits, tabs,
};
use litchi_core::Position;
use litchi_core::patch::{
    BlobBundle, Patch as CorePatch, PatchOperation, Reversible, ReversibleOperation,
};
use std::collections::BTreeMap;

impl SemanticPatch {
    pub(in crate::cell_values) fn from_tab_change(change: &tabs::TabChange) -> Result<Self> {
        let limits = semantic_patch_limits();
        let names = |names: &[String]| {
            serde_json::Value::Array(
                names
                    .iter()
                    .cloned()
                    .map(serde_json::Value::String)
                    .collect(),
            )
        };
        let preconditions = |names_value: serde_json::Value| {
            let mut map = BTreeMap::new();
            map.insert("tab_names".to_string(), names_value);
            map
        };
        let (forward, inverse) = match &change.kind {
            tabs::TabChangeKind::Reorder { order, movement } => {
                let mut inverse_order = vec![0_usize; order.len()];
                for (new, old) in order.iter().enumerate() {
                    inverse_order[*old] = new;
                }
                let mut forward = PatchOperation::new(
                    limits,
                    "sheet.reorder",
                    tabs::SEMANTIC_TARGET.to_string(),
                    preconditions(names(&change.source_names)),
                    serde_json::json!(order),
                )
                .map_err(patch_error)?;
                let mut inverse = PatchOperation::new(
                    limits,
                    "sheet.reorder",
                    tabs::SEMANTIC_TARGET.to_string(),
                    preconditions(names(&change.target_names)),
                    serde_json::json!(inverse_order),
                )
                .map_err(patch_error)?;
                movement.write(&mut forward, &mut inverse, &inverse_order);
                (Ok(forward), Ok(inverse))
            },
            tabs::TabChangeKind::Rename {
                position,
                name,
                links,
            } => {
                let target = tabs::semantic_tab_target(*position);
                let op = "tab.rename";
                (
                    PatchOperation::new(
                        limits,
                        op,
                        target.clone(),
                        preconditions(names(&change.source_names)),
                        rename::value(name, &links.restore),
                    ),
                    PatchOperation::new(
                        limits,
                        op,
                        target,
                        preconditions(names(&change.target_names)),
                        rename::value(&change.source_names[*position], &links.source),
                    ),
                )
            },
            tabs::TabChangeKind::Insert {
                position,
                name,
                copy,
            } => {
                let target = tabs::semantic_tab_target(*position);
                let mut inverse_preconditions = preconditions(names(&change.target_names));
                let mut value = serde_json::json!({ "name": name });
                if let Some(from) = copy {
                    value["from"] = (*from).into();
                    let catalog = tabs::catalog(&change.workbook)?;
                    inverse_preconditions.insert(
                        "fingerprint".into(),
                        tabs::fingerprint(&change.workbook, &catalog[*position]).into(),
                    );
                } else {
                    inverse_preconditions.insert("empty".into(), true.into());
                }
                (
                    PatchOperation::new(
                        limits,
                        "sheet.insert",
                        target.clone(),
                        preconditions(names(&change.source_names)),
                        value,
                    ),
                    PatchOperation::new(
                        limits,
                        "sheet.remove",
                        target,
                        inverse_preconditions,
                        serde_json::json!({ "name": name }),
                    ),
                )
            },
            tabs::TabChangeKind::Remove {
                position,
                name,
                fingerprint,
                ..
            } => {
                let target = tabs::semantic_tab_target(*position);
                let mut forward_preconditions = preconditions(names(&change.source_names));
                forward_preconditions.insert(
                    "fingerprint".to_string(),
                    serde_json::Value::String(fingerprint.clone()),
                );
                (
                    PatchOperation::new(
                        limits,
                        "sheet.remove",
                        target.clone(),
                        forward_preconditions,
                        serde_json::json!({ "name": name }),
                    ),
                    PatchOperation::new(
                        limits,
                        "sheet.restore",
                        target,
                        preconditions(names(&change.target_names)),
                        serde_json::json!({ "name": name, "fingerprint": fingerprint }),
                    ),
                )
            },
        };
        let mut pair =
            ReversibleOperation::new(forward.map_err(patch_error)?, inverse.map_err(patch_error)?);
        change.caches.attach(&mut pair);
        let operations = vec![pair];
        let inner = CorePatch::<Reversible>::new(
            limits,
            "litchi-xls.cell-values",
            operations,
            BlobBundle::new(limits.blobs()),
            BlobBundle::new(limits.blobs()),
        )
        .map_err(patch_error)?;
        Ok(Self { inner })
    }
}

pub(in crate::cell_values) fn is_tab_operation(op: &str) -> bool {
    matches!(
        op,
        "sheet.reorder" | "sheet.insert" | "sheet.remove" | "sheet.restore" | "tab.rename"
    )
}

pub(in crate::cell_values) fn apply_tab_semantic(
    source: &Snapshot,
    transaction: &mut Edit,
    operation: &PatchOperation,
) -> Result<()> {
    let catalog = tabs::catalog(&source.inner.workbook_stream)?;
    let expected = operation
        .preconditions
        .get("tab_names")
        .and_then(serde_json::Value::as_array)
        .ok_or_else(|| Error::InvalidData("tab patch has no tab-name precondition".into()))?;
    if expected.len() != catalog.len()
        || expected
            .iter()
            .zip(&catalog)
            .any(|(name, tab)| name.as_str() != Some(tab.name.as_str()))
    {
        return Err(Error::PatchConflict {
            operation: "edit cells",
            reason: "tab patch precondition does not match the workbook tab catalog",
        });
    }
    let name = || {
        operation
            .value
            .get("name")
            .and_then(serde_json::Value::as_str)
            .ok_or_else(|| Error::InvalidData("tab patch has no sheet name".into()))
    };
    match operation.op.as_str() {
        "sheet.reorder" => {
            if operation.target != tabs::SEMANTIC_TARGET {
                return Err(Error::InvalidData("tab reorder target is malformed".into()));
            }
            let order = operation
                .value
                .as_array()
                .ok_or_else(|| Error::InvalidData("tab reorder value is not a list".into()))?
                .iter()
                .map(|value| {
                    value
                        .as_u64()
                        .and_then(|value| usize::try_from(value).ok())
                        .ok_or_else(|| Error::InvalidData("tab reorder position is invalid".into()))
                })
                .collect::<Result<Vec<_>>>()?;
            let movement = tabs::Movement::read(operation, &order)?;
            let order: Vec<_> = order.into_iter().map(Selector::from).collect();
            transaction.reorder(&order, movement)
        },
        "tab.rename" => {
            let position = tabs::parse_semantic_tab_target(&operation.target)?;
            let (name, restore) = rename::parse(&operation.value)?;
            transaction.rename_tab(position.into(), name, restore.cloned().unwrap_or_default())
        },
        "sheet.insert" => {
            let position = tabs::parse_semantic_tab_target(&operation.target)?;
            let copy = operation
                .value
                .get("from")
                .map(|from| {
                    from.as_u64()
                        .and_then(|v| usize::try_from(v).ok())
                        .ok_or_else(|| Error::InvalidData("invalid sheet copy source".into()))
                })
                .transpose()?;
            transaction.insert_tab(Position::new(position), name()?, copy)
        },
        "sheet.remove" => {
            let position = tabs::parse_semantic_tab_target(&operation.target)?;
            let tab = catalog
                .get(position)
                .ok_or_else(|| Error::WorksheetNotFound("tab patch position".into()))?;
            if tab.name != name()? {
                return Err(Error::PatchConflict {
                    operation: "edit cells",
                    reason: "tab removal precondition names another tab",
                });
            }
            if let Some(fingerprint) = operation.preconditions.get("fingerprint") {
                if fingerprint.as_str()
                    != Some(tabs::fingerprint(&source.inner.workbook_stream, tab).as_str())
                {
                    return Err(Error::PatchConflict {
                        operation: "edit cells",
                        reason: "tab removal precondition does not match the tab content",
                    });
                }
            } else if operation.preconditions.get("empty") == Some(&serde_json::Value::Bool(true)) {
                let empty = source
                    .resolve_sheet(Selector::Position(Position::new(position)))?
                    .is_some_and(|sheet| source.inner.sheets[sheet].entries.is_empty());
                if !empty {
                    return Err(Error::PatchConflict {
                        operation: "edit cells",
                        reason: "tab removal precondition requires an empty worksheet",
                    });
                }
            } else {
                return Err(Error::InvalidData(
                    "tab removal patch has no content precondition".into(),
                ));
            }
            transaction.remove_sheet(Selector::Position(Position::new(position)))
        },
        _ => Err(Error::UnsupportedFeature(
            "restoring a removed worksheet requires the exact artifact patch".into(),
        )),
    }
}
