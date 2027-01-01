//! Apply individual commands and retry the remaining assignments in warning mode.
use super::{
    Applied, BatchItem, Code, Edit, Error, ItemResult, Props, Result, TransactionError,
    Unsupported, Verb, dispatch,
};

#[cfg(any(feature = "docx", feature = "xlsx", feature = "xlsb", feature = "pptx"))]
use crate::format::chart::defaults::Notices;

// A transaction keeps its original failure until the isolated attempt
// rolls back. Restore the wire spelling after that rollback, before retry.
pub(super) fn wire_error(item: &BatchItem<'_>, error: Error) -> Error {
    if error.property_wire() == Some("content_type")
        && let Some(props) = &item.props
        && let Some((key, _)) = props
            .iter()
            .find(|(k, _)| k.eq_ignore_ascii_case("contentType"))
    {
        return error.with_property_wire(key.as_str());
    }
    if let Some(name @ ("latex" | "omml" | "mtef" | "progId")) = error.property_wire()
        && let Some(props) = &item.props
        && let Some((key, _)) = props
            .iter()
            .find(|(k, _)| k.eq_ignore_ascii_case(name))
            .or_else(|| {
                props
                    .iter()
                    .find(|(k, _)| name == "latex" && k.eq_ignore_ascii_case("formula"))
            })
        && key.as_str() != name
    {
        return error.with_property_wire(key.as_str());
    }
    error
}

pub(super) fn apply_item(
    format: Option<litchi_core::FileFormat>,
    edit: &mut Edit,
    verb: Verb,
    item: &BatchItem<'_>,
    unsupported: Unsupported,
    index: usize,
) -> Result<Applied> {
    let warn = unsupported == Unsupported::Warn
        && item.props.as_ref().is_some_and(|props| !props.is_empty())
        && (matches!(verb, Verb::Set | Verb::Add)
            || (format == Some(litchi_core::FileFormat::Docx)
                && matches!(verb, Verb::Remove | Verb::Move))
            || (format == Some(litchi_core::FileFormat::Xlsx)
                && (verb == Verb::Remove
                    || (verb == Verb::Import && item.kind.as_deref() == Some("cells")))));
    // A failed earlier find must not lend its count to this command.
    let _ = edit.take_matched();
    let result = if warn {
        apply_skipping(format, edit, verb, item, index)?
    } else {
        #[cfg(any(feature = "docx", feature = "xlsx", feature = "xlsb", feature = "pptx"))]
        let notices = Notices::begin();
        let mut warnings = Vec::new();
        let (path, changed) = edit
            .isolated(|edit| dispatch(format, edit, verb, item, (&mut warnings, index)))
            .map_err(|error| wire_error(item, error))?;
        // A blocked main story still refuses a strict command if nothing
        // changed. When the main story was empty, keep its successful
        // no-op and report any blocked secondary stories as warnings.
        #[cfg(feature = "docx")]
        if format == Some(litchi_core::FileFormat::Docx) && !warnings.is_empty() {
            // The action is supported. Pending markers are a limitation of
            // this document, distinct from an ignored chart default.
            // A text box disagreement is already a capability warning, even
            // when that box is the only pending work in the document.
            let blocked = !changed
                && warnings
                    .iter()
                    .any(|w| w.code() == Code::UnsupportedProperty);
            warnings = warnings
                .into_iter()
                .map(|issue| issue.caused_by_argument(Code::UnsupportedCapability))
                .collect();
            if blocked && edit.find("/revision[1]")?.is_some() {
                return Err(warnings
                    .remove(0)
                    .with_warnings(warnings.into_boxed_slice()));
            }
        }
        #[cfg(any(feature = "docx", feature = "xlsx", feature = "xlsb", feature = "pptx"))]
        if warnings.is_empty() {
            warnings = notices.collect(item.props.as_ref(), index).into_vec();
        }
        Applied {
            path: path.map(Box::new),
            changed,
            warnings: warnings.into_boxed_slice(),
            found: 0,
        }
        .with_matched(edit.take_matched())
    };
    #[cfg(feature = "ods")]
    let result = if verb == Verb::Remove && result.changed && !edit.lost_drawings().is_empty() {
        let mut warnings = result.warnings.into_vec();
        warnings.extend(edit.lost_drawings().iter().map(|text| {
            Error::new(Code::UnsupportedElement, text.clone())
                .with_format(litchi_core::FileFormat::Ods)
                .with_item(index)
        }));
        Applied {
            warnings: warnings.into_boxed_slice(),
            ..result
        }
    } else {
        result
    };
    #[cfg(feature = "odp")]
    if matches!(
        verb,
        Verb::Set | Verb::Add | Verb::Remove | Verb::Move | Verb::Swap
    ) && result.changed
        && !edit.odp_repairs().is_empty()
    {
        let mut warnings = result.warnings.into_vec();
        warnings.extend(odp_notices(edit.odp_repairs(), index));
        return Ok(Applied {
            warnings: warnings.into_boxed_slice(),
            ..result
        });
    }
    #[cfg(feature = "pptx")]
    if verb == Verb::Remove && result.changed && !edit.drawing_warnings().is_empty() {
        let mut warnings = result.warnings.into_vec();
        warnings.extend(edit.drawing_warnings().iter().map(|text| {
            Error::new(Code::UnsupportedElement, text.clone())
                .with_format(litchi_core::FileFormat::Pptx)
                .with_item(index)
        }));
        return Ok(Applied {
            warnings: warnings.into_boxed_slice(),
            ..result
        });
    }
    #[cfg(feature = "ppt")]
    if result.changed && !edit.animation_warnings(None).is_empty() {
        let mut warnings = result.warnings.into_vec();
        warnings.extend(animations(edit, index, false));
        return Ok(Applied {
            warnings: warnings.into_boxed_slice(),
            ..result
        });
    }
    #[cfg(feature = "xlsx")]
    if result.changed
        && edit.skipped_sort_anchors()
        && let Some((key, _)) = item
            .props
            .as_ref()
            .and_then(|props| props.iter().find(|(k, _)| k.eq_ignore_ascii_case("sort")))
    {
        let mut warnings = result.warnings.into_vec();
        warnings.push(
            Error::new(
                Code::UnsupportedElement,
                "sort left drawing objects in place that span rows or have unsafe anchors",
            )
            .with_property_wire(key.as_str())
            .with_format(litchi_core::FileFormat::Xlsx)
            .with_item(index),
        );
        return Ok(Applied {
            warnings: warnings.into_boxed_slice(),
            ..result
        });
    }
    #[cfg(any(
        feature = "doc",
        feature = "ppt",
        feature = "xls",
        feature = "xlsb",
        feature = "ods",
        feature = "odt",
        feature = "rtf"
    ))]
    if result.changed
        && let Some(warning) = step_warning(edit)
    {
        let mut warnings = result.warnings.into_vec();
        warnings.push(warning.with_item(index));
        return Ok(Applied {
            warnings: warnings.into_boxed_slice(),
            ..result
        });
    }
    Ok(result)
}

#[cfg(feature = "odp")]
pub(super) fn odp_notices(messages: &[&'static str], index: usize) -> impl Iterator<Item = Error> {
    messages.iter().map(move |&message| {
        Error::new(Code::UnsupportedElement, message)
            .with_format(litchi_core::FileFormat::Odp)
            .with_item(index)
    })
}

#[cfg(feature = "ppt")]
pub(super) fn animations(
    edit: &Edit,
    index: usize,
    joined: bool,
) -> impl Iterator<Item = Error> + '_ {
    edit.animation_warnings(joined.then_some(index))
        .iter()
        .map(move |text| {
            Error::new(Code::UnsupportedElement, text.clone())
                .with_format(litchi_core::FileFormat::Ppt)
                .with_item(index)
        })
}

// Direct Writer text replacement reports a structural refusal. In warning
// mode the named text assignment can be skipped independently of geometry.
pub(super) fn box_text_refusal(format: Option<litchi_core::FileFormat>, error: &Error) -> bool {
    use litchi_core::FileFormat;
    matches!(
        format,
        Some(FileFormat::Odt | FileFormat::Odm | FileFormat::Oth)
    ) && error.code() == Code::UnsupportedCapability
        && error
            .property_wire()
            .is_some_and(|k| k.eq_ignore_ascii_case("text"))
}

// A retry must remove all the conflicting spellings at once. Otherwise
// removing the first could make the second an unreported assignment.
fn record_skip(warnings: &mut Vec<Error>, error: Error, index: usize, _rest: &mut Props<'_>) {
    #[cfg(feature = "docx")]
    let first = warnings.len();
    warnings.push(error.with_item(index));
    #[cfg(feature = "docx")]
    {
        let extra = warnings[first].take_extra_spellings();
        if !extra.is_empty() {
            _rest.retain(&mut |key, _| !extra.iter().any(|s| key.eq_ignore_ascii_case(s)));
            for name in extra {
                warnings.push(warnings[first].clone().with_property_wire(name));
            }
        }
    }
}

/// A join rejects an unsupported key before staging any part of this
/// command. Offer the reduced set to the same run. If it cannot join,
/// ordinary dispatch retries the original item with its full warning policy.
pub(super) fn retry_join(
    format: Option<litchi_core::FileFormat>,
    edit: &mut Edit,
    path: &str,
    props: &Props<'_>,
    index: usize,
    mut error: Error,
) -> Result<Option<Applied>> {
    let mut warnings = Vec::new();
    let mut remaining = None;
    loop {
        if error.item().is_some() {
            return Err(error);
        }
        let Some(mut rest) = without_refused(format, remaining.as_ref().unwrap_or(props), &error)
        else {
            return Ok(None);
        };
        record_skip(&mut warnings, error, index, &mut rest);
        let changed = if rest.is_empty() {
            false
        } else {
            match edit.coalesce_set(path, &rest, index) {
                Ok(Some(changed)) => changed,
                Ok(None) => return Ok(None),
                Err(next) => {
                    remaining = Some(rest);
                    error = next.in_warning_mode();
                    continue;
                },
            }
        };
        #[cfg(feature = "ppt")]
        if changed {
            warnings.extend(animations(edit, index, true));
        }
        #[cfg(feature = "odp")]
        if changed {
            warnings.extend(odp_notices(edit.odp_removals(index), index));
        }
        return Ok(Some(Applied {
            path: None,
            changed,
            warnings: warnings.into_boxed_slice(),
            found: 0,
        }));
    }
}

/// An item can join a run after some of its properties were skipped, and fail
/// when the run is published. Its error then carries the skipped properties
/// ([`Error::warnings`]) as the error of an item applied on its own does.
pub(super) fn skipped_before(error: Error, results: &mut [ItemResult]) -> Error {
    if error.warnings().is_empty()
        && let Some(ItemResult::Applied(applied)) =
            error.item().and_then(|index| results.get_mut(index))
        && !applied.warnings.is_empty()
    {
        return error.with_warnings(std::mem::take(&mut applied.warnings));
    }
    error
}

/// What the latest native edit could not do although it succeeded.
#[cfg(any(
    feature = "doc",
    feature = "ppt",
    feature = "xls",
    feature = "xlsb",
    feature = "ods",
    feature = "odt",
    feature = "rtf"
))]
fn step_warning(edit: &Edit) -> Option<Error> {
    #[cfg(feature = "doc")]
    if edit.retained_doc_object() {
        return Some(Error::new(Code::UnsupportedElement,
            "The DOC ObjectPool may still contain embedded data because the removed object's owner could not be verified. Inspect the file in Word before sharing it.").with_format(litchi_core::FileFormat::Doc));
    }
    #[cfg(feature = "odt")]
    if edit.kept_index_entries() {
        return Some(Error::new(
            Code::UnsupportedProperty,
            "The index settings changed. Update the table of contents in LibreOffice Writer to refresh the displayed entries.",
        ));
    }

    #[cfg(feature = "rtf")]
    if let Some(warning) = edit.edit_warning() {
        return Some(warning.clone());
    }

    #[cfg(feature = "ods")]
    if let Some(displaced) = edit.calc_only_rule() {
        let message = if displaced.is_empty() {
            "The Excel copy of this ODS conditional format was not updated. LibreOffice Calc uses the sheet rule.".to_owned()
        } else {
            format!(
                "The worksheet limit removed Excel formatting for {displaced}. LibreOffice Calc still uses the sheet rules."
            )
        };
        return Some(
            Error::new(Code::UnsupportedCapability, message)
                .with_format(litchi_core::FileFormat::Ods),
        );
    }
    #[cfg(feature = "ppt")]
    if let Some(message) = edit.attachment_notice() {
        return Some(
            Error::new(Code::UnsupportedProperty, message)
                .with_format(litchi_core::FileFormat::Ppt),
        );
    }
    #[cfg(feature = "ppt")]
    if let Some(message) = edit.preview_warning() {
        return Some(
            Error::new(Code::StalePreview, message).with_format(litchi_core::FileFormat::Ppt),
        );
    }
    #[cfg(feature = "xls")]
    if let Some(rows) = edit.unfiltered_rows() {
        return Some(
            Error::new(
                Code::UnsupportedCapability,
                format!(
                    "the filter left {rows} rows as they are: their formulas have no stored result, and a ranking such as top does not count them"
                ),
            )
            .with_suggestion(
                "save the file in a spreadsheet application, then set reapply=true on the autofilter",
            )
            .with_format(litchi_core::FileFormat::Xls),
        );
    }
    #[cfg(feature = "xlsb")]
    if let Some(message) = edit.dropped_warning() {
        return Some(
            Error::new(Code::UnsupportedProperty, message)
                .with_format(litchi_core::FileFormat::Xlsb),
        );
    }
    None
}

/// [`Unsupported::Warn`]: run the item; while its target refuses one of its
/// properties with `unsupported_property`, drop that property (every
/// assignment of it) and run again. Each attempt is isolated, so only the
/// final, successful attempt leaves changes. The loop ends because every
/// retry removes at least one assignment. When the reduced command fails
/// for another reason, its error carries the skipped properties
/// ([`Error::warnings`]).
fn apply_skipping(
    format: Option<litchi_core::FileFormat>,
    edit: &mut Edit,
    verb: Verb,
    item: &BatchItem<'_>,
    index: usize,
) -> Result<Applied> {
    #[cfg(feature = "xlsx")]
    let mut added = None;
    #[cfg(feature = "xlsx")]
    let mut verb = verb;
    let mut warnings = Vec::new();
    let mut current: Option<BatchItem<'_>> = None;
    #[cfg(feature = "xlsx")]
    if verb == Verb::Import
        && let Some(props) = &item.props
    {
        // A single import can cover thousands of cells. Collect unknown
        // cell properties before retrying any native operation.
        let unknown = crate::format::xlsx::write::dump::unknown_cell_key;
        if props.iter().any(|(k, _)| unknown(k.as_str()).is_some()) {
            let mut filtered = item.clone();
            if let Some(props) = &mut filtered.props {
                props.retain(&mut |k, _| {
                    if let Some(error) = unknown(k) {
                        warnings.push(error.with_item(index));
                        false
                    } else {
                        true
                    }
                });
            }
            current = Some(filtered);
        }
    }
    loop {
        let attempt = current.as_ref().unwrap_or(item);
        let props = attempt.props.as_ref();
        // A refused shift must never turn into an unshifted deletion.
        if matches!(verb, Verb::Set | Verb::Remove | Verb::Import)
            && props.is_none_or(Props::is_empty)
        {
            // OfficeCLI applies nothing and reports the skipped properties.
            return Ok(Applied {
                path: None,
                changed: false,
                warnings: warnings.into_boxed_slice(),
                found: 0,
            });
        }
        #[cfg(any(feature = "docx", feature = "xlsx", feature = "xlsb", feature = "pptx"))]
        let notices = Notices::begin();
        let error = match edit
            .isolated(|edit| dispatch(format, edit, verb, attempt, (&mut warnings, index)))
        {
            Ok((path, changed)) => {
                #[cfg(any(
                    feature = "docx",
                    feature = "xlsx",
                    feature = "xlsb",
                    feature = "pptx"
                ))]
                notices.append(props, index, &mut warnings);
                #[cfg(feature = "xlsx")]
                let path = path.or(added);
                return Ok(Applied {
                    path: path.map(Box::new),
                    changed,
                    warnings: warnings.into_boxed_slice(),
                    found: 0,
                }
                .with_matched(edit.take_matched()));
            },
            Err(error) => wire_error(attempt, error).in_warning_mode(),
        };
        #[cfg(feature = "docx")]
        if format == Some(litchi_core::FileFormat::Docx)
            && matches!(verb, Verb::Add | Verb::Set | Verb::Remove | Verb::Move)
            && crate::format::docx::warnings::blocked_tracking(
                attempt,
                &error,
                index,
                &mut warnings,
            )
        {
            return Ok(Applied {
                path: None,
                changed: false,
                warnings: warnings.into_boxed_slice(),
                found: 0,
            });
        }
        #[cfg(feature = "docx")]
        if format == Some(litchi_core::FileFormat::Docx)
            && verb == Verb::Set
            && error.code() == Code::UnsupportedProperty
            && error
                .property_wire()
                .is_some_and(|k| k.eq_ignore_ascii_case("text"))
            && let Some((skipped, changed)) = edit.retry_box_text(attempt)?
        {
            warnings.extend(skipped.into_iter().map(|e| e.with_item(index)));
            return Ok(Applied {
                path: None,
                changed,
                warnings: warnings.into_boxed_slice(),
                found: 0,
            });
        }
        #[cfg(feature = "docx")]
        if format == Some(litchi_core::FileFormat::Docx)
            && matches!(verb, Verb::Set | Verb::Move)
            && let Some(rest) =
                crate::format::docx::warnings::retry(attempt, &error, index, &mut warnings)
        {
            let mut next = attempt.clone();
            next.props = Some(rest);
            current = Some(next);
            continue;
        }
        // The typed metadata setters retain their format-level refusal
        // for fields the format lacks. A command can skip a named field.
        let error = if verb == Verb::Set
            && attempt
                .path
                .as_deref()
                .is_some_and(|p| p.eq_ignore_ascii_case("/metadata"))
            && error.code() == Code::UnsupportedCapability
            && let Some(key) = error.property_wire()
        {
            Error::new(Code::UnsupportedProperty, error.message().to_owned())
                .with_property_wire(key)
        } else {
            error
        };
        let error = if box_text_refusal(format, &error) {
            Error::new(Code::UnsupportedProperty, error.message().to_owned())
                .with_format(format.unwrap_or(litchi_core::FileFormat::Odt))
                .with_property_wire(error.property_wire().unwrap_or("text"))
        } else if let Some(key) = style_warning(attempt, format, &error) {
            Error::new(Code::UnsupportedProperty, error.message().to_owned())
                .with_format(litchi_core::FileFormat::Pptx)
                .with_property_wire(key)
        } else {
            error
        };
        // Layout refusals identify one independent key. Keep the other
        // assignments when a page fit cannot be used, including on add.
        #[cfg(feature = "xlsx")]
        let error = if format == Some(litchi_core::FileFormat::Xlsx)
            && let Some(key) = error.property_wire()
            && ((verb == Verb::Set && error.code() == Code::DocumentProtected)
                || (error.code() == Code::InvalidValue && key.eq_ignore_ascii_case("fitToPage")))
        {
            error.caused_by_argument(Code::UnsupportedProperty)
        } else {
            error
        };
        #[cfg(any(feature = "xls", feature = "xlsb"))]
        let error = formula_warning(format, attempt, error);
        // Registry validation may report a canonical spelling. A warning
        // must identify the exact field it skipped in the caller's input.
        let error = match (props, error.property_wire()) {
            (Some(props), Some(name))
                if format == Some(litchi_core::FileFormat::Pptx)
                    && matches!(name, "notes" | "text") =>
            {
                match props
                    .iter()
                    .find(|(k, _)| k.as_str().eq_ignore_ascii_case(name))
                {
                    Some((key, _)) => error.with_property_wire(key.as_str()),
                    None => error,
                }
            },
            _ => error,
        };
        // A table cannot be made without its range, so the refusal of the
        // range is the error of the command.
        #[cfg(feature = "xlsb")]
        let vital = format == Some(litchi_core::FileFormat::Xlsb)
            && verb == Verb::Add
            && (item.kind.as_deref()).is_some_and(|kind| {
                kind.eq_ignore_ascii_case("table") || kind.eq_ignore_ascii_case("listobject")
            })
            && (error.property_wire()).is_some_and(crate::format::xlsb::is_range);
        #[cfg(not(feature = "xlsb"))]
        let vital = false;
        // A repeated chart format key can be skipped on add to keep the chart.
        #[cfg(any(feature = "docx", feature = "xlsx", feature = "xlsb", feature = "pptx"))]
        let error = if verb == Verb::Add && Notices::is_duplicate() {
            error.caused_by_argument(Code::UnsupportedProperty)
        } else {
            error
        };
        let rest = props
            .filter(|_| !vital)
            .and_then(|props| without_refused(format, props, &error));
        let Some(rest) = rest else {
            // The command failed for another reason after skipping: the
            // error is that of the reduced command, so it carries what was
            // skipped (`Error::warnings`) rather than hiding the cause.
            return Err(if warnings.is_empty() {
                error
            } else {
                error.with_warnings(warnings.into_boxed_slice())
            });
        };
        warnings.try_reserve(1).map_err(|source| {
            Error::from(TransactionError::Allocation { source }).with_item(index)
        })?;
        let mut rest = rest;
        #[cfg(feature = "xlsx")]
        let retry_array = format == Some(litchi_core::FileFormat::Xlsx)
            && error
                .property_wire()
                .is_some_and(|key| key.eq_ignore_ascii_case("arrayformula"));
        record_skip(&mut warnings, error, index, &mut rest);
        let mut next = attempt.clone();
        next.props = Some(rest);
        // A range on a cell add is meaningful only with the array expression.
        // Retry its independent assignments on the original rectangle.
        #[cfg(feature = "xlsx")]
        if retry_array
            && (verb == Verb::Set
                || item
                    .kind
                    .as_deref()
                    .is_some_and(|k| k.eq_ignore_ascii_case("cell")))
            && let Some(parent) = attempt.parent.as_deref().or(attempt.path.as_deref())
            && let Ok(target) = edit.get(parent)
            && let Some(node) = target.as_xlsx()
            && let Some((path, anchor)) = node.array_retry(&mut next)?
        {
            if verb == Verb::Add {
                added = Some(anchor);
            }
            verb = Verb::Set;
            let mut set = BatchItem::new("set");
            set.path = Some(path.into());
            set.props = next.props;
            next = set;
        }
        current = Some(next);
    }
}

// Keep strict scalar errors for ordinary callers. In warning mode a
// partially supported shape style must not prevent the rest of the edit.
pub(super) fn style_warning<'a>(
    _item: &'a BatchItem<'_>,
    _format: Option<litchi_core::FileFormat>,
    _error: &Error,
) -> Option<&'a str> {
    #[cfg(feature = "pptx")]
    if _format == Some(litchi_core::FileFormat::Pptx)
        && matches!(
            _error.code(),
            Code::InvalidValue | Code::UnsupportedProperty
        )
    {
        let key = _error.property_wire()?;
        if crate::format::pptx::write::style_warning(
            _item,
            key,
            _error.code() == Code::InvalidValue,
        ) {
            return _item
                .props
                .as_ref()?
                .iter()
                .map(|(k, _)| k.as_str())
                .find(|k| {
                    k.eq_ignore_ascii_case(key) || crate::format::pptx::write::names_style(k, key)
                });
        }
    }
    None
}

/// `props` without the property `error` refused, when `error` is an
/// `unsupported_property` refusal naming one of them.
pub(super) fn without_refused<'a>(
    format: Option<litchi_core::FileFormat>,
    props: &Props<'a>,
    error: &Error,
) -> Option<Props<'a>> {
    if error.code() != Code::UnsupportedProperty {
        return None;
    }
    let refused = error.property_wire()?;
    let skipped = |key: &crate::Key<'_>| key.as_str().eq_ignore_ascii_case(refused);
    if !props.iter().any(|(key, _)| skipped(key)) {
        // The refusal names a canonical property the caller spelled with an
        // alias, or something that is not one of the props: never guess.
        return None;
    }
    // A chart rejects the later assignment. Keep the first when the
    // rejected spelling occurs more than once, just as for two aliases.
    #[cfg(any(feature = "docx", feature = "xlsx", feature = "xlsb", feature = "pptx"))]
    let mut keep_first =
        Notices::is_duplicate() && props.iter().filter(|(k, _)| skipped(k)).nth(1).is_some();
    #[cfg(not(any(feature = "docx", feature = "xlsx", feature = "xlsb", feature = "pptx")))]
    let mut keep_first = false;
    // RTF diagnoses repeated assignments. Retry with the last spelling
    // and value so a repeated key does not lose both assignments.
    let mut remaining = if format == Some(litchi_core::FileFormat::Rtf) {
        props.iter().filter(|(key, _)| skipped(key)).count()
    } else {
        0
    };
    let keep_last = remaining > 1;
    Some(
        props
            .iter()
            .filter(|(key, _)| {
                if !skipped(key) || std::mem::take(&mut keep_first) {
                    return true;
                }
                remaining = remaining.saturating_sub(1);
                keep_last && remaining == 0
            })
            .map(|(key, value)| (key.clone(), value.clone()))
            .collect(),
    )
}

// A failed coalesced set needs the same key spelling and classification
// as a standalone command, even for a conflict with another cell property.
pub(super) fn formula_refusal(format: Option<litchi_core::FileFormat>, error: &Error) -> bool {
    use litchi_core::FileFormat;
    matches!(format, Some(FileFormat::Xls | FileFormat::Xlsb))
        && error
            .property_wire()
            .is_some_and(|name| name.eq_ignore_ascii_case("formula"))
}

// Only inspect a formula after the binary writer has refused it. Preserve
// strict caller errors for malformed input, including numeric overflow.
#[cfg(any(feature = "xls", feature = "xlsb"))]
fn formula_warning(
    format: Option<litchi_core::FileFormat>,
    item: &BatchItem<'_>,
    error: Error,
) -> Error {
    let Some(format) = format.filter(|_| formula_refusal(format, &error)) else {
        return error;
    };
    if item
        .kind
        .as_deref()
        .is_some_and(|kind| !kind.eq_ignore_ascii_case("cell"))
    {
        return error;
    }
    let Some((key, value)) = item.props.as_ref().and_then(|props| {
        props
            .iter()
            .find(|(key, _)| key.as_str().eq_ignore_ascii_case("formula"))
    }) else {
        return error;
    };
    let valid = |text: &str| {
        use litchi_sheet::formula::Expr;
        // TABLE has its own input-cell grammar. A general expression
        // parser would also accept missing or out-of-grid inputs.
        if crate::format::workbook::formula_input::table_arguments(text.trim_start()).is_some() {
            return false;
        }
        let text = crate::format::workbook::formula_input::expression(text);
        !text.starts_with('=')
            && text.encode_utf16().count() <= 8192
            && litchi_sheet::formula::text::parse(text)
                .is_ok_and(|expr| !matches!(expr, Expr::Number(_) | Expr::Text(_)))
    };
    if matches!(
        error.code(),
        Code::InvalidValue | Code::UnsupportedCapability
    ) && value.as_text().is_some_and(valid)
    {
        return Error::new(
            Code::UnsupportedProperty,
            "this formula cannot be encoded by the binary workbook writer",
        )
        .with_format(format)
        .with_property_wire(key.as_str());
    }
    error.with_property_wire(key.as_str())
}
