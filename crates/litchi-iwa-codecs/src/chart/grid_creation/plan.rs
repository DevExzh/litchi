use super::{
    ChartGridCreationRequest, ENTRY_INDEX_FIELD, ENTRY_UNIQUE_ID_FIELD, EncodeError, EncodeLimit,
    EncodeOptions, ExecutionLimits, ExecutionRequirements, GRID_COLUMN_NAME_FIELD,
    GRID_ID_MAP_FIELD, GRID_ROW_FIELD, GRID_ROW_NAME_FIELD, GRID_VALUE_FIELD, ID_MAP_COLUMN_FIELD,
    ID_MAP_ROW_FIELD, InvalidInput, MAX_DEPTH, OUTPUT_ALLOCATIONS, UUID_BYTES, checked_add,
    entry_payload_len, message_field_len, overflow_limit, scalar_value_encoded_len, size_of,
    string_field_len, varint_field_len,
};

pub(super) fn plan_request(
    request: ChartGridCreationRequest<'_>,
    options: EncodeOptions,
) -> Result<ExecutionRequirements, EncodeError> {
    if options.max_depth < MAX_DEPTH {
        return Err(EncodeError::Limit(EncodeLimit::Nesting {
            observed: MAX_DEPTH,
            maximum: options.max_depth,
        }));
    }

    let row_count = request.row_labels.len();
    let column_count = request.column_labels.len();
    if row_count == 0 {
        return Err(EncodeError::InvalidInput(InvalidInput::EmptyRows));
    }
    if column_count == 0 {
        return Err(EncodeError::InvalidInput(InvalidInput::EmptyColumns));
    }
    if request.values.len() != row_count {
        return Err(EncodeError::InvalidInput(InvalidInput::RowCountMismatch {
            expected: row_count,
            actual: request.values.len(),
        }));
    }
    check_index(row_count - 1, "row")?;
    check_index(column_count - 1, "column")?;

    let labels = row_count.checked_add(column_count).ok_or_else(|| {
        overflow_limit(EncodeLimit::Labels {
            observed: usize::MAX,
            maximum: options.max_labels,
        })
    })?;
    let cells = row_count.checked_mul(column_count).ok_or_else(|| {
        overflow_limit(EncodeLimit::Cells {
            observed: usize::MAX,
            maximum: options.max_cells,
        })
    })?;
    if cells > options.max_cells {
        return Err(EncodeError::Limit(EncodeLimit::Cells {
            observed: cells,
            maximum: options.max_cells,
        }));
    }
    if labels > options.max_labels {
        return Err(EncodeError::Limit(EncodeLimit::Labels {
            observed: labels,
            maximum: options.max_labels,
        }));
    }
    if OUTPUT_ALLOCATIONS > options.max_allocations {
        return Err(EncodeError::Limit(EncodeLimit::Allocations {
            observed: OUTPUT_ALLOCATIONS,
            maximum: options.max_allocations,
        }));
    }

    // Reject zero or tiny field/work/output policies from dimensions alone.
    // This keeps a hostile request from forcing a complete label/value/map
    // walk merely to discover that it could never be admitted.
    let minimum_fields = labels
        .checked_mul(4)
        .and_then(|value| value.checked_add(row_count))
        .and_then(|value| value.checked_add(cells))
        .and_then(|value| value.checked_add(1))
        .ok_or_else(|| {
            overflow_limit(EncodeLimit::Fields {
                observed: usize::MAX,
                maximum: options.max_fields,
            })
        })?;
    if minimum_fields > options.max_fields {
        return Err(EncodeError::Limit(EncodeLimit::Fields {
            observed: minimum_fields,
            maximum: options.max_fields,
        }));
    }
    let minimum_output = minimum_output_len(row_count, column_count)?;
    if minimum_output > options.max_output_bytes {
        return Err(EncodeError::Limit(EncodeLimit::Output {
            observed: minimum_output,
            maximum: options.max_output_bytes,
        }));
    }
    if minimum_output > options.max_scratch_bytes {
        return Err(EncodeError::Limit(EncodeLimit::Scratch {
            observed: minimum_output,
            maximum: options.max_scratch_bytes,
        }));
    }
    let minimum_request_bytes = size_of::<ChartGridCreationRequest<'_>>()
        .checked_add(labels.checked_mul(size_of::<String>()).ok_or_else(|| {
            overflow_limit(EncodeLimit::Retained {
                observed: usize::MAX,
                maximum: options.max_retained_bytes,
            })
        })?)
        .and_then(|bytes| bytes.checked_add(row_count.checked_mul(size_of::<Vec<Option<f64>>>())?))
        .and_then(|bytes| bytes.checked_add(cells.checked_mul(size_of::<Option<f64>>())?))
        .ok_or_else(|| {
            overflow_limit(EncodeLimit::Retained {
                observed: usize::MAX,
                maximum: options.max_retained_bytes,
            })
        })?;
    if minimum_request_bytes
        .checked_add(minimum_output)
        .is_none_or(|bytes| bytes > options.max_retained_bytes)
    {
        let observed = minimum_request_bytes.saturating_add(minimum_output);
        return Err(EncodeError::Limit(EncodeLimit::Retained {
            observed,
            maximum: options.max_retained_bytes,
        }));
    }
    let minimum_work = minimum_request_bytes
        .checked_add(minimum_output)
        .and_then(|work| work.checked_add(minimum_fields))
        .ok_or_else(|| {
            overflow_limit(EncodeLimit::Work {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
    if minimum_work > options.max_work_bytes {
        return Err(EncodeError::Limit(EncodeLimit::Work {
            observed: minimum_work,
            maximum: options.max_work_bytes,
        }));
    }

    let mut text_bytes = 0usize;
    let mut output_bytes = 0usize;
    let mut fields = 0usize;
    let mut plan_work = 0usize;

    for label in request.row_labels {
        text_bytes = checked_add(
            text_bytes,
            label.len(),
            EncodeLimit::Text {
                observed: usize::MAX,
                maximum: options.max_text_bytes,
            },
        )?;
        output_bytes = checked_add(
            output_bytes,
            string_field_len(GRID_ROW_NAME_FIELD, label.len())?,
            EncodeLimit::Output {
                observed: usize::MAX,
                maximum: options.max_output_bytes,
            },
        )?;
        fields = checked_add(
            fields,
            1,
            EncodeLimit::Fields {
                observed: usize::MAX,
                maximum: options.max_fields,
            },
        )?;
        check_partial_limits(
            text_bytes,
            options.max_text_bytes,
            EncodeLimit::Text {
                observed: text_bytes,
                maximum: options.max_text_bytes,
            },
        )?;
        check_partial_limits(
            output_bytes,
            options.max_output_bytes,
            EncodeLimit::Output {
                observed: output_bytes,
                maximum: options.max_output_bytes,
            },
        )?;
        check_partial_limits(
            fields,
            options.max_fields,
            EncodeLimit::Fields {
                observed: fields,
                maximum: options.max_fields,
            },
        )?;
        charge_work(
            &mut plan_work,
            label
                .len()
                .checked_add(string_field_len(GRID_ROW_NAME_FIELD, label.len())?)
                .ok_or_else(|| {
                    overflow_limit(EncodeLimit::Work {
                        observed: usize::MAX,
                        maximum: options.max_work_bytes,
                    })
                })?,
            options.max_work_bytes,
        )?;
    }
    for label in request.column_labels {
        text_bytes = checked_add(
            text_bytes,
            label.len(),
            EncodeLimit::Text {
                observed: usize::MAX,
                maximum: options.max_text_bytes,
            },
        )?;
        output_bytes = checked_add(
            output_bytes,
            string_field_len(GRID_COLUMN_NAME_FIELD, label.len())?,
            EncodeLimit::Output {
                observed: usize::MAX,
                maximum: options.max_output_bytes,
            },
        )?;
        fields = checked_add(
            fields,
            1,
            EncodeLimit::Fields {
                observed: usize::MAX,
                maximum: options.max_fields,
            },
        )?;
        check_partial_limits(
            text_bytes,
            options.max_text_bytes,
            EncodeLimit::Text {
                observed: text_bytes,
                maximum: options.max_text_bytes,
            },
        )?;
        check_partial_limits(
            output_bytes,
            options.max_output_bytes,
            EncodeLimit::Output {
                observed: output_bytes,
                maximum: options.max_output_bytes,
            },
        )?;
        check_partial_limits(
            fields,
            options.max_fields,
            EncodeLimit::Fields {
                observed: fields,
                maximum: options.max_fields,
            },
        )?;
        charge_work(
            &mut plan_work,
            label
                .len()
                .checked_add(string_field_len(GRID_COLUMN_NAME_FIELD, label.len())?)
                .ok_or_else(|| {
                    overflow_limit(EncodeLimit::Work {
                        observed: usize::MAX,
                        maximum: options.max_work_bytes,
                    })
                })?,
            options.max_work_bytes,
        )?;
    }

    for (row_index, row) in request.values.iter().enumerate() {
        if row.len() != column_count {
            return Err(EncodeError::InvalidInput(
                InvalidInput::ColumnCountMismatch {
                    row: row_index,
                    expected: column_count,
                    actual: row.len(),
                },
            ));
        }
        let mut row_payload = 0usize;
        for (column_index, value) in row.iter().enumerate() {
            if value.is_some_and(|number| !number.is_finite()) {
                return Err(EncodeError::InvalidInput(InvalidInput::NonFiniteNumeric {
                    row: row_index,
                    column: column_index,
                }));
            }
            let scalar_bytes = scalar_value_encoded_len(*value)?;
            let value_bytes = message_field_len(GRID_VALUE_FIELD, scalar_bytes)?;
            row_payload = checked_add(
                row_payload,
                value_bytes,
                EncodeLimit::Output {
                    observed: usize::MAX,
                    maximum: options.max_output_bytes,
                },
            )?;
            fields = checked_add(
                fields,
                1,
                EncodeLimit::Fields {
                    observed: usize::MAX,
                    maximum: options.max_fields,
                },
            )?;
            if value.is_some() {
                fields = checked_add(
                    fields,
                    1,
                    EncodeLimit::Fields {
                        observed: usize::MAX,
                        maximum: options.max_fields,
                    },
                )?;
            }
            charge_work(
                &mut plan_work,
                size_of::<Option<f64>>()
                    .checked_add(scalar_bytes)
                    .and_then(|work| work.checked_add(value_bytes))
                    .ok_or_else(|| {
                        overflow_limit(EncodeLimit::Work {
                            observed: usize::MAX,
                            maximum: options.max_work_bytes,
                        })
                    })?,
                options.max_work_bytes,
            )?;
            check_partial_limits(
                output_bytes,
                options.max_output_bytes,
                EncodeLimit::Output {
                    observed: output_bytes,
                    maximum: options.max_output_bytes,
                },
            )?;
            check_partial_limits(
                fields,
                options.max_fields,
                EncodeLimit::Fields {
                    observed: fields,
                    maximum: options.max_fields,
                },
            )?;
        }
        output_bytes = checked_add(
            output_bytes,
            message_field_len(GRID_ROW_FIELD, row_payload)?,
            EncodeLimit::Output {
                observed: usize::MAX,
                maximum: options.max_output_bytes,
            },
        )?;
        fields = checked_add(
            fields,
            1,
            EncodeLimit::Fields {
                observed: usize::MAX,
                maximum: options.max_fields,
            },
        )?;
        charge_work(
            &mut plan_work,
            row_payload
                .checked_add(message_field_len(GRID_ROW_FIELD, row_payload)?)
                .ok_or_else(|| {
                    overflow_limit(EncodeLimit::Work {
                        observed: usize::MAX,
                        maximum: options.max_work_bytes,
                    })
                })?,
            options.max_work_bytes,
        )?;
        check_partial_limits(
            output_bytes,
            options.max_output_bytes,
            EncodeLimit::Output {
                observed: output_bytes,
                maximum: options.max_output_bytes,
            },
        )?;
        check_partial_limits(
            fields,
            options.max_fields,
            EncodeLimit::Fields {
                observed: fields,
                maximum: options.max_fields,
            },
        )?;
    }

    let mut map_payload = 0usize;
    for (axis_field, count) in [
        (ID_MAP_ROW_FIELD, row_count),
        (ID_MAP_COLUMN_FIELD, column_count),
    ] {
        for index in 0..count {
            let index = u32::try_from(index).map_err(|_| {
                EncodeError::InvalidInput(InvalidInput::IndexTooLarge {
                    axis: if axis_field == ID_MAP_ROW_FIELD {
                        "row"
                    } else {
                        "column"
                    },
                    index,
                })
            })?;
            let entry_payload = entry_payload_len(index as u64)?;
            map_payload = checked_add(
                map_payload,
                message_field_len(axis_field, entry_payload)?,
                EncodeLimit::Output {
                    observed: usize::MAX,
                    maximum: options.max_output_bytes,
                },
            )?;
            fields = checked_add(
                fields,
                1,
                EncodeLimit::Fields {
                    observed: usize::MAX,
                    maximum: options.max_fields,
                },
            )?;
            fields = checked_add(
                fields,
                2,
                EncodeLimit::Fields {
                    observed: usize::MAX,
                    maximum: options.max_fields,
                },
            )?;
            charge_work(
                &mut plan_work,
                entry_payload
                    .checked_add(message_field_len(axis_field, entry_payload)?)
                    .ok_or_else(|| {
                        overflow_limit(EncodeLimit::Work {
                            observed: usize::MAX,
                            maximum: options.max_work_bytes,
                        })
                    })?,
                options.max_work_bytes,
            )?;
            check_partial_limits(
                fields,
                options.max_fields,
                EncodeLimit::Fields {
                    observed: fields,
                    maximum: options.max_fields,
                },
            )?;
        }
    }
    output_bytes = checked_add(
        output_bytes,
        message_field_len(GRID_ID_MAP_FIELD, map_payload)?,
        EncodeLimit::Output {
            observed: usize::MAX,
            maximum: options.max_output_bytes,
        },
    )?;
    fields = checked_add(
        fields,
        1,
        EncodeLimit::Fields {
            observed: usize::MAX,
            maximum: options.max_fields,
        },
    )?;
    charge_work(
        &mut plan_work,
        map_payload
            .checked_add(message_field_len(GRID_ID_MAP_FIELD, map_payload)?)
            .ok_or_else(|| {
                overflow_limit(EncodeLimit::Work {
                    observed: usize::MAX,
                    maximum: options.max_work_bytes,
                })
            })?,
        options.max_work_bytes,
    )?;
    check_partial_limits(
        output_bytes,
        options.max_output_bytes,
        EncodeLimit::Output {
            observed: output_bytes,
            maximum: options.max_output_bytes,
        },
    )?;
    check_partial_limits(
        fields,
        options.max_fields,
        EncodeLimit::Fields {
            observed: fields,
            maximum: options.max_fields,
        },
    )?;

    let request_bytes = size_of::<ChartGridCreationRequest<'_>>()
        .checked_add(labels.checked_mul(size_of::<String>()).ok_or_else(|| {
            overflow_limit(EncodeLimit::Retained {
                observed: usize::MAX,
                maximum: options.max_retained_bytes,
            })
        })?)
        .and_then(|bytes| bytes.checked_add(row_count.checked_mul(size_of::<Vec<Option<f64>>>())?))
        .and_then(|bytes| bytes.checked_add(cells.checked_mul(size_of::<Option<f64>>())?))
        .and_then(|bytes| bytes.checked_add(text_bytes))
        .ok_or_else(|| {
            overflow_limit(EncodeLimit::Retained {
                observed: usize::MAX,
                maximum: options.max_retained_bytes,
            })
        })?;
    let retained_bytes = checked_add(
        request_bytes,
        output_bytes,
        EncodeLimit::Retained {
            observed: usize::MAX,
            maximum: options.max_retained_bytes,
        },
    )?;
    let scratch_bytes = output_bytes;

    // Preparation walks labels, values, and map entries once. Execution then
    // measures every row, emits every scalar leaf, and walks the map again;
    // charge those traversals explicitly before the output allocation.
    let execution_work = text_bytes
        .checked_add(labels)
        .and_then(|work| work.checked_add(labels))
        .and_then(|work| work.checked_add(labels.checked_mul(UUID_BYTES + 2)?))
        .and_then(|work| work.checked_add(cells.checked_mul(18 + 9 + 1)?))
        .and_then(|work| work.checked_add(row_count.checked_mul(2)?))
        .and_then(|work| work.checked_add(output_bytes))
        .and_then(|work| work.checked_add(fields))
        .ok_or_else(|| {
            overflow_limit(EncodeLimit::Work {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
    let work_bytes = plan_work.checked_add(execution_work).ok_or_else(|| {
        overflow_limit(EncodeLimit::Work {
            observed: usize::MAX,
            maximum: options.max_work_bytes,
        })
    })?;
    if work_bytes > options.max_work_bytes {
        return Err(EncodeError::Limit(EncodeLimit::Work {
            observed: work_bytes,
            maximum: options.max_work_bytes,
        }));
    }

    Ok(ExecutionRequirements {
        output_bytes,
        fields,
        work_bytes,
        max_depth: MAX_DEPTH,
        allocations: OUTPUT_ALLOCATIONS,
        retained_bytes,
        scratch_bytes,
        cells,
        labels,
        text_bytes,
    })
}

fn check_index(index: usize, axis: &'static str) -> Result<(), EncodeError> {
    if u32::try_from(index).is_err() {
        return Err(EncodeError::InvalidInput(InvalidInput::IndexTooLarge {
            axis,
            index,
        }));
    }
    Ok(())
}

fn minimum_output_len(row_count: usize, column_count: usize) -> Result<usize, EncodeError> {
    let labels = row_count.checked_add(column_count).ok_or_else(|| {
        overflow_limit(EncodeLimit::Output {
            observed: usize::MAX,
            maximum: usize::MAX,
        })
    })?;
    let empty_label_bytes = labels
        .checked_mul(message_field_len(GRID_ROW_NAME_FIELD, 0)?)
        .ok_or_else(|| {
            overflow_limit(EncodeLimit::Output {
                observed: usize::MAX,
                maximum: usize::MAX,
            })
        })?;
    let empty_value_bytes = message_field_len(GRID_VALUE_FIELD, 0)?;
    let row_payload = column_count.checked_mul(empty_value_bytes).ok_or_else(|| {
        overflow_limit(EncodeLimit::Output {
            observed: usize::MAX,
            maximum: usize::MAX,
        })
    })?;
    let rows_bytes = row_count
        .checked_mul(message_field_len(GRID_ROW_FIELD, row_payload)?)
        .ok_or_else(|| {
            overflow_limit(EncodeLimit::Output {
                observed: usize::MAX,
                maximum: usize::MAX,
            })
        })?;
    let entry_bytes = message_field_len(ENTRY_UNIQUE_ID_FIELD, UUID_BYTES)?
        .checked_add(varint_field_len(ENTRY_INDEX_FIELD, 0))
        .ok_or_else(|| {
            overflow_limit(EncodeLimit::Output {
                observed: usize::MAX,
                maximum: usize::MAX,
            })
        })?;
    let row_entries = row_count
        .checked_mul(message_field_len(ID_MAP_ROW_FIELD, entry_bytes)?)
        .ok_or_else(|| {
            overflow_limit(EncodeLimit::Output {
                observed: usize::MAX,
                maximum: usize::MAX,
            })
        })?;
    let column_entries = column_count
        .checked_mul(message_field_len(ID_MAP_COLUMN_FIELD, entry_bytes)?)
        .ok_or_else(|| {
            overflow_limit(EncodeLimit::Output {
                observed: usize::MAX,
                maximum: usize::MAX,
            })
        })?;
    let map_payload = row_entries.checked_add(column_entries).ok_or_else(|| {
        overflow_limit(EncodeLimit::Output {
            observed: usize::MAX,
            maximum: usize::MAX,
        })
    })?;
    let map_bytes = message_field_len(GRID_ID_MAP_FIELD, map_payload)?;
    empty_label_bytes
        .checked_add(rows_bytes)
        .and_then(|bytes| bytes.checked_add(map_bytes))
        .ok_or_else(|| {
            overflow_limit(EncodeLimit::Output {
                observed: usize::MAX,
                maximum: usize::MAX,
            })
        })
}

fn check_partial_limits(
    observed: usize,
    maximum: usize,
    limit: EncodeLimit,
) -> Result<(), EncodeError> {
    if observed > maximum {
        return Err(EncodeError::Limit(limit));
    }
    Ok(())
}

fn charge_work(work: &mut usize, amount: usize, maximum: usize) -> Result<(), EncodeError> {
    let observed = work.checked_add(amount).ok_or_else(|| {
        overflow_limit(EncodeLimit::Work {
            observed: usize::MAX,
            maximum,
        })
    })?;
    if observed > maximum {
        return Err(EncodeError::Limit(EncodeLimit::Work { observed, maximum }));
    }
    *work = observed;
    Ok(())
}

pub(super) fn check_options(
    requirements: ExecutionRequirements,
    options: EncodeOptions,
) -> Result<(), EncodeError> {
    check_execution_limits(requirements, options.execution_limits())
}

pub(super) fn check_execution_limits(
    requirements: ExecutionRequirements,
    limits: ExecutionLimits,
) -> Result<(), EncodeError> {
    let checks = [
        (
            requirements.output_bytes,
            limits.output_bytes,
            EncodeLimit::Output {
                observed: requirements.output_bytes,
                maximum: limits.output_bytes,
            },
        ),
        (
            requirements.fields,
            limits.fields,
            EncodeLimit::Fields {
                observed: requirements.fields,
                maximum: limits.fields,
            },
        ),
        (
            requirements.work_bytes,
            limits.work_bytes,
            EncodeLimit::Work {
                observed: requirements.work_bytes,
                maximum: limits.work_bytes,
            },
        ),
        (
            requirements.allocations,
            limits.allocations,
            EncodeLimit::Allocations {
                observed: requirements.allocations,
                maximum: limits.allocations,
            },
        ),
        (
            requirements.retained_bytes,
            limits.retained_bytes,
            EncodeLimit::Retained {
                observed: requirements.retained_bytes,
                maximum: limits.retained_bytes,
            },
        ),
        (
            requirements.scratch_bytes,
            limits.scratch_bytes,
            EncodeLimit::Scratch {
                observed: requirements.scratch_bytes,
                maximum: limits.scratch_bytes,
            },
        ),
        (
            requirements.cells,
            limits.cells,
            EncodeLimit::Cells {
                observed: requirements.cells,
                maximum: limits.cells,
            },
        ),
        (
            requirements.labels,
            limits.labels,
            EncodeLimit::Labels {
                observed: requirements.labels,
                maximum: limits.labels,
            },
        ),
        (
            requirements.text_bytes,
            limits.text_bytes,
            EncodeLimit::Text {
                observed: requirements.text_bytes,
                maximum: limits.text_bytes,
            },
        ),
    ];
    for (observed, maximum, limit) in checks {
        if observed > maximum {
            return Err(EncodeError::Limit(limit));
        }
    }
    if requirements.max_depth > limits.max_depth {
        return Err(EncodeError::Limit(EncodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: limits.max_depth,
        }));
    }
    Ok(())
}
