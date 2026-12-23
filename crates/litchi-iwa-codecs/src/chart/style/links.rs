use super::{
    Archive, Budget, Cell, Cow, EXTENSION_FIELD, Error, Field, Limits, Report, Rewrite,
    WIRE_FIXED32, WIRE_LENGTH_DELIMITED, WIRE_VARINT, allocate, check_bytes, push_varint, read_f32,
    remove_field, replace_payload, require_wire_type, singular, visit_fields,
};

/// A `TSP.SparseReferenceArray`: a series count and the present entries.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct SparseReferences {
    count: u32,
    entries: Vec<(u32, u64)>,
}

impl SparseReferences {
    /// The array length (`count`), not the number of present entries.
    ///
    /// Keynote, Pages and Numbers 14.4 refuse to open a document whose entry
    /// index exceeds it: a `count` of 1 with an entry at index 2 failed on all
    /// three apps, while index 1 of `count` 1 opened.
    #[must_use]
    pub const fn count(&self) -> u32 {
        self.count
    }

    /// `(index, object identifier)` of every present entry, in source order.
    #[must_use]
    pub fn entries(&self) -> &[(u32, u64)] {
        &self.entries
    }

    /// The object at `index`, if present.
    #[must_use]
    pub fn get(&self, index: u32) -> Option<u64> {
        self.entries
            .iter()
            .find(|(entry, _)| *entry == index)
            .map(|(_, identifier)| *identifier)
    }
}

/// The style and paragraph-style references of one chart
/// (`TSCH.ChartArchive`, extension 10000 of `TSCH.ChartDrawableArchive`).
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct StyleReferences {
    chart_style: Option<u64>,
    chart_non_style: Option<u64>,
    legend_style: Option<u64>,
    legend_non_style: Option<u64>,
    value_axis_styles: Vec<u64>,
    value_axis_non_styles: Vec<u64>,
    category_axis_styles: Vec<u64>,
    category_axis_non_styles: Vec<u64>,
    series_theme_styles: Vec<u64>,
    series_private_styles: Option<SparseReferences>,
    series_non_styles: Option<SparseReferences>,
    paragraph_styles: Vec<u64>,
}

impl StyleReferences {
    /// `chart_style` (field 9).
    #[must_use]
    pub const fn chart_style(&self) -> Option<u64> {
        self.chart_style
    }

    /// `chart_non_style` (field 10).
    #[must_use]
    pub const fn chart_non_style(&self) -> Option<u64> {
        self.chart_non_style
    }

    /// `legend_style` (field 11).
    #[must_use]
    pub const fn legend_style(&self) -> Option<u64> {
        self.legend_style
    }

    /// `legend_non_style` (field 12).
    #[must_use]
    pub const fn legend_non_style(&self) -> Option<u64> {
        self.legend_non_style
    }

    /// `value_axis_styles` (field 13).
    #[must_use]
    pub fn value_axis_styles(&self) -> &[u64] {
        &self.value_axis_styles
    }

    /// `value_axis_nonstyles` (field 14).
    #[must_use]
    pub fn value_axis_non_styles(&self) -> &[u64] {
        &self.value_axis_non_styles
    }

    /// `category_axis_styles` (field 15).
    #[must_use]
    pub fn category_axis_styles(&self) -> &[u64] {
        &self.category_axis_styles
    }

    /// `category_axis_nonstyles` (field 16).
    #[must_use]
    pub fn category_axis_non_styles(&self) -> &[u64] {
        &self.category_axis_non_styles
    }

    /// `series_theme_styles` (field 17).
    #[must_use]
    pub fn series_theme_styles(&self) -> &[u64] {
        &self.series_theme_styles
    }

    /// `series_private_styles` (field 18).
    #[must_use]
    pub const fn series_private_styles(&self) -> Option<&SparseReferences> {
        self.series_private_styles.as_ref()
    }

    /// `series_non_styles` (field 19).
    #[must_use]
    pub const fn series_non_styles(&self) -> Option<&SparseReferences> {
        self.series_non_styles.as_ref()
    }

    /// `paragraph_styles` (field 20).
    #[must_use]
    pub fn paragraph_styles(&self) -> &[u64] {
        &self.paragraph_styles
    }

    /// The effective series style of series `index`: the private override of
    /// `series_private_styles`, else the theme style.
    #[must_use]
    pub fn series_style(&self, index: usize) -> Option<u64> {
        let private = u32::try_from(index)
            .ok()
            .and_then(|index| self.series_private_styles.as_ref()?.get(index));
        private.or_else(|| self.series_theme_styles.get(index).copied())
    }

    /// The object that stores `archive` for this chart, for the chart- and
    /// legend-level archives (`None` for the per-axis and per-series ones).
    #[must_use]
    pub const fn chart_level(&self, archive: Archive) -> Option<u64> {
        match archive {
            Archive::ChartStyle => self.chart_style,
            Archive::ChartNonStyle => self.chart_non_style,
            Archive::LegendStyle => self.legend_style,
            Archive::LegendNonStyle => self.legend_non_style,
            Archive::AxisStyle
            | Archive::AxisNonStyle
            | Archive::SeriesStyle
            | Archive::SeriesNonStyle => None,
        }
    }
}

const CHART_STYLE_FIELD: u32 = 9;
const CHART_NON_STYLE_FIELD: u32 = 10;
const LEGEND_STYLE_FIELD: u32 = 11;
const LEGEND_NON_STYLE_FIELD: u32 = 12;
const VALUE_AXIS_STYLES_FIELD: u32 = 13;
const VALUE_AXIS_NON_STYLES_FIELD: u32 = 14;
const CATEGORY_AXIS_STYLES_FIELD: u32 = 15;
const CATEGORY_AXIS_NON_STYLES_FIELD: u32 = 16;
const SERIES_THEME_STYLES_FIELD: u32 = 17;
const SERIES_PRIVATE_STYLES_FIELD: u32 = 18;
const SERIES_NON_STYLES_FIELD: u32 = 19;
const PARAGRAPH_STYLES_FIELD: u32 = 20;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const SPARSE_COUNT_FIELD: u32 = 1;
const SPARSE_ENTRIES_FIELD: u32 = 2;
const SPARSE_ENTRY_INDEX_FIELD: u32 = 1;
const SPARSE_ENTRY_REFERENCE_FIELD: u32 = 2;

fn reference_requirements_message(data: &[u8], limits: Limits) -> Result<Report, Error> {
    let mut budget = Budget::new(limits);
    visit_fields(data, &mut budget, |_| Ok(()))?;
    Ok(budget.report())
}

fn reference_requirements_entry(data: &[u8], limits: Limits) -> Result<Report, Error> {
    let mut budget = Budget::new(limits);
    let nested = Cell::new(Report::default());
    visit_fields(data, &mut budget, |field| {
        if field.number == SPARSE_ENTRY_REFERENCE_FIELD {
            nested.set(
                nested
                    .get()
                    .plus(reference_requirements_message(field.payload(data), limits)?),
            );
        }
        Ok(())
    })?;
    Ok(budget.report().plus(nested.get()))
}

fn reference_requirements_sparse(data: &[u8], limits: Limits) -> Result<Report, Error> {
    let mut budget = Budget::new(limits);
    budget.allocation();
    let nested = Cell::new(Report::default());
    let mut entries_seen = false;
    visit_fields(data, &mut budget, |field| {
        if field.number != SPARSE_ENTRIES_FIELD {
            return Ok(());
        }
        if !entries_seen {
            entries_seen = true;
            nested.set(nested.get().plus(Report {
                allocations: 1,
                ..Report::default()
            }));
        }
        nested.set(
            nested
                .get()
                .plus(reference_requirements_entry(field.payload(data), limits)?),
        );
        Ok(())
    })?;
    Ok(budget.report().plus(nested.get()))
}

/// Preflight the exact wire scans and logical collection allocations required
/// by [`references`], without materializing its projected vectors.
pub fn reference_requirements(chart_drawable: &[u8], limits: Limits) -> Result<Report, Error> {
    check_bytes(chart_drawable.len(), limits)?;
    let mut budget = Budget::new(limits);
    let chart_field =
        singular(chart_drawable, EXTENSION_FIELD, &mut budget)?.ok_or(Error::Malformed {
            reason: "the chart drawable has no chart extension",
        })?;
    require_wire_type(&chart_field, WIRE_LENGTH_DELIMITED)?;
    let chart = chart_field.payload(chart_drawable);
    let nested = Cell::new(Report::default());
    let mut repeated_seen = [false; 8];
    budget.allocation();
    visit_fields(chart, &mut budget, |field| {
        match field.number {
            CHART_STYLE_FIELD..=LEGEND_NON_STYLE_FIELD => {
                nested.set(nested.get().plus(reference_requirements_message(
                    field.payload(chart),
                    limits,
                )?));
            },
            VALUE_AXIS_STYLES_FIELD..=SERIES_THEME_STYLES_FIELD | PARAGRAPH_STYLES_FIELD => {
                let slot = match field.number {
                    VALUE_AXIS_STYLES_FIELD => 0,
                    VALUE_AXIS_NON_STYLES_FIELD => 1,
                    CATEGORY_AXIS_STYLES_FIELD => 2,
                    CATEGORY_AXIS_NON_STYLES_FIELD => 3,
                    SERIES_THEME_STYLES_FIELD => 4,
                    _ => 5,
                };
                if !repeated_seen[slot] {
                    repeated_seen[slot] = true;
                    nested.set(nested.get().plus(Report {
                        allocations: 1,
                        ..Report::default()
                    }));
                }
                nested.set(nested.get().plus(reference_requirements_message(
                    field.payload(chart),
                    limits,
                )?));
            },
            SERIES_PRIVATE_STYLES_FIELD | SERIES_NON_STYLES_FIELD => {
                let slot = (field.number - SERIES_PRIVATE_STYLES_FIELD) as usize + 6;
                if !repeated_seen[slot] {
                    repeated_seen[slot] = true;
                    nested.set(nested.get().plus(Report {
                        allocations: 1,
                        ..Report::default()
                    }));
                }
                nested.set(
                    nested
                        .get()
                        .plus(reference_requirements_sparse(field.payload(chart), limits)?),
                );
            },
            _ => {},
        }
        Ok(())
    })?;
    Ok(budget.report().plus(nested.get()))
}

/// Project the style references of one `TSCH.ChartDrawableArchive` payload.
///
/// Only the chart extension's top-level fields and the reference messages are
/// visited; the data grid and every other field are skipped by length. A
/// reference with identifier 0 reads as absent.
///
/// # Errors
///
/// [`Error::Malformed`] for invalid framing or a chart drawable without a
/// chart extension, [`Error::DuplicateField`]/[`Error::WireType`] for an
/// invalid reference, [`Error::Limit`] when `limits` is exceeded.
pub fn references(chart_drawable: &[u8], limits: Limits) -> Result<StyleReferences, Error> {
    references_with_report(chart_drawable, limits).map(|(references, _)| references)
}

/// Project chart references and return exact codec scan requirements.
pub fn references_with_report(
    chart_drawable: &[u8],
    limits: Limits,
) -> Result<(StyleReferences, Report), Error> {
    check_bytes(chart_drawable.len(), limits)?;
    let mut budget = Budget::new(limits);
    let chart =
        singular(chart_drawable, EXTENSION_FIELD, &mut budget)?.ok_or(Error::Malformed {
            reason: "the chart drawable has no chart extension",
        })?;
    require_wire_type(&chart, WIRE_LENGTH_DELIMITED)?;
    let chart = chart.payload(chart_drawable);
    let mut references = StyleReferences::default();
    budget.allocation();
    let mut singular_seen = [false; 4];
    let mut sparse_seen = [false; 2];
    let mut nested = Budget::new(limits);
    visit_fields(chart, &mut budget, |field| {
        match field.number {
            CHART_STYLE_FIELD..=LEGEND_NON_STYLE_FIELD => {
                let slot = (field.number - CHART_STYLE_FIELD) as usize;
                if std::mem::replace(&mut singular_seen[slot], true) {
                    return Err(Error::DuplicateField {
                        field: field.number,
                    });
                }
                let identifier = reference(chart, &field, &mut nested)?;
                let target = match field.number {
                    CHART_STYLE_FIELD => &mut references.chart_style,
                    CHART_NON_STYLE_FIELD => &mut references.chart_non_style,
                    LEGEND_STYLE_FIELD => &mut references.legend_style,
                    _ => &mut references.legend_non_style,
                };
                *target = identifier;
            },
            VALUE_AXIS_STYLES_FIELD..=SERIES_THEME_STYLES_FIELD | PARAGRAPH_STYLES_FIELD => {
                let identifier = reference(chart, &field, &mut nested)?.unwrap_or(0);
                let target = match field.number {
                    VALUE_AXIS_STYLES_FIELD => &mut references.value_axis_styles,
                    VALUE_AXIS_NON_STYLES_FIELD => &mut references.value_axis_non_styles,
                    CATEGORY_AXIS_STYLES_FIELD => &mut references.category_axis_styles,
                    CATEGORY_AXIS_NON_STYLES_FIELD => &mut references.category_axis_non_styles,
                    SERIES_THEME_STYLES_FIELD => &mut references.series_theme_styles,
                    _ => &mut references.paragraph_styles,
                };
                target.push(identifier);
            },
            SERIES_PRIVATE_STYLES_FIELD | SERIES_NON_STYLES_FIELD => {
                let slot = (field.number - SERIES_PRIVATE_STYLES_FIELD) as usize;
                if std::mem::replace(&mut sparse_seen[slot], true) {
                    return Err(Error::DuplicateField {
                        field: field.number,
                    });
                }
                require_wire_type(&field, WIRE_LENGTH_DELIMITED)?;
                let sparse = sparse_references(field.payload(chart), &mut nested)?;
                if field.number == SERIES_PRIVATE_STYLES_FIELD {
                    references.series_private_styles = Some(sparse);
                } else {
                    references.series_non_styles = Some(sparse);
                }
            },
            _ => {},
        }
        Ok(())
    })?;
    Ok((references, budget.combine(nested)))
}

const CHART_LEGEND_FRAME_FIELD: u32 = 3;

fn chart_extension(chart_drawable: &[u8], budget: &mut Budget) -> Result<Field, Error> {
    let chart = singular(chart_drawable, EXTENSION_FIELD, budget)?.ok_or(Error::Malformed {
        reason: "the chart drawable has no chart extension",
    })?;
    require_wire_type(&chart, WIRE_LENGTH_DELIMITED)?;
    Ok(chart)
}

fn exactly_one_float(data: &[u8], number: u32, budget: &mut Budget) -> Result<f32, Error> {
    let field = singular(data, number, budget)?.ok_or(Error::Malformed {
        reason: "a legend-frame coordinate is missing",
    })?;
    require_wire_type(&field, WIRE_FIXED32)?;
    Ok(read_f32(field.payload(data)))
}

fn exactly_one_message<'a>(
    data: &'a [u8],
    number: u32,
    budget: &mut Budget,
) -> Result<&'a [u8], Error> {
    let field = singular(data, number, budget)?.ok_or(Error::Malformed {
        reason: "a legend-frame origin or size is missing",
    })?;
    require_wire_type(&field, WIRE_LENGTH_DELIMITED)?;
    Ok(field.payload(data))
}

/// The explicit legend rectangle `[x, y, width, height]` of a chart
/// (`TSCH.ChartArchive.legend_frame`), or `None` for automatic placement.
/// Every component must be stored exactly once.
///
/// # Errors
///
/// [`Error::Malformed`] for a chart drawable without a chart extension or an
/// incomplete rectangle; framing, duplicate-field, wire-type and limit
/// errors.
pub fn legend_frame(chart_drawable: &[u8], limits: Limits) -> Result<Option<[f32; 4]>, Error> {
    check_bytes(chart_drawable.len(), limits)?;
    let mut budget = Budget::new(limits);
    let chart = chart_extension(chart_drawable, &mut budget)?;
    let chart = chart.payload(chart_drawable);
    let Some(frame) = singular(chart, CHART_LEGEND_FRAME_FIELD, &mut budget)? else {
        return Ok(None);
    };
    require_wire_type(&frame, WIRE_LENGTH_DELIMITED)?;
    let frame = frame.payload(chart);
    let origin = exactly_one_message(frame, 1, &mut budget)?;
    let size = exactly_one_message(frame, 2, &mut budget)?;
    Ok(Some([
        exactly_one_float(origin, 1, &mut budget)?,
        exactly_one_float(origin, 2, &mut budget)?,
        exactly_one_float(size, 1, &mut budget)?,
        exactly_one_float(size, 2, &mut budget)?,
    ]))
}

/// Set (`Some([x, y, width, height])`) or remove (`None`) a chart's legend
/// rectangle, replacing the stored field in place or appending it to the
/// chart archive and keeping every other byte.
///
/// # Errors
///
/// The [`legend_frame`] errors; [`Error::Limit`]/[`Error::Allocation`] for
/// the candidate.
pub fn rewrite_legend_frame(
    chart_drawable: &[u8],
    frame: Option<[f32; 4]>,
    limits: Limits,
) -> Result<Rewrite<'_>, Error> {
    legend_frame(chart_drawable, limits)?;
    let mut budget = Budget::new(limits);
    let chart_field = chart_extension(chart_drawable, &mut budget)?;
    let chart = chart_field.payload(chart_drawable);
    let existing = singular(chart, CHART_LEGEND_FRAME_FIELD, &mut budget)?;
    let encoded = frame.map(|[x, y, width, height]| {
        let pair = |first: f32, second: f32| {
            let mut bytes = Vec::with_capacity(10);
            bytes.push(0x0d);
            bytes.extend_from_slice(&first.to_le_bytes());
            bytes.push(0x15);
            bytes.extend_from_slice(&second.to_le_bytes());
            bytes
        };
        let mut rect = Vec::with_capacity(24);
        for part in [pair(x, y), pair(width, height)].iter().enumerate() {
            rect.push(if part.0 == 0 { 0x0a } else { 0x12 });
            push_varint(&mut rect, part.1.len() as u64);
            rect.extend_from_slice(part.1);
        }
        rect
    });
    let next_chart = match (existing, encoded) {
        (None, None) => None,
        (Some(field), None) => Some(remove_field(chart, &field, limits)?),
        (Some(field), Some(rect)) => {
            if field.payload(chart) == rect.as_slice() {
                None
            } else {
                Some(replace_payload(chart, &field, &rect, limits)?)
            }
        },
        (None, Some(rect)) => {
            let mut output = allocate(chart.len() + rect.len() + 2, limits)?;
            output.extend_from_slice(chart);
            push_varint(&mut output, (u64::from(CHART_LEGEND_FRAME_FIELD) << 3) | 2);
            push_varint(&mut output, rect.len() as u64);
            output.extend_from_slice(&rect);
            Some(output)
        },
    };
    let Some(next_chart) = next_chart else {
        return Ok(Rewrite {
            bytes: Cow::Borrowed(chart_drawable),
        });
    };
    let output = replace_payload(chart_drawable, &chart_field, &next_chart, limits)?;
    Ok(Rewrite {
        bytes: Cow::Owned(output),
    })
}

/// Replace a chart's `series_non_styles` sparse array (field 19 of the chart
/// archive) with `entries` (`(series index, object identifier)` in order),
/// encoded as a protobuf encoder writes it: the `count` (the array length, one
/// past the highest index, see [`SparseReferences::count`]) and each entry's
/// index and reference identifier. A stored array is replaced in place; an
/// absent one is inserted before the first chart field numbered above 19.
/// Every other byte is kept.
///
/// # Errors
///
/// The [`references`] errors; [`Error::InvalidField`] for a zero
/// identifier; [`Error::Limit`]/[`Error::Allocation`] for the candidate.
pub fn rewrite_series_non_styles<'source>(
    chart_drawable: &'source [u8],
    entries: &[(u32, u64)],
    limits: Limits,
) -> Result<Rewrite<'source>, Error> {
    references(chart_drawable, limits)?;
    if entries.iter().any(|(_, identifier)| *identifier == 0) {
        return Err(Error::InvalidField {
            field: SERIES_NON_STYLES_FIELD,
        });
    }
    let mut sparse = allocate(entries.len() * 16 + 6, limits)?;
    sparse.push(0x08);
    push_varint(
        &mut sparse,
        entries
            .iter()
            .map(|(index, _)| u64::from(*index) + 1)
            .max()
            .unwrap_or(0),
    );
    for &(index, identifier) in entries {
        let mut reference = Vec::with_capacity(11);
        reference.push(0x08);
        push_varint(&mut reference, identifier);
        let mut entry = Vec::with_capacity(reference.len() + 8);
        entry.push(0x08);
        push_varint(&mut entry, u64::from(index));
        entry.push(0x12);
        push_varint(&mut entry, reference.len() as u64);
        entry.extend_from_slice(&reference);
        sparse.push(0x12);
        push_varint(&mut sparse, entry.len() as u64);
        sparse.extend_from_slice(&entry);
    }
    let mut budget = Budget::new(limits);
    let chart_field = chart_extension(chart_drawable, &mut budget)?;
    let chart = chart_field.payload(chart_drawable);
    let mut existing = None;
    let mut insert_at = chart.len();
    visit_fields(chart, &mut budget, |field| {
        if field.number == SERIES_NON_STYLES_FIELD {
            existing = Some(field);
        } else if field.number > SERIES_NON_STYLES_FIELD && insert_at == chart.len() {
            insert_at = field.start;
        }
        Ok(())
    })?;
    let next_chart = match existing {
        Some(field) if field.payload(chart) == sparse.as_slice() => {
            return Ok(Rewrite {
                bytes: Cow::Borrowed(chart_drawable),
            });
        },
        Some(field) => replace_payload(chart, &field, &sparse, limits)?,
        None => {
            let mut output = allocate(chart.len() + sparse.len() + 7, limits)?;
            output.extend_from_slice(&chart[..insert_at]);
            push_varint(&mut output, (u64::from(SERIES_NON_STYLES_FIELD) << 3) | 2);
            push_varint(&mut output, sparse.len() as u64);
            output.extend_from_slice(&sparse);
            output.extend_from_slice(&chart[insert_at..]);
            output
        },
    };
    let output = replace_payload(chart_drawable, &chart_field, &next_chart, limits)?;
    Ok(Rewrite {
        bytes: Cow::Owned(output),
    })
}

/// `TSCH.ChartArchive.reference_lines` (extension field 10005).
pub const REFERENCE_LINES_FIELD: u32 = 10_005;

/// The payload of a chart's `reference_lines` extension (a
/// `TSCH.ChartReferenceLinesArchive`), if stored.
///
/// # Errors
///
/// [`Error::Malformed`] for a chart drawable without a chart extension;
/// framing, duplicate-field, wire-type and limit errors.
pub fn reference_lines(chart_drawable: &[u8], limits: Limits) -> Result<Option<&[u8]>, Error> {
    check_bytes(chart_drawable.len(), limits)?;
    let mut budget = Budget::new(limits);
    let chart_field = chart_extension(chart_drawable, &mut budget)?;
    let chart = chart_field.payload(chart_drawable);
    let Some(field) = singular(chart, REFERENCE_LINES_FIELD, &mut budget)? else {
        return Ok(None);
    };
    require_wire_type(&field, WIRE_LENGTH_DELIMITED)?;
    Ok(Some(field.payload(chart)))
}

/// Set (`Some(payload)`) or remove (`None`) a chart's `reference_lines`
/// extension: a stored field is replaced in place; an absent one is
/// inserted before the first chart field numbered above 10005. Every other
/// byte is kept.
///
/// # Errors
///
/// The [`reference_lines`] errors; [`Error::Limit`]/[`Error::Allocation`]
/// for the candidate.
pub fn rewrite_reference_lines<'source>(
    chart_drawable: &'source [u8],
    payload: Option<&[u8]>,
    limits: Limits,
) -> Result<Rewrite<'source>, Error> {
    reference_lines(chart_drawable, limits)?;
    let mut budget = Budget::new(limits);
    let chart_field = chart_extension(chart_drawable, &mut budget)?;
    let chart = chart_field.payload(chart_drawable);
    let mut existing = None;
    let mut insert_at = chart.len();
    visit_fields(chart, &mut budget, |field| {
        if field.number == REFERENCE_LINES_FIELD {
            existing = Some(field);
        } else if field.number > REFERENCE_LINES_FIELD && insert_at == chart.len() {
            insert_at = field.start;
        }
        Ok(())
    })?;
    let next_chart = match (existing, payload) {
        (None, None) => None,
        (Some(field), None) => Some(remove_field(chart, &field, limits)?),
        (Some(field), Some(payload)) if field.payload(chart) == payload => None,
        (Some(field), Some(payload)) => Some(replace_payload(chart, &field, payload, limits)?),
        (None, Some(payload)) => {
            let mut output = allocate(chart.len() + payload.len() + 8, limits)?;
            output.extend_from_slice(&chart[..insert_at]);
            push_varint(&mut output, (u64::from(REFERENCE_LINES_FIELD) << 3) | 2);
            push_varint(&mut output, payload.len() as u64);
            output.extend_from_slice(payload);
            output.extend_from_slice(&chart[insert_at..]);
            Some(output)
        },
    };
    let Some(next_chart) = next_chart else {
        return Ok(Rewrite {
            bytes: Cow::Borrowed(chart_drawable),
        });
    };
    let output = replace_payload(chart_drawable, &chart_field, &next_chart, limits)?;
    Ok(Rewrite {
        bytes: Cow::Owned(output),
    })
}

/// The identifier of one `TSP.Reference` field (`None` for 0).
fn reference(data: &[u8], field: &Field, budget: &mut Budget) -> Result<Option<u64>, Error> {
    require_wire_type(field, WIRE_LENGTH_DELIMITED)?;
    let message = field.payload(data);
    let identifier = singular(message, REFERENCE_IDENTIFIER_FIELD, budget)?;
    let Some(identifier) = identifier else {
        return Ok(None);
    };
    require_wire_type(&identifier, WIRE_VARINT)?;
    Ok((identifier.varint != 0).then_some(identifier.varint))
}

fn sparse_references(data: &[u8], budget: &mut Budget) -> Result<SparseReferences, Error> {
    let mut sparse = SparseReferences::default();
    let mut count_seen = false;
    budget.allocation();
    let mut entries = Vec::new();
    budget.allocation();
    visit_fields(data, budget, |field| {
        match field.number {
            SPARSE_COUNT_FIELD => {
                require_wire_type(&field, WIRE_VARINT)?;
                if std::mem::replace(&mut count_seen, true) {
                    return Err(Error::DuplicateField {
                        field: field.number,
                    });
                }
                sparse.count = field.varint as u32;
            },
            SPARSE_ENTRIES_FIELD => {
                require_wire_type(&field, WIRE_LENGTH_DELIMITED)?;
                entries.push(field);
            },
            _ => {},
        }
        Ok(())
    })?;
    for entry in entries {
        let entry = entry.payload(data);
        let mut index = None;
        let mut reference_field = None;
        visit_fields(entry, budget, |field| {
            match field.number {
                SPARSE_ENTRY_INDEX_FIELD => {
                    require_wire_type(&field, WIRE_VARINT)?;
                    if index.replace(field.varint as u32).is_some() {
                        return Err(Error::DuplicateField {
                            field: field.number,
                        });
                    }
                },
                SPARSE_ENTRY_REFERENCE_FIELD => {
                    if reference_field.replace(field).is_some() {
                        return Err(Error::DuplicateField {
                            field: field.number,
                        });
                    }
                },
                _ => {},
            }
            Ok(())
        })?;
        let identifier = match reference_field {
            Some(field) => reference(entry, &field, budget)?,
            None => None,
        };
        let (Some(index), Some(identifier)) = (index, identifier) else {
            return Err(Error::Malformed {
                reason: "a sparse reference entry lacks its index or reference",
            });
        };
        sparse.entries.push((index, identifier));
    }
    Ok(sparse)
}
