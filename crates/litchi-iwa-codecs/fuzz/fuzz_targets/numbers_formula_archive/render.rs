use super::{
    MAX_FIELDS, MAX_INPUT_BYTES, MAX_NODES, MAX_RECURSION, MAX_RENDER_EVENTS, MAX_RENDER_RECURSION,
    MAX_TEXT_BYTES, MAX_WORK_BYTES, binary_code, context,
};
use litchi_iwa_codecs::table::formula::{
    DecodeError, DecodeOptions, FormulaRenderEvent, FormulaRenderVisitor,
    decode_formula_archive_for_render,
};
use litchi_iwa_protos::{
    Message as _,
    tsce::{AstNodeArrayArchive, FormulaArchive},
};

// The compatibility renderer is intentionally exercised through a bounded,
// source-order event sink.  It stores offsets into the caller's bytes rather
// than cloning strings, which makes the borrow and source-atomicity contract
// observable without turning the fuzz target into an unbounded renderer.
const EVENT_BEGIN_ARRAY: u8 = 1;
const EVENT_END_ARRAY: u8 = 2;
const EVENT_THUNK_BEGIN: u8 = 3;
const EVENT_THUNK_END: u8 = 4;
const EVENT_BINARY: u8 = 5;
const EVENT_NEGATION: u8 = 6;
const EVENT_PLUS_SIGN: u8 = 7;
const EVENT_PERCENT: u8 = 8;
const EVENT_NUMBER: u8 = 9;
const EVENT_STRING: u8 = 10;
const EVENT_BOOLEAN: u8 = 11;
const EVENT_TOKEN: u8 = 12;
const EVENT_DATE: u8 = 13;
const EVENT_DURATION: u8 = 14;
const EVENT_EMPTY: u8 = 15;
const EVENT_FUNCTION: u8 = 16;
const EVENT_LIST: u8 = 17;
const EVENT_ARRAY: u8 = 18;
const EVENT_UNKNOWN_FUNCTION: u8 = 19;
const EVENT_CELL: u8 = 20;
const EVENT_LOCAL: u8 = 21;
const EVENT_CROSS: u8 = 22;
const EVENT_COLON: u8 = 23;
const EVENT_COLON_UIDS: u8 = 24;
const EVENT_COLON_TRACT: u8 = 25;
const EVENT_CATEGORY: u8 = 26;
const EVENT_REFERENCE_ERROR: u8 = 27;
const EVENT_APPEND_WHITESPACE: u8 = 28;
const EVENT_PREPEND_WHITESPACE: u8 = 29;
const EVENT_IGNORED: u8 = 30;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct RenderEventFact {
    tag: u8,
    first: u64,
    second: u64,
    text_start: usize,
    text_len: usize,
}

struct RenderFacts {
    source_start: usize,
    source_end: usize,
    events: Vec<RenderEventFact>,
    max_render_depth: u32,
}

impl RenderFacts {
    fn bounded(source: &[u8]) -> Self {
        let start = source.as_ptr() as usize;
        Self {
            source_start: start,
            source_end: start.saturating_add(source.len()),
            events: Vec::with_capacity(MAX_RENDER_EVENTS),
            max_render_depth: 0,
        }
    }

    fn assert_empty(&self) {
        assert!(
            self.events.is_empty(),
            "failed render decode published partial events"
        );
    }

    fn borrowed_range(&self, value: &str) -> (usize, usize) {
        if value.is_empty() {
            return (0, 0);
        }
        let start = value.as_ptr() as usize;
        let end = start
            .checked_add(value.len())
            .expect("borrowed render string pointer overflow");
        assert!(
            start >= self.source_start && end <= self.source_end,
            "render callback copied or synthesized string data"
        );
        (start - self.source_start, value.len())
    }

    fn push(
        &mut self,
        tag: u8,
        first: u64,
        second: u64,
        text: Option<&str>,
    ) -> Result<(), DecodeError> {
        if self.events.len() >= MAX_RENDER_EVENTS {
            return Err(DecodeError::allocation(MAX_RENDER_EVENTS));
        }
        let (text_start, text_len) = text
            .map(|value| self.borrowed_range(value))
            .unwrap_or((0, 0));
        self.events.push(RenderEventFact {
            tag,
            first,
            second,
            text_start,
            text_len,
        });
        Ok(())
    }
}

impl FormulaRenderVisitor for RenderFacts {
    fn visit(&mut self, event: FormulaRenderEvent<'_>) -> Result<(), DecodeError> {
        match event {
            FormulaRenderEvent::BeginArray { depth } => {
                self.max_render_depth = self.max_render_depth.max(depth);
                self.push(EVENT_BEGIN_ARRAY, u64::from(depth), 0, None)
            },
            FormulaRenderEvent::EndArray => self.push(EVENT_END_ARRAY, 0, 0, None),
            FormulaRenderEvent::ThunkBegin => self.push(EVENT_THUNK_BEGIN, 0, 0, None),
            FormulaRenderEvent::ThunkEnd => self.push(EVENT_THUNK_END, 0, 0, None),
            FormulaRenderEvent::Binary(operator) => {
                self.push(EVENT_BINARY, u64::from(binary_code(operator)), 0, None)
            },
            FormulaRenderEvent::Negation => self.push(EVENT_NEGATION, 0, 0, None),
            FormulaRenderEvent::PlusSign => self.push(EVENT_PLUS_SIGN, 0, 0, None),
            FormulaRenderEvent::Percent => self.push(EVENT_PERCENT, 0, 0, None),
            FormulaRenderEvent::Number { value } => {
                self.push(EVENT_NUMBER, value.to_bits(), 0, None)
            },
            FormulaRenderEvent::String(value) => self.push(EVENT_STRING, 0, 0, Some(value)),
            FormulaRenderEvent::Boolean(value) => {
                self.push(EVENT_BOOLEAN, u64::from(value), 0, None)
            },
            FormulaRenderEvent::Token(value) => self.push(EVENT_TOKEN, u64::from(value), 0, None),
            FormulaRenderEvent::Date { value } => self.push(EVENT_DATE, value.to_bits(), 0, None),
            FormulaRenderEvent::Duration { value } => {
                self.push(EVENT_DURATION, value.to_bits(), 0, None)
            },
            FormulaRenderEvent::EmptyArgument => self.push(EVENT_EMPTY, 0, 0, None),
            FormulaRenderEvent::Function {
                identifier,
                argument_count,
            } => self.push(
                EVENT_FUNCTION,
                u64::from(identifier),
                u64::from(argument_count),
                None,
            ),
            FormulaRenderEvent::List { argument_count } => {
                self.push(EVENT_LIST, u64::from(argument_count), 0, None)
            },
            FormulaRenderEvent::Array { columns, rows } => {
                self.push(EVENT_ARRAY, u64::from(columns), u64::from(rows), None)
            },
            FormulaRenderEvent::UnknownFunction {
                name,
                argument_count,
            } => self.push(EVENT_UNKNOWN_FUNCTION, u64::from(argument_count), 0, name),
            FormulaRenderEvent::CellReference(_) => self.push(EVENT_CELL, 0, 0, None),
            FormulaRenderEvent::LocalCellReference(_) => self.push(EVENT_LOCAL, 0, 0, None),
            FormulaRenderEvent::CrossTableCellReference(_) => self.push(EVENT_CROSS, 0, 0, None),
            FormulaRenderEvent::Colon => self.push(EVENT_COLON, 0, 0, None),
            FormulaRenderEvent::ColonWithUids => self.push(EVENT_COLON_UIDS, 0, 0, None),
            FormulaRenderEvent::ColonTract(_) => self.push(EVENT_COLON_TRACT, 0, 0, None),
            FormulaRenderEvent::CategoryReference(_) => self.push(EVENT_CATEGORY, 0, 0, None),
            FormulaRenderEvent::ReferenceError => self.push(EVENT_REFERENCE_ERROR, 0, 0, None),
            FormulaRenderEvent::AppendWhitespace => self.push(EVENT_APPEND_WHITESPACE, 0, 0, None),
            FormulaRenderEvent::PrependWhitespace => {
                self.push(EVENT_PREPEND_WHITESPACE, 0, 0, None)
            },
            FormulaRenderEvent::Ignored { raw_node_type } => {
                self.push(EVENT_IGNORED, u64::from(raw_node_type), 0, None)
            },
        }
    }
}

fn render_options_with(
    max_bytes: usize,
    max_fields: usize,
    max_work: usize,
    wire_recursion: u32,
    max_nodes: usize,
    max_text_bytes: usize,
    render_recursion: u32,
) -> DecodeOptions {
    DecodeOptions::new(
        max_bytes,
        max_fields,
        max_work,
        wire_recursion,
        max_nodes,
        max_text_bytes,
    )
    .with_opaque_unknown_fields(true)
    .with_unknown_functions(true)
    .with_render_recursion_limit(render_recursion)
}

fn render_options() -> DecodeOptions {
    render_options_with(
        MAX_INPUT_BYTES,
        MAX_FIELDS,
        MAX_WORK_BYTES,
        MAX_RECURSION,
        MAX_NODES,
        MAX_TEXT_BYTES,
        MAX_RENDER_RECURSION,
    )
}

pub(super) fn exercise_render_source(source: &[u8]) {
    assert!(
        source.len() <= MAX_INPUT_BYTES,
        "render target constructed an input outside its finite profile"
    );
    let before = source.to_vec();
    let probe = decode_formula_archive_for_render(source, context(), render_options(), &mut ());
    assert_eq!(
        source,
        before.as_slice(),
        "formula render inspection modified source"
    );

    let Ok(inspected) = probe else {
        // The render decoder performs complete callback admission before it
        // invokes the sink. Re-run malformed inputs with the bounded sink to
        // make that no-partial-publication property explicit.
        let mut facts = RenderFacts::bounded(source);
        assert!(
            decode_formula_archive_for_render(source, context(), render_options(), &mut facts)
                .is_err()
        );
        facts.assert_empty();
        assert_eq!(source, before.as_slice(), "failed render modified source");
        return;
    };

    assert_render_report_bounds(&inspected);
    let mut facts = RenderFacts::bounded(source);
    let decoded =
        decode_formula_archive_for_render(source, context(), render_options(), &mut facts)
            .unwrap_or_else(|error| panic!("render probe and callback pass disagreed: {error:?}"));
    assert_eq!(decoded, inspected);
    assert_render_report_bounds(&decoded);
    assert!(
        !facts.events.is_empty(),
        "successful render emitted no events"
    );
    assert!(facts.max_render_depth <= MAX_RENDER_RECURSION);
    assert_generated_render_parity(source, &facts, &decoded);
    assert_render_limit_probes(source, &decoded, facts.max_render_depth);
    assert_eq!(source, before.as_slice(), "formula render modified source");
}

fn assert_render_report_bounds(report: &litchi_iwa_codecs::table::formula::DecodeReport) {
    assert!(report.bytes() <= MAX_INPUT_BYTES);
    assert!(report.fields() <= MAX_FIELDS);
    assert!(report.work() <= MAX_WORK_BYTES);
    assert!(report.max_depth() <= MAX_RECURSION);
    assert!(report.node_count() <= MAX_NODES);
    assert!(report.text_bytes() <= MAX_TEXT_BYTES);
    assert_eq!(report.allocations(), 0);
}

fn assert_render_limit_probes(
    source: &[u8],
    report: &litchi_iwa_codecs::table::formula::DecodeReport,
    render_depth: u32,
) {
    let exact = |bytes, fields, work, wire_depth, nodes, text, logical_depth| {
        render_options_with(bytes, fields, work, wire_depth, nodes, text, logical_depth)
    };
    let probe = |options: DecodeOptions| {
        let before = source.to_vec();
        let mut facts = RenderFacts::bounded(source);
        let error = decode_formula_archive_for_render(source, context(), options, &mut facts)
            .expect_err("max-minus-one render limit unexpectedly succeeded");
        assert!(
            error.resource_limit().is_some(),
            "render max-minus-one did not return a typed resource limit: {error:?}"
        );
        facts.assert_empty();
        assert_eq!(source, before.as_slice(), "render limit modified source");
    };

    let bytes = report.bytes();
    if bytes > 0 {
        probe(exact(
            bytes - 1,
            report.fields(),
            report.work(),
            report.max_depth(),
            report.node_count(),
            report.text_bytes(),
            render_depth,
        ));
    }
    let fields = report.fields();
    if fields > 0 {
        probe(exact(
            bytes,
            fields - 1,
            report.work(),
            report.max_depth(),
            report.node_count(),
            report.text_bytes(),
            render_depth,
        ));
    }
    let work = report.work();
    if work > 0 {
        probe(exact(
            bytes,
            fields,
            work - 1,
            report.max_depth(),
            report.node_count(),
            report.text_bytes(),
            render_depth,
        ));
    }
    let text = report.text_bytes();
    if text > 0 {
        probe(exact(
            bytes,
            fields,
            report.work(),
            report.max_depth(),
            report.node_count(),
            text - 1,
            render_depth,
        ));
    }
    let wire_depth = report.max_depth();
    if wire_depth > 0 {
        probe(exact(
            bytes,
            fields,
            report.work(),
            wire_depth - 1,
            report.node_count(),
            text,
            render_depth,
        ));
    }
    let nodes = report.node_count();
    if nodes > 0 {
        probe(exact(
            bytes,
            fields,
            report.work(),
            report.max_depth(),
            nodes - 1,
            text,
            render_depth,
        ));
    }
    if render_depth > 0 {
        probe(exact(
            bytes,
            fields,
            report.work(),
            report.max_depth(),
            nodes,
            text,
            render_depth - 1,
        ));
    }
}

#[derive(Default)]
struct GeneratedRenderSummary {
    nodes: usize,
    nested_arrays: usize,
    numbers: usize,
    strings: usize,
    dates: usize,
    durations: usize,
    functions: usize,
    lists: usize,
    arrays: usize,
    unknown_functions: usize,
}

fn assert_generated_render_parity(
    source: &[u8],
    facts: &RenderFacts,
    report: &litchi_iwa_codecs::table::formula::DecodeReport,
) {
    let Ok(generated) = FormulaArchive::decode_from_slice(source) else {
        // Opaque unknown fields are intentionally accepted by the render
        // adapter even when a future generated native schema rejects them.
        // The strict codec report and borrowed event sink remain authoritative
        // for that forward-compatible case.
        return;
    };
    let mut summary = GeneratedRenderSummary::default();
    summarize_generated_array(&generated.ast_node_array, &mut summary);
    assert_eq!(summary.nodes, report.node_count());
    assert_eq!(
        count_render_events(facts, EVENT_BEGIN_ARRAY),
        summary.nested_arrays + 1
    );
    assert_eq!(
        count_render_events(facts, EVENT_END_ARRAY),
        summary.nested_arrays + 1
    );
    assert_eq!(
        count_render_events(facts, EVENT_THUNK_BEGIN),
        count_kind_with_thunk(&generated.ast_node_array)
    );
    assert_eq!(
        count_render_events(facts, EVENT_THUNK_END),
        count_kind_with_thunk(&generated.ast_node_array)
    );
    assert_eq!(count_render_events(facts, EVENT_NUMBER), summary.numbers);
    assert_eq!(count_render_events(facts, EVENT_STRING), summary.strings);
    assert_eq!(count_render_events(facts, EVENT_DATE), summary.dates);
    assert_eq!(
        count_render_events(facts, EVENT_DURATION),
        summary.durations
    );
    assert_eq!(
        count_render_events(facts, EVENT_FUNCTION),
        summary.functions
    );
    assert_eq!(count_render_events(facts, EVENT_LIST), summary.lists);
    assert_eq!(count_render_events(facts, EVENT_ARRAY), summary.arrays);
    assert_eq!(
        count_render_events(facts, EVENT_UNKNOWN_FUNCTION),
        summary.unknown_functions
    );
}

fn summarize_generated_array(array: &AstNodeArrayArchive, summary: &mut GeneratedRenderSummary) {
    for node in &array.ast_node {
        summary.nodes = summary
            .nodes
            .checked_add(1)
            .expect("bounded generated formula node count");
        match node.ast_node_type {
            16 if node.ast_function_node_index.is_some() => summary.functions += 1,
            17 if node.ast_number_node_number.is_some() => summary.numbers += 1,
            19 if node.ast_string_node_string.is_some() => summary.strings += 1,
            20 if node.ast_date_node_date_num.is_some() => summary.dates += 1,
            21 if node.ast_duration_node_unit_num.is_some() => summary.durations += 1,
            24 => summary.arrays += 1,
            25 if node.ast_list_node_num_args.is_some() => summary.lists += 1,
            31 => summary.unknown_functions += 1,
            _ => {},
        }
        if let Some(nested) = &node.ast_thunk_node_array {
            summary.nested_arrays += 1;
            summarize_generated_array(nested, summary);
        }
    }
}

fn count_kind_with_thunk(array: &AstNodeArrayArchive) -> usize {
    array
        .ast_node
        .iter()
        .map(|node| {
            usize::from(node.ast_node_type == 26 && node.ast_thunk_node_array.is_some())
                + node
                    .ast_thunk_node_array
                    .as_ref()
                    .map(count_kind_with_thunk)
                    .unwrap_or_default()
        })
        .sum()
}

fn count_render_events(facts: &RenderFacts, tag: u8) -> usize {
    facts.events.iter().filter(|event| event.tag == tag).count()
}
