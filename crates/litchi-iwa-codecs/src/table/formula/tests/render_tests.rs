use super::*;

#[derive(Default)]
struct RenderCalls {
    events: Vec<&'static str>,
    strings: Vec<String>,
    numbers: Vec<u64>,
    arrays: Vec<(u32, u32)>,
    unknown_functions: Vec<(Option<String>, u32)>,
    categories: usize,
    colon_tracts: usize,
}

impl FormulaRenderVisitor for RenderCalls {
    fn visit(&mut self, event: FormulaRenderEvent<'_>) -> Result<(), DecodeError> {
        match event {
            FormulaRenderEvent::BeginArray { .. } => self.events.push("begin-array"),
            FormulaRenderEvent::EndArray => self.events.push("end-array"),
            FormulaRenderEvent::ThunkBegin => self.events.push("thunk-begin"),
            FormulaRenderEvent::ThunkEnd => self.events.push("thunk-end"),
            FormulaRenderEvent::Binary(BinaryOperator::Add) => self.events.push("add"),
            FormulaRenderEvent::Binary(_) => self.events.push("binary"),
            FormulaRenderEvent::Negation => self.events.push("negation"),
            FormulaRenderEvent::PlusSign => self.events.push("plus"),
            FormulaRenderEvent::Percent => self.events.push("percent"),
            FormulaRenderEvent::Number { value } => {
                self.events.push("number");
                self.numbers.push(value.to_bits());
            },
            FormulaRenderEvent::String(value) => {
                self.events.push("string");
                self.strings.push(value.to_owned());
            },
            FormulaRenderEvent::Boolean(_) => self.events.push("boolean"),
            FormulaRenderEvent::Token(_) => self.events.push("token"),
            FormulaRenderEvent::Date { value } => {
                self.events.push("date");
                self.numbers.push(value.to_bits());
            },
            FormulaRenderEvent::Duration { value } => {
                self.events.push("duration");
                self.numbers.push(value.to_bits());
            },
            FormulaRenderEvent::EmptyArgument => self.events.push("empty"),
            FormulaRenderEvent::Function { .. } => self.events.push("function"),
            FormulaRenderEvent::List { .. } => self.events.push("list"),
            FormulaRenderEvent::Array { columns, rows } => {
                self.events.push("array");
                self.arrays.push((columns, rows));
            },
            FormulaRenderEvent::UnknownFunction {
                name,
                argument_count,
            } => {
                self.events.push("unknown-function");
                self.unknown_functions
                    .push((name.map(str::to_owned), argument_count));
            },
            FormulaRenderEvent::CellReference(_) => self.events.push("cell-reference"),
            FormulaRenderEvent::LocalCellReference(_) => self.events.push("local"),
            FormulaRenderEvent::CrossTableCellReference(_) => self.events.push("cross"),
            FormulaRenderEvent::Colon => self.events.push("colon"),
            FormulaRenderEvent::ColonWithUids => self.events.push("colon-uids"),
            FormulaRenderEvent::ColonTract(_) => {
                self.events.push("colon-tract");
                self.colon_tracts += 1;
            },
            FormulaRenderEvent::CategoryReference(_) => {
                self.events.push("category");
                self.categories += 1;
            },
            FormulaRenderEvent::ReferenceError => self.events.push("ref-error"),
            FormulaRenderEvent::AppendWhitespace => self.events.push("append-whitespace"),
            FormulaRenderEvent::PrependWhitespace => self.events.push("prepend-whitespace"),
            FormulaRenderEvent::Ignored { .. } => self.events.push("ignored"),
        }
        Ok(())
    }
}

fn render_options(source: &[u8]) -> DecodeOptions {
    options(source)
        .with_opaque_unknown_fields(true)
        .with_render_recursion_limit(64)
}

fn ast_array(nodes: &[Vec<u8>]) -> Vec<u8> {
    let mut output = Vec::new();
    for node in nodes {
        bytes(&mut output, 1, node);
    }
    output
}

fn uuid(lower: u64, upper: u64) -> Vec<u8> {
    let mut output = Vec::new();
    varint(&mut output, 1, lower);
    varint(&mut output, 2, upper);
    output
}

#[test]
fn render_visitor_streams_legacy_fields_and_nested_thunks() {
    let string = node(19, |node| bytes(node, 6, b"borrowed"));
    let date = node(20, |node| fixed64(node, 7, 86_400.5f64.to_bits()));
    let duration = node(21, |node| fixed64(node, 8, 3.25f64.to_bits()));
    let array = node(24, |node| {
        varint(node, 11, 2);
        varint(node, 12, 1);
    });
    let list = node(25, |node| varint(node, 13, 2));
    let unknown_function = node(31, |node| {
        bytes(node, 17, b"NATIVE_FN");
        varint(node, 18, 2);
    });
    let local = node(27, |node| {
        let mut reference = Vec::new();
        varint(&mut reference, 1, 2);
        varint(&mut reference, 2, 3);
        varint(&mut reference, 3, 1);
        varint(&mut reference, 4, 0);
        bytes(node, 15, &reference);
    });
    let cross = node(28, |node| {
        let mut reference = Vec::new();
        varint(&mut reference, 1, 2);
        varint(&mut reference, 2, 3);
        varint(&mut reference, 3, 0);
        varint(&mut reference, 4, 1);
        let mut table = Vec::new();
        varint(&mut table, 2, 11);
        varint(&mut table, 3, 12);
        varint(&mut table, 4, 13);
        varint(&mut table, 5, 14);
        bytes(&mut reference, 5, &table);
        bytes(node, 16, &reference);
    });
    let coordinate = node(36, |node| {
        let mut column = Vec::new();
        varint(&mut column, 1, u64::from(zigzag(1)));
        varint(&mut column, 2, 1);
        let mut row = Vec::new();
        varint(&mut row, 1, u64::from(zigzag(-1)));
        bytes(node, 26, &column);
        bytes(node, 27, &row);
    });
    let category = node(66, |node| {
        let mut category = Vec::new();
        bytes(&mut category, 1, &uuid(1, 2));
        bytes(&mut category, 2, &uuid(3, 4));
        varint(&mut category, 3, 1);
        varint(&mut category, 4, 0);
        let mut uid_list = Vec::new();
        bytes(&mut uid_list, 1, &uuid(5, 6));
        bytes(&mut category, 6, &uid_list);
        let mut preserve = Vec::new();
        varint(&mut preserve, 1, 1);
        varint(&mut preserve, 2, 0);
        bytes(&mut category, 7, &preserve);
        bytes(&mut category, 9, &uuid(7, 8));
        bytes(&mut category, 10, &uuid(9, 10));
        bytes(node, 39, &{
            let mut wrapper = Vec::new();
            bytes(&mut wrapper, 1, &category);
            wrapper
        });
    });
    let colon_tract = node(67, |node| {
        let mut sticky = Vec::new();
        varint(&mut sticky, 1, 0);
        varint(&mut sticky, 2, 0);
        varint(&mut sticky, 3, 0);
        varint(&mut sticky, 4, 0);
        bytes(node, 33, &sticky);
        let mut colon = Vec::new();
        let mut column = Vec::new();
        varint(&mut column, 1, (-1i64) as u64);
        bytes(&mut colon, 1, &column);
        let mut row = Vec::new();
        varint(&mut row, 1, (-2i64) as u64);
        bytes(&mut colon, 2, &row);
        bytes(node, 40, &colon);
    });
    let thunk = node(26, |output| {
        let empty = node(22, |_| {});
        let nested = ast_array(&[string.clone(), empty]);
        bytes(output, 14, &nested);
    });
    let unknown_enum = node(0, |_| {});
    let unknown_negative_enum = {
        let mut output = Vec::new();
        varint(&mut output, 1, u64::MAX);
        output
    };
    let source = formula(&[
        date,
        duration,
        array,
        list,
        unknown_function,
        local,
        cross,
        coordinate,
        category,
        colon_tract,
        thunk,
        unknown_enum,
        unknown_negative_enum,
    ]);
    let mut calls = RenderCalls::default();
    decode_formula_archive_for_render(&source, context(), render_options(&source), &mut calls)
        .unwrap();
    assert!(
        calls
            .events
            .windows(2)
            .any(|pair| pair == ["thunk-begin", "begin-array"])
    );
    assert!(calls.events.contains(&"date"));
    assert!(calls.events.contains(&"duration"));
    assert!(calls.events.contains(&"array"));
    assert!(calls.events.contains(&"list"));
    assert!(calls.events.contains(&"local"));
    assert!(calls.events.contains(&"cross"));
    assert!(calls.events.contains(&"cell-reference"));
    assert!(calls.events.contains(&"category"));
    assert!(calls.events.contains(&"colon-tract"));
    assert!(calls.events.contains(&"add"));
    assert_eq!(calls.strings, ["borrowed"]);
    assert_eq!(calls.unknown_functions, [(Some("NATIVE_FN".to_owned()), 2)]);
    assert_eq!(calls.arrays, [(2, 1)]);
    assert_eq!(calls.colon_tracts, 1);
    assert_eq!(calls.categories, 1);
}

#[test]
fn render_number_retains_decimal128_sidecars() {
    let value = 0.75f64;
    let (decimal_low, decimal_high) = formula_decimal128_parts(value).unwrap();
    let source = formula(&[node(17, |node| {
        fixed64(node, 4, value.to_bits());
        varint(node, 42, decimal_low);
        varint(node, 43, decimal_high);
    })]);

    let mut calls = RenderCalls::default();
    let report =
        decode_formula_archive_for_render(&source, context(), render_options(&source), &mut calls)
            .expect("render compatibility should retain decimal sidecars");

    assert_eq!(report.node_count(), 1);
    assert_eq!(calls.events, ["begin-array", "number", "end-array"]);
    assert_eq!(calls.numbers, [value.to_bits()]);
}

#[test]
fn render_visitor_is_atomic_for_malformed_nested_payload_and_limits() {
    let malformed_category = node(66, |node| {
        let mut category = Vec::new();
        bytes(&mut category, 1, &uuid(1, 2));
        bytes(&mut category, 2, &uuid(3, 4));
        varint(&mut category, 3, 1);
        varint(&mut category, 4, 0);
        let mut preserve = Vec::new();
        varint(&mut preserve, 1, 1);
        bytes(&mut category, 7, &preserve);
        let mut wrapper = Vec::new();
        bytes(&mut wrapper, 1, &category);
        bytes(node, 39, &wrapper);
    });
    let source = formula(&[malformed_category]);
    let mut calls = RenderCalls::default();
    assert!(
        decode_formula_archive_for_render(&source, context(), render_options(&source), &mut calls,)
            .is_err()
    );
    assert!(calls.events.is_empty());

    let thunk = node(26, |output| {
        let inner = node(17, |node| fixed64(node, 4, 1.0f64.to_bits()));
        let middle = node(26, |node| {
            let nested = ast_array(&[inner]);
            bytes(node, 14, &nested);
        });
        let nested = ast_array(&[middle]);
        bytes(output, 14, &nested);
    });
    let source = formula(&[thunk]);
    let mut calls = RenderCalls::default();
    decode_formula_archive_for_render(
        &source,
        context(),
        render_options(&source).with_render_recursion_limit(3),
        &mut calls,
    )
    .unwrap();
    assert!(!calls.events.is_empty());
    let mut calls = RenderCalls::default();
    assert!(
        decode_formula_archive_for_render(
            &source,
            context(),
            render_options(&source).with_render_recursion_limit(2),
            &mut calls,
        )
        .is_err()
    );
    assert!(calls.events.is_empty());
}

#[test]
fn render_scalar_and_unknown_gap_parity_is_strict_and_atomic() {
    let invalid_node_type = {
        let mut output = Vec::new();
        // 0x8000_0000 is neither a positive int32 nor a sign-extended
        // negative int32; the package envelope rejects this mid-range
        // representation before Buffa projection.
        varint(&mut output, 1, 0x8000_0000);
        output
    };
    let source = formula(&[invalid_node_type]);
    let mut calls = RenderCalls::default();
    assert!(
        decode_formula_archive_for_render(&source, context(), render_options(&source), &mut calls,)
            .is_err()
    );
    assert!(calls.events.is_empty());

    let invalid_int32_scalar = node(20, |node| varint(node, 9, 0x8000_0000));
    let source = formula(&[invalid_int32_scalar]);
    let mut calls = RenderCalls::default();
    assert!(
        decode_formula_archive_for_render(&source, context(), render_options(&source), &mut calls,)
            .is_err()
    );
    assert!(calls.events.is_empty());

    let non_kind_thunk = node(1, |node| {
        // The nested array contains a node without its required type.
        let malformed_array = ast_array(&[Vec::new()]);
        bytes(node, 14, &malformed_array);
    });
    let source = formula(&[non_kind_thunk]);
    let mut calls = RenderCalls::default();
    assert!(
        decode_formula_archive_for_render(&source, context(), render_options(&source), &mut calls,)
            .is_err()
    );
    assert!(calls.events.is_empty());

    let repeated_unknown_gap = node(1, |node| {
        varint(node, 31, 1);
        varint(node, 31, 2);
    });
    let source = formula(&[repeated_unknown_gap]);
    let mut calls = RenderCalls::default();
    decode_formula_archive_for_render(&source, context(), render_options(&source), &mut calls)
        .unwrap();
    assert!(calls.events.contains(&"add"));
}

#[test]
fn render_ignored_thunks_have_exact_two_pass_accounting_and_wire_depth() {
    let nested = node(19, |node| bytes(node, 6, b"ignored"));
    let outer = node(1, |node| bytes(node, 14, &ast_array(&[nested])));
    let source = formula(&[outer]);

    let mut probe_calls = RenderCalls::default();
    let report = decode_formula_archive_for_render(
        &source,
        context(),
        render_options(&source),
        &mut probe_calls,
    )
    .unwrap();
    assert_eq!(report.node_count(), 2);
    assert_eq!(report.max_depth(), 4);
    assert_eq!(report.text_bytes(), "ignored".len() * 2);
    assert_eq!(probe_calls.events, ["begin-array", "add", "end-array"]);
    assert!(probe_calls.strings.is_empty());

    let limits = |fields, work, text, raw_depth| {
        DecodeOptions::new(
            source.len(),
            fields,
            work,
            raw_depth,
            report.node_count(),
            text,
        )
        .with_opaque_unknown_fields(true)
        .with_render_recursion_limit(2)
    };

    let mut exact_calls = RenderCalls::default();
    let exact = decode_formula_archive_for_render(
        &source,
        context(),
        limits(report.fields(), report.work(), report.text_bytes(), 4),
        &mut exact_calls,
    )
    .unwrap();
    assert_eq!(exact, report);
    assert_eq!(exact_calls.events, probe_calls.events);

    for options in [
        limits(report.fields() - 1, report.work(), report.text_bytes(), 4),
        limits(report.fields(), report.work() - 1, report.text_bytes(), 4),
        limits(report.fields(), report.work(), report.text_bytes() - 1, 4),
        limits(report.fields(), report.work(), report.text_bytes(), 3),
    ] {
        let mut calls = RenderCalls::default();
        assert!(
            decode_formula_archive_for_render(&source, context(), options, &mut calls).is_err()
        );
        assert!(calls.events.is_empty());
    }
}
