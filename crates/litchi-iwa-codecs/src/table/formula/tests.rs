use super::*;

fn put_varint(output: &mut Vec<u8>, mut value: u64) {
    loop {
        let mut byte = value as u8 & 0x7f;
        value >>= 7;
        if value != 0 {
            byte |= 0x80;
        }
        output.push(byte);
        if value == 0 {
            return;
        }
    }
}

fn key(output: &mut Vec<u8>, field: u32, wire: u8) {
    put_varint(output, (u64::from(field) << 3) | u64::from(wire));
}

fn varint(output: &mut Vec<u8>, field: u32, value: u64) {
    key(output, field, 0);
    put_varint(output, value);
}

fn bytes(output: &mut Vec<u8>, field: u32, value: &[u8]) {
    key(output, field, 2);
    put_varint(output, value.len() as u64);
    output.extend_from_slice(value);
}

fn fixed64(output: &mut Vec<u8>, field: u32, value: u64) {
    key(output, field, 1);
    output.extend_from_slice(&value.to_le_bytes());
}

fn zigzag(value: i32) -> u32 {
    ((value << 1) ^ (value >> 31)) as u32
}

fn node(kind: u32, fields: impl FnOnce(&mut Vec<u8>)) -> Vec<u8> {
    let mut output = Vec::new();
    varint(&mut output, 1, u64::from(kind));
    fields(&mut output);
    output
}

fn formula(nodes: &[Vec<u8>]) -> Vec<u8> {
    let mut ast = Vec::new();
    for node in nodes {
        bytes(&mut ast, 1, node);
    }
    let mut formula = Vec::new();
    bytes(&mut formula, 1, &ast);
    formula
}

fn context() -> FormulaContext {
    FormulaContext::new(7, 4, 5, 20, 20)
}

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(source.len(), 2_000_000, 100_000_000, 16, 100_000, 1_000_000)
}

#[derive(Default)]
struct Facts {
    nodes: Vec<FormulaNode>,
    precedents: Vec<LocalPrecedent>,
}

impl FormulaVisitor for Facts {
    fn visit_node(&mut self, node: FormulaNode) -> Result<(), DecodeError> {
        self.nodes.push(node);
        Ok(())
    }
    fn visit_precedent(&mut self, precedent: LocalPrecedent) -> Result<(), DecodeError> {
        self.precedents.push(precedent);
        Ok(())
    }
}

fn relative_range(begin: i32, end: Option<i32>) -> Vec<u8> {
    let mut range = Vec::new();
    varint(&mut range, 1, begin as u64);
    if let Some(end) = end {
        varint(&mut range, 2, end as u64);
    }
    range
}

fn local_colon_tract(
    include_default: bool,
    include_unknown: bool,
    include_duplicate_column: bool,
    malformed_begin: bool,
) -> Vec<u8> {
    let mut sticky = Vec::new();
    for field in 1..=4 {
        varint(&mut sticky, field, 0);
    }

    let mut tract = Vec::new();
    if !malformed_begin {
        bytes(&mut tract, 1, &relative_range(-3, Some(-2)));
    }
    bytes(&mut tract, 2, &relative_range(-3, Some(-2)));
    if include_duplicate_column {
        bytes(&mut tract, 1, &relative_range(-1, Some(-1)));
    }
    if include_default {
        varint(&mut tract, 5, 1);
    }
    if include_unknown {
        varint(&mut tract, 6, 1);
    }

    formula(&[node(67, |node| {
        bytes(node, 33, &sticky);
        bytes(node, 40, &tract);
    })])
}

fn reason(error: DecodeError) -> InvalidReason {
    error.invalid_reason().unwrap()
}

#[derive(Default)]
struct DependencyFacts {
    precedents: Vec<LocalPrecedent>,
    unsupported: Vec<UnsupportedLocal>,
    calls: usize,
}

impl FormulaDependencyVisitor for DependencyFacts {
    fn visit_precedent(&mut self, precedent: LocalPrecedent) -> Result<(), DecodeError> {
        self.calls += 1;
        self.precedents.push(precedent);
        Ok(())
    }
    fn visit_unsupported_local(&mut self, node: UnsupportedLocal) -> Result<(), DecodeError> {
        self.calls += 1;
        self.unsupported.push(node);
        Ok(())
    }
}

#[derive(Default)]
struct Calls(usize);

impl FormulaVisitor for Calls {
    fn visit_node(&mut self, _node: FormulaNode) -> Result<(), DecodeError> {
        self.0 += 1;
        Ok(())
    }
    fn visit_precedent(&mut self, _precedent: LocalPrecedent) -> Result<(), DecodeError> {
        self.0 += 1;
        Ok(())
    }
}

fn write_options(
    bytes: usize,
    fields: usize,
    work: usize,
    nodes: usize,
    text: usize,
    depth: u32,
) -> DecodeOptions {
    DecodeOptions::new(bytes, fields, work, depth, nodes, text)
}

fn broad_write_options() -> DecodeOptions {
    write_options(
        8 * 1024 * 1024,
        1_000_000,
        100_000_000,
        100_000,
        1_000_000,
        16,
    )
}

fn resolved_context() -> (FormulaWriteContext, [ResolvedFormulaWriteOwner; 1]) {
    (
        FormulaWriteContext::new(7, 4, 5, 20, 20),
        [ResolvedFormulaWriteOwner::new(
            FormulaWriteOwnerUid::from_halves(0xe24e_294b_3170_bbd8, 0xbd57_cadc_10f6_658a),
            9,
            8,
            10,
        )],
    )
}

fn read_registry(owners: &[ResolvedFormulaWriteOwner]) -> ResolvedFormulaReadRegistry {
    let mut order: Vec<_> = (0..owners.len()).collect();
    order.sort_unstable_by_key(|index| owners[*index].internal_owner);
    let options = broad_write_options();
    let plan = plan_resolved_formula_read_registry(owners, &order, options).unwrap();
    execute_resolved_formula_read_registry_plan(plan, options).unwrap()
}

#[derive(Default)]
struct WriteFacts {
    precedents: Vec<FormulaWritePrecedent>,
    ranges: Vec<FormulaWriteRange>,
}

impl FormulaWriteDependencyVisitor for WriteFacts {
    fn visit_precedent(&mut self, value: FormulaWritePrecedent) -> Result<(), DecodeError> {
        self.precedents.push(value);
        Ok(())
    }
    fn visit_range(&mut self, value: FormulaWriteRange) -> Result<(), DecodeError> {
        self.ranges.push(value);
        Ok(())
    }
}

#[derive(Default)]
struct ResolvedReadFacts {
    nodes: Vec<FormulaNode>,
    precedents: Vec<LocalPrecedent>,
    ranges: Vec<FormulaWriteRange>,
    text: Vec<String>,
}

impl FormulaVisitor for ResolvedReadFacts {
    fn visit_node(&mut self, node: FormulaNode) -> Result<(), DecodeError> {
        self.nodes.push(node);
        Ok(())
    }
    fn visit_precedent(&mut self, precedent: LocalPrecedent) -> Result<(), DecodeError> {
        self.precedents.push(precedent);
        Ok(())
    }
    fn visit_range(&mut self, range: FormulaWriteRange) -> Result<(), DecodeError> {
        self.ranges.push(range);
        Ok(())
    }
    fn visit_text(&mut self, value: &str) -> Result<(), DecodeError> {
        self.text.push(value.to_owned());
        Ok(())
    }
}

impl FormulaDependencyVisitor for ResolvedReadFacts {
    fn visit_node(&mut self, node: FormulaNode) -> Result<(), DecodeError> {
        self.nodes.push(node);
        Ok(())
    }
    fn visit_precedent(&mut self, precedent: LocalPrecedent) -> Result<(), DecodeError> {
        self.precedents.push(precedent);
        Ok(())
    }
    fn visit_range(&mut self, range: FormulaWriteRange) -> Result<(), DecodeError> {
        self.ranges.push(range);
        Ok(())
    }
    fn visit_text(&mut self, value: &str) -> Result<(), DecodeError> {
        self.text.push(value.to_owned());
        Ok(())
    }
}

#[cfg(test)]
mod dependencies_tests;
#[cfg(test)]
mod registry_tests;
#[cfg(test)]
mod render_tests;
#[cfg(test)]
mod resolved_tests;
#[cfg(test)]
mod scalar_tests;
#[cfg(test)]
mod writer_tests;
