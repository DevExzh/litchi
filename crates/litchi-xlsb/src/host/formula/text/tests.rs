use super::Compiler;
use crate::formula::{Parser, function_table::BUILTIN_FUNCTIONS};
use crate::raw::Limits;

#[test]
fn whole_column_calls_match_excel() {
    // One Excel-saved call per worksheet function in Ftab order. Each
    // argument is A:A. The last token records the arity of variadic calls.
    let mut data =
        include_bytes!("../../../../../../test-data/xlsb/formulas/columns.bin").as_slice();
    for &(id, name, min, max) in BUILTIN_FUNCTIONS {
        let size = usize::from(u16::from_le_bytes([data[0], data[1]]));
        let (expected, rest) = data[2..].split_at(size);
        data = rest;
        assert!(expected.ends_with(&id.to_le_bytes()), "{name}");
        let count = if min == max { min } else { expected[size - 3] };
        let args = vec!["A:A"; usize::from(count)].join(",");
        let text = format!("{name}({args})");
        let compiled = Compiler::compile(&text).unwrap();
        assert_eq!(compiled.rgce, expected, "{text}");
        Parser::new(expected, Limits::DEFAULT).parse().unwrap();
    }
    assert!(data.is_empty());
}
