//! Bound both parser recursion and the trees passed to recursive consumers.
//! Postfix and left-associative operators grow a tree without another call.

use super::{ParseError, Parser};

// Unoptimized grouping and printing need larger frames on the default
// worker stack. Count nodes along each path independently of argument count.
const MAX_HEIGHT: usize = if cfg!(debug_assertions) { 512 } else { 4096 };

impl Parser {
    pub(super) fn extend_tree(&mut self, other: usize) -> Result<(), ParseError> {
        self.height = self.height.max(other) + 1;
        if self.height > MAX_HEIGHT {
            return Err(self.error());
        }
        Ok(())
    }
}

#[test]
fn bounded_text_and_tree_depth() {
    use super::{clean_rendered, parse, print};
    for (prefix, suffix) in [("(", ")"), ("SUM(", ")"), ("-", ""), ("1+", ""), ("", "%")] {
        let input = format!("{}1{}", prefix.repeat(100_000), suffix.repeat(100_000));
        assert!(parse(&input).is_err(), "{prefix} {suffix}");
    }
    let chain = format!("{}1", "1+".repeat(MAX_HEIGHT));
    assert_eq!(print(&clean_rendered(parse(&chain).unwrap())), chain);
    let wide = format!("SUM({}1)", "1,".repeat(10_000));
    assert!(parse(&wide).is_ok());
}
