//! Bound both parser recursion and the height of the trees it builds.
//! Postfix and left-associative operators grow a tree without another call.

use super::{ParseError, Parser};

// Excel's longest formula, 8,192 characters, has fewer levels. Count nodes
// along each path independently of argument count.
const MAX_HEIGHT: usize = 8192;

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
    use super::parse;
    for (prefix, suffix) in [("(", ")"), ("SUM(", ")"), ("-", ""), ("1+", ""), ("", "%")] {
        let input = format!("{}1{}", prefix.repeat(100_000), suffix.repeat(100_000));
        assert!(parse(&input).is_err(), "{prefix} {suffix}");
    }
    let wide = format!("SUM({}1)", "1,".repeat(10_000));
    assert!(parse(&wide).is_ok());
}
