//! Traversals of an [`Expr`] that need no stack for its depth: a formula of
//! 8,192 characters such as `1+1+1+…` is a tree of thousands of levels.

use super::{Expr, MAX_COLUMN, MAX_ROW, Target};

impl Expr {
    /// The operands or arguments directly below this node.
    fn children(&self) -> [&[Self]; 2] {
        match self {
            Self::Call(_, arguments) => [arguments, &[]],
            Self::Unary(_, operand) | Self::Percent(operand) | Self::Paren(operand) => {
                [std::slice::from_ref(operand), &[]]
            },
            Self::Binary(_, left, right) => {
                [std::slice::from_ref(left), std::slice::from_ref(right)]
            },
            _ => [&[], &[]],
        }
    }

    pub(super) fn children_mut(&mut self) -> [&mut [Self]; 2] {
        match self {
            Self::Call(_, arguments) => [arguments, &mut []],
            Self::Unary(_, operand) | Self::Percent(operand) | Self::Paren(operand) => {
                [std::slice::from_mut(operand), &mut []]
            },
            Self::Binary(_, left, right) => {
                [std::slice::from_mut(left), std::slice::from_mut(right)]
            },
            _ => [&mut [], &mut []],
        }
    }

    /// Calls `visit` on this node and every node below it.
    pub fn walk(&self, visit: &mut impl FnMut(&Self)) {
        let mut pending = Vec::new();
        let mut next = Some(self);
        while let Some(node) = next {
            visit(node);
            let [first, second] = node.children();
            pending.extend(first.iter().chain(second).rev());
            next = pending.pop();
        }
    }

    /// Calls `visit` mutably on every node, children first.
    pub fn walk_mut(&mut self, visit: &mut impl FnMut(&mut Self)) {
        // The nodes above `node`, each with the position of the child taken
        // out of it.
        let mut above: Vec<(Self, usize)> = Vec::new();
        let mut node = std::mem::replace(self, Self::Missing);
        let mut position = 0;
        loop {
            let [first, second] = node.children_mut();
            let child = if position < first.len() {
                first.get_mut(position)
            } else {
                second.get_mut(position - first.len())
            };
            if let Some(child) = child {
                if child.children().iter().all(|operands| operands.is_empty()) {
                    visit(child);
                    position += 1;
                } else {
                    let child = std::mem::replace(child, Self::Missing);
                    above.push((std::mem::replace(&mut node, child), position));
                    position = 0;
                }
                continue;
            }
            visit(&mut node);
            let Some((parent, taken)) = above.pop() else {
                break;
            };
            let child = std::mem::replace(&mut node, parent);
            let [first, second] = node.children_mut();
            if let Some(slot) = first.iter_mut().chain(second).nth(taken) {
                *slot = child;
            }
            position = taken + 1;
        }
        *self = node;
    }

    /// Rewrites areas spanning every row (or column) of the Excel 2007+
    /// grid as whole-column (or whole-row) references.
    #[must_use]
    pub fn whole_lines(mut self) -> Self {
        let mut pending = vec![&mut self];
        while let Some(node) = pending.pop() {
            if let Self::Reference(reference) = node {
                if let Target::Area(first, last) = reference.target {
                    if first.row == 0 && last.row == MAX_ROW {
                        reference.target = Target::Columns(first, last);
                    } else if first.column == 0 && last.column == MAX_COLUMN {
                        reference.target = Target::Rows(first, last);
                    }
                }
                continue;
            }
            for children in node.children_mut() {
                pending.extend(children);
            }
        }
        self
    }

    /// The largest nesting depth of function calls.
    #[must_use]
    pub fn call_depth(&self) -> usize {
        let mut deepest = 0;
        let mut pending = vec![(self, 0)];
        while let Some((node, above)) = pending.pop() {
            let depth = above + usize::from(matches!(node, Self::Call(..)));
            deepest = deepest.max(depth);
            for children in node.children() {
                pending.extend(children.iter().map(|child| (child, depth)));
            }
        }
        deepest
    }

    /// This node with its operands left out.
    fn without_children(&self) -> Self {
        let hole = || Box::new(Self::Missing);
        match self {
            Self::Number(value) => Self::Number(*value),
            Self::Text(text) => Self::Text(text.clone()),
            Self::Bool(value) => Self::Bool(*value),
            Self::Error(error) => Self::Error(*error),
            Self::Array(rows) => Self::Array(rows.clone()),
            Self::Missing => Self::Missing,
            Self::Reference(reference) => Self::Reference(reference.clone()),
            Self::Name(name) => Self::Name(name.clone()),
            Self::Structured(text) => Self::Structured(text.clone()),
            Self::Call(function, arguments) => Self::Call(
                function.clone(),
                arguments.iter().map(|_| Self::Missing).collect(),
            ),
            Self::Unary(operator, _) => Self::Unary(*operator, hole()),
            Self::Binary(operator, ..) => Self::Binary(*operator, hole(), hole()),
            Self::Percent(_) => Self::Percent(hole()),
            Self::Paren(_) => Self::Paren(hole()),
        }
    }
}

impl Clone for Expr {
    fn clone(&self) -> Self {
        let mut copy = Self::Missing;
        let mut pending = vec![(self, &mut copy)];
        while let Some((source, target)) = pending.pop() {
            *target = source.without_children();
            for (from, to) in source.children().into_iter().zip(target.children_mut()) {
                pending.extend(from.iter().zip(to));
            }
        }
        copy
    }
}

impl Drop for Expr {
    fn drop(&mut self) {
        let nested = |node: &Self| node.children().iter().any(|below| !below.is_empty());
        let mut pending = Vec::new();
        let detach = |node: &mut Self, pending: &mut Vec<Self>| {
            for operands in node.children_mut() {
                for operand in operands {
                    // An operand over leaves only is dropped in place.
                    if operand.children().into_iter().flatten().any(nested) {
                        pending.push(std::mem::replace(operand, Self::Missing));
                    }
                }
            }
        };
        detach(self, &mut pending);
        while let Some(mut node) = pending.pop() {
            detach(&mut node, &mut pending);
        }
    }
}

#[cfg(test)]
mod tests {
    use crate::formula::text::{clean_rendered, parse, print};
    use crate::formula::{BinaryOp, Expr, Function, Target};

    #[test]
    fn traversals_keep_the_order_of_operands() {
        let text = "IF(A1>1,SUM(A1:A1048576,-B2%),(C3+4)*{1,2;3,4})&\"x\"";
        let mut expr = parse(text).unwrap();
        let copy = expr.clone();
        assert_eq!(copy, expr);
        assert_eq!(print(&copy), text);
        assert_eq!(expr.call_depth(), 2);
        let name = |node: &Expr| match node {
            Expr::Binary(operator, ..) => operator.text().to_owned(),
            Expr::Call(Function::Named(name), _) => name.clone(),
            Expr::Unary(..) => "neg".to_owned(),
            Expr::Percent(_) => "%".to_owned(),
            Expr::Paren(_) => "()".to_owned(),
            other => print(other),
        };
        let mut before = Vec::new();
        expr.walk(&mut |node| before.push(name(node)));
        assert_eq!(
            before.join(" "),
            "& IF > A1 1 SUM A1:A1048576 neg % B2 * () + C3 4 {1,2;3,4} \"x\""
        );
        let mut after = Vec::new();
        expr.walk_mut(&mut |node| after.push(name(node)));
        assert_eq!(
            after.join(" "),
            "A1 1 > A1:A1048576 B2 % neg SUM C3 4 + () {1,2;3,4} * IF \"x\" &"
        );
        assert_eq!(expr, copy);
        let mut whole = 0;
        expr.whole_lines().walk(&mut |node| {
            whole += usize::from(
                matches!(node, Expr::Reference(r) if matches!(r.target, Target::Columns(..))),
            );
        });
        assert_eq!(whole, 1);
    }

    #[test]
    fn the_longest_formulas_need_little_stack() {
        let run = || {
            let mut trees: Vec<_> = [
                format!("{}A1", "1+".repeat(4095)),
                format!("A1{}", "&1".repeat(4095)),
                format!("A1{}", "=1".repeat(4095)),
                format!("A1{}", "%".repeat(8190)),
                format!("A1{}", ",A1".repeat(2730)),
                format!("A1{}", " A1".repeat(2730)),
            ]
            .into_iter()
            .map(|text| (parse(&text).unwrap(), text))
            .collect();
            // Token readers also build trees that lean to the right.
            let mut expr = Expr::Number(1.0);
            for _ in 0..8000 {
                let group = Expr::Paren(Box::new(expr));
                expr = Expr::Binary(BinaryOp::Sub, Box::new(Expr::Number(1.0)), Box::new(group));
            }
            let text = format!("{}1{}", "1-(".repeat(8000), ")".repeat(8000));
            trees.push((expr, text));
            for (expr, text) in trees {
                let mut copy = clean_rendered(expr.clone()).whole_lines();
                copy.walk_mut(&mut |_| {});
                assert_eq!(copy.call_depth(), 0);
                if text.starts_with("1-(") {
                    // The innermost pair holds a number and is implied.
                    assert_eq!(print(&copy).len(), text.len() - 2);
                } else {
                    assert_eq!(print(&copy), text);
                }
            }
        };
        std::thread::Builder::new()
            .stack_size(128 << 10)
            .spawn(run)
            .unwrap()
            .join()
            .unwrap();
    }
}
