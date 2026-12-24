//! Traversals of an [`Expr`] that need no stack for its depth: a formula of
//! 8,192 characters such as `1+1+1+…` is a tree of thousands of levels.

use super::{Expr, Function, MAX_COLUMN, MAX_ROW, NameRef, Target};

/// The levels a traversal follows by recursion, which is faster, before it
/// keeps the nodes it has to return to in a list.
const RECURSION: usize = 64;

/// The levels of nested operands that are dropped by recursion.
const SHALLOW: usize = 8;

impl Expr {
    const fn has_operands(&self) -> bool {
        match self {
            Self::Call(_, arguments) => !arguments.is_empty(),
            Self::Unary(..) | Self::Percent(_) | Self::Paren(_) | Self::Binary(..) => true,
            _ => false,
        }
    }

    /// Queue the nodes directly below this one, the first one last.
    fn queue_operands<'a>(&'a self, pending: &mut Vec<&'a Self>) {
        match self {
            Self::Call(_, arguments) => pending.extend(arguments.iter().rev()),
            Self::Unary(_, operand) | Self::Percent(operand) | Self::Paren(operand) => {
                pending.push(operand);
            },
            Self::Binary(_, left, right) => {
                pending.push(right);
                pending.push(left);
            },
            _ => {},
        }
    }

    /// The node directly below this one at `position`.
    fn operand_mut(&mut self, position: usize) -> Option<&mut Self> {
        match (self, position) {
            (Self::Call(_, arguments), _) => arguments.get_mut(position),
            (Self::Unary(_, operand) | Self::Percent(operand) | Self::Paren(operand), 0)
            | (Self::Binary(_, operand, _), 0)
            | (Self::Binary(_, _, operand), 1) => Some(operand),
            _ => None,
        }
    }

    /// Calls `visit` on this node and every node below it.
    pub fn walk(&self, visit: &mut impl FnMut(&Self)) {
        self.walk_within(visit, RECURSION);
    }

    fn walk_within(&self, visit: &mut dyn FnMut(&Self), levels: usize) {
        if levels == 0 {
            let mut pending = vec![self];
            while let Some(node) = pending.pop() {
                visit(node);
                node.queue_operands(&mut pending);
            }
            return;
        }
        visit(self);
        match self {
            Self::Call(_, arguments) => {
                for argument in arguments {
                    argument.walk_within(visit, levels - 1);
                }
            },
            Self::Unary(_, operand) | Self::Percent(operand) | Self::Paren(operand) => {
                operand.walk_within(visit, levels - 1);
            },
            Self::Binary(_, left, right) => {
                left.walk_within(visit, levels - 1);
                right.walk_within(visit, levels - 1);
            },
            _ => {},
        }
    }

    /// Calls `visit` mutably on every node, children first.
    pub fn walk_mut(&mut self, visit: &mut impl FnMut(&mut Self)) {
        self.walk_mut_within(visit, RECURSION);
    }

    fn walk_mut_within(&mut self, visit: &mut dyn FnMut(&mut Self), levels: usize) {
        if levels == 0 && self.has_operands() {
            self.walk_detached(visit);
            return;
        }
        let mut position = 0;
        while let Some(operand) = self.operand_mut(position) {
            operand.walk_mut_within(visit, levels - 1);
            position += 1;
        }
        visit(self);
    }

    /// Takes each node out of the one above it while the nodes below it are
    /// visited.
    fn walk_detached(&mut self, visit: &mut dyn FnMut(&mut Self)) {
        // The nodes above `node`, each with the position of the one missing.
        let mut above: Vec<(Self, usize)> = Vec::new();
        let mut node = std::mem::replace(self, Self::Missing);
        let mut position = 0;
        loop {
            if let Some(operand) = node.operand_mut(position) {
                let operand = std::mem::replace(operand, Self::Missing);
                above.push((std::mem::replace(&mut node, operand), position));
                position = 0;
                continue;
            }
            visit(&mut node);
            let Some((parent, taken)) = above.pop() else {
                break;
            };
            let operand = std::mem::replace(&mut node, parent);
            if let Some(slot) = node.operand_mut(taken) {
                *slot = operand;
            }
            position = taken + 1;
        }
        *self = node;
    }

    /// Rewrites areas spanning every row (or column) of the Excel 2007+
    /// grid as whole-column (or whole-row) references.
    #[must_use]
    pub fn whole_lines(mut self) -> Self {
        self.walk_mut(&mut |node| {
            if let Self::Reference(reference) = node
                && let Target::Area(first, last) = reference.target
            {
                if first.row == 0 && last.row == MAX_ROW {
                    reference.target = Target::Columns(first, last);
                } else if first.column == 0 && last.column == MAX_COLUMN {
                    reference.target = Target::Rows(first, last);
                }
            }
        });
        self
    }

    /// The first operand that has operands itself.
    fn nested(&self) -> Option<&Self> {
        match self {
            Self::Call(_, arguments) => arguments.iter().find(|node| node.has_operands()),
            Self::Unary(_, operand) | Self::Percent(operand) | Self::Paren(operand) => {
                Some(&**operand).filter(|node| node.has_operands())
            },
            Self::Binary(_, left, right) => [left, right]
                .into_iter()
                .map(|node| &**node)
                .find(|node| node.has_operands()),
            _ => None,
        }
    }

    /// Drop the nodes on the way down through the first nested operands, each
    /// without the one below it.
    #[cold]
    #[inline(never)]
    fn dismantle(&mut self) {
        let mut node;
        let mut above = self;
        loop {
            let mut position = 0;
            let nested = loop {
                match above.operand_mut(position) {
                    Some(operand) if operand.has_operands() => {
                        break std::mem::replace(operand, Self::Missing);
                    },
                    Some(_) => position += 1,
                    None => return,
                }
            };
            node = nested;
            above = &mut node;
        }
    }

    /// The largest nesting depth of function calls.
    #[must_use]
    pub fn call_depth(&self) -> usize {
        let mut deepest = 0;
        let mut pending = vec![(self, 0)];
        while let Some((node, above)) = pending.pop() {
            match node {
                Self::Call(_, arguments) => {
                    deepest = deepest.max(above + 1);
                    pending.extend(arguments.iter().map(|argument| (argument, above + 1)));
                },
                Self::Unary(_, operand) | Self::Percent(operand) | Self::Paren(operand) => {
                    pending.push((operand, above));
                },
                Self::Binary(_, left, right) => {
                    pending.extend([(&**right, above), (&**left, above)]);
                },
                _ => {},
            }
        }
        deepest
    }

    /// A copy of this node with [`Self::Missing`] for every operand.
    #[inline(never)]
    fn without_operands(&self) -> Self {
        #[inline(never)]
        fn hole() -> Box<Expr> {
            Box::new(Expr::Missing)
        }
        #[inline(never)]
        fn name(source: &NameRef) -> NameRef {
            source.clone()
        }
        match self {
            Self::Number(value) => Self::Number(*value),
            Self::Text(text) => Self::Text(text.clone()),
            Self::Bool(value) => Self::Bool(*value),
            Self::Error(error) => Self::Error(*error),
            Self::Array(rows) => Self::Array(rows.clone()),
            Self::Missing => Self::Missing,
            Self::Reference(reference) => Self::Reference(reference.clone()),
            Self::Name(source) => Self::Name(name(source)),
            Self::Structured(text) => Self::Structured(text.clone()),
            Self::Call(function, arguments) => Self::Call(
                match function {
                    Function::Named(name) => Function::Named(name.clone()),
                    Function::Custom(source) => Function::Custom(name(source)),
                },
                arguments.iter().map(|_| Self::Missing).collect(),
            ),
            Self::Unary(operator, _) => Self::Unary(*operator, hole()),
            Self::Binary(operator, ..) => Self::Binary(*operator, hole(), hole()),
            Self::Percent(_) => Self::Percent(hole()),
            Self::Paren(_) => Self::Paren(hole()),
        }
    }
    /// Fill in the operands of `copy` and queue those with operands.
    fn copy_operands<'a>(&'a self, copy: &'a mut Self, pending: &mut Vec<Copying<'a>>) {
        let mut fill = |from: &'a Self, to: &'a mut Self| {
            *to = from.without_operands();
            if from.has_operands() {
                pending.push((from, to));
            }
        };
        match (self, copy) {
            (Self::Call(_, from), Self::Call(_, to)) => {
                for (from, to) in from.iter().zip(to) {
                    fill(from, to);
                }
            },
            (Self::Unary(_, from), Self::Unary(_, to))
            | (Self::Percent(from), Self::Percent(to))
            | (Self::Paren(from), Self::Paren(to)) => fill(from, to),
            (Self::Binary(_, left, right), Self::Binary(_, to_left, to_right)) => {
                fill(left, to_left);
                fill(right, to_right);
            },
            _ => {},
        }
    }
}

/// An operand to copy and the place for its copy.
type Copying<'a> = (&'a Expr, &'a mut Expr);

impl Clone for Expr {
    fn clone(&self) -> Self {
        let mut copy = self.without_operands();
        let mut pending = Vec::new();
        let mut next = Some((self, &mut copy));
        while let Some(node) = next {
            node.0.copy_operands(node.1, &mut pending);
            next = pending.pop();
        }
        copy
    }
}

/// Operators in a row are dropped in a loop. Recursion remains for a second
/// operand with operands of its own. Each such level takes several more
/// characters or tokens, so the length of a formula keeps it low.
impl Drop for Expr {
    fn drop(&mut self) {
        if !self.has_operands() {
            return;
        }
        // Most formulas are shallow enough to be dropped as they are.
        let mut node = &*self;
        for _ in 0..SHALLOW {
            match node.nested() {
                Some(nested) => node = nested,
                None => return,
            }
        }
        self.dismantle();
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
            // The shortest level that recursion has to follow, as often as
            // it fits in the tokens of an XLS cell.
            let mut expr = Expr::Number(1.0);
            for _ in 0..1000 {
                let first = Expr::Percent(Box::new(Expr::Number(1.0)));
                let group = Expr::Paren(Box::new(expr));
                expr = Expr::Binary(BinaryOp::Sub, Box::new(first), Box::new(group));
            }
            drop(expr);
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
            .stack_size(512 << 10)
            .spawn(run)
            .unwrap()
            .join()
            .unwrap();
    }
}
