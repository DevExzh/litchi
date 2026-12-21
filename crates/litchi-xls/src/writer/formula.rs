//! XLS formula tokenization (RPN parsing)
//!
//! This module implements Excel's formula tokenization system, converting
//! infix formula notation (e.g., "=A1+B1") to Reverse Polish Notation (RPN)
//! tokens that Excel understands (Ptg - Parse Things).
//!
//! Based on Microsoft's "[MS-XLS]" specification and Apache POI's FormulaParser.
//!
//! # Formula Structure
//!
//! Excel formulas are stored as a sequence of Ptg (Parse Thing) tokens:
//! - **Operand tokens**: References (A1, $B$2), constants (42, "text")
//! - **Operator tokens**: +, -, *, /, ^, &, =, <>, etc.
//! - **Function tokens**: SUM, IF, VLOOKUP, etc.
//!
//! # Example
//!
//! ```text
//! Formula: =A1+B1*2
//! Tokens: [Ref(A1), Ref(B1), Int(2), Mul, Add]
//! ```

use super::super::Error;
use super::string_limits::{FORMULA_STRING_UNITS, checked_utf16_len, u8_len};

/// The field [`Error::StringTooLong`] names for an over-long string constant.
const FORMULA_STRING_FIELD: &str = "formula string literal";

const MAX_BIFF8_COLUMN: u16 = 255;

/// A checked BIFF8 cell reference.
///
/// Rows and columns are zero-based. The private `u8` column makes references
/// beyond Excel 97-2003 column IV unrepresentable after construction.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Ref {
    row: u16,
    col: u8,
    row_rel: bool,
    col_rel: bool,
}

impl Ref {
    /// Construct an absolute reference from zero-based BIFF8 coordinates.
    #[must_use]
    pub const fn new(row: u16, col: u8) -> Self {
        Self {
            row,
            col,
            row_rel: false,
            col_rel: false,
        }
    }

    /// Convert a wider zero-based column after checking the BIFF8 limit.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn checked(row: u16, col: u16) -> Result<Self, Error> {
        let col = u8::try_from(col).map_err(|_error| {
            Error::InvalidCellReference(format!(
                "zero-based column {col} exceeds IV ({MAX_BIFF8_COLUMN})"
            ))
        })?;
        Ok(Self::new(row, col))
    }

    /// Parse an A1-style BIFF8 reference.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn parse(value: &str) -> Result<Self, Error> {
        parse_ref(value)
    }

    /// Set whether the row is relative.
    #[must_use]
    pub const fn rel_row(mut self, relative: bool) -> Self {
        self.row_rel = relative;
        self
    }

    /// Set whether the column is relative.
    #[must_use]
    pub const fn rel_col(mut self, relative: bool) -> Self {
        self.col_rel = relative;
        self
    }

    /// Return an absolute form of this reference.
    #[must_use]
    pub const fn abs(mut self) -> Self {
        self.row_rel = false;
        self.col_rel = false;
        self
    }

    /// Zero-based row.
    #[must_use]
    pub const fn row(self) -> u16 {
        self.row
    }

    /// Zero-based column, bounded to 0..=255.
    #[must_use]
    pub const fn col(self) -> u8 {
        self.col
    }

    /// Whether the row is relative to the formula cell.
    #[must_use]
    pub const fn is_row_rel(self) -> bool {
        self.row_rel
    }

    /// Whether the column is relative to the formula cell.
    #[must_use]
    pub const fn is_col_rel(self) -> bool {
        self.col_rel
    }

    fn as_cell_ref(self) -> litchi_sheet::formula::CellRef {
        litchi_sheet::formula::CellRef::new(
            self.row.into(),
            self.col.into(),
            !self.row_rel,
            !self.col_rel,
        )
    }

    const fn col_flags(self) -> u16 {
        self.col as u16
            | if self.col_rel { 0x4000 } else { 0 }
            | if self.row_rel { 0x8000 } else { 0 }
    }
}

impl std::str::FromStr for Ref {
    type Err = Error;

    fn from_str(value: &str) -> Result<Self, Self::Err> {
        Self::parse(value)
    }
}

/// A checked, ordered BIFF8 cell area.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Area {
    first: Ref,
    last: Ref,
}

impl Area {
    /// Construct an ordered area from its upper-left and lower-right cells.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn new(first: Ref, last: Ref) -> Result<Self, Error> {
        if first.row > last.row || first.col > last.col {
            return Err(Error::InvalidCellReference(
                "BIFF8 area endpoints are reversed".to_string(),
            ));
        }
        Ok(Self { first, last })
    }

    /// Upper-left cell.
    #[must_use]
    pub const fn first(self) -> Ref {
        self.first
    }

    /// Lower-right cell.
    #[must_use]
    pub const fn last(self) -> Ref {
        self.last
    }
}

/// Ptg (Parse Thing) token types
#[derive(Debug, Clone, PartialEq)]
pub enum Ptg {
    /// Integer constant
    Int(u16),
    /// Number constant
    Num(f64),
    /// String constant
    Str(String),
    /// Boolean constant
    Bool(bool),
    /// Checked cell reference.
    Ref(Ref),
    /// Checked area reference.
    Area(Area),
    /// 3D area reference (external-sheet index and checked area).
    ///
    /// Used by defined names and other structures that require
    /// `NameParsedFormula`, which MUST use 3D references instead of
    /// plain 2D `PtgArea` in BIFF8.
    Area3d(u16, Area),
    /// Addition operator
    Add,
    /// Subtraction operator
    Sub,
    /// Multiplication operator
    Mul,
    /// Division operator
    Div,
    /// Power operator
    Power,
    /// Concatenation operator
    Concat,
    /// Less than
    Lt,
    /// Less than or equal
    Le,
    /// Equal
    Eq,
    /// Greater than or equal
    Ge,
    /// Greater than
    Gt,
    /// Not equal
    Ne,
    /// Range operator
    Range,
    /// Unary plus operator
    UnaryPlus,
    /// Unary minus operator
    UnaryMinus,
    /// Percent postfix operator
    Percent,
    /// Function call (function index, arg count)
    Func(u16, u8),
    /// Parentheses
    Paren,
    /// Missing argument
    MissArg,
}

/// Operator precedence
fn get_precedence(op: &str) -> u8 {
    match op {
        ":" => 10,
        " " => 9,
        "," => 8,
        "u+" | "u-" => 7,
        "%" => 6,
        "^" => 5,
        "*" | "/" => 4,
        "+" | "-" => 3,
        "&" => 2,
        "=" | "<>" | "<" | "<=" | ">" | ">=" => 1,
        _ => 0,
    }
}

/// Parse a cell reference like "A1" or "$B$2" into a [`Ptg::Ref`] token.
///
/// This is exposed as `pub(crate)` so that other writer components
/// (for example, named range handling) can reuse the same parsing
/// logic and stay consistent with formula tokenization.
pub(crate) fn parse_cell_ref(s: &str) -> Result<Ptg, Error> {
    Ref::parse(s).map(Ptg::Ref)
}

fn parse_ref(value: &str) -> Result<Ref, Error> {
    let value = value.trim();
    let bytes = value.as_bytes();
    let invalid = || Error::InvalidCellReference(value.to_string());
    let mut position = 0;

    let column_relative = if bytes.get(position) == Some(&b'$') {
        position += 1;
        false
    } else {
        true
    };

    let column_start = position;
    let mut column = 0u16;
    while let Some(byte) = bytes.get(position).copied() {
        if !byte.is_ascii_alphabetic() {
            break;
        }
        let digit = u16::from(byte.to_ascii_uppercase() - b'A' + 1);
        column = column
            .checked_mul(26)
            .and_then(|current| current.checked_add(digit))
            .ok_or_else(invalid)?;
        if column > MAX_BIFF8_COLUMN + 1 {
            return Err(invalid());
        }
        position += 1;
    }
    if position == column_start {
        return Err(invalid());
    }

    let row_relative = if bytes.get(position) == Some(&b'$') {
        position += 1;
        false
    } else {
        true
    };

    let row_start = position;
    let mut row = 0u32;
    while let Some(byte) = bytes.get(position).copied() {
        if !byte.is_ascii_digit() {
            return Err(invalid());
        }
        row = row
            .checked_mul(10)
            .and_then(|current| current.checked_add(u32::from(byte - b'0')))
            .ok_or_else(invalid)?;
        if row > 65_536 {
            return Err(invalid());
        }
        position += 1;
    }
    if position == row_start || row == 0 {
        return Err(invalid());
    }

    let column = u8::try_from(column - 1).map_err(|_error| invalid())?;
    Ok(Ref::new(crate::utils::truncate_u32_to_u16(row - 1), column)
        .rel_row(row_relative)
        .rel_col(column_relative))
}

/// The built-in functions the tokenizer recognizes, by upper-case name, with
/// their indices in the Excel function table.
const FUNCTIONS: [(&str, u16); 14] = [
    ("SUM", 4),
    ("IF", 1),
    ("COUNT", 0),
    ("AVERAGE", 5),
    ("MAX", 7),
    ("MIN", 6),
    ("VLOOKUP", 102),
    ("CONCATENATE", 336),
    ("LEFT", 115),
    ("RIGHT", 116),
    ("MID", 31),
    ("LEN", 32),
    ("ROUND", 27),
    ("ABS", 24),
];

/// Formula tokenizer - converts infix formula to RPN tokens
pub struct FormulaTokenizer {
    /// Built-in function names to indices
    functions: &'static [(&'static str, u16)],
    /// Whether every other built-in worksheet function is admitted too
    /// (for conditional-format and validation formulas).
    extended: bool,
}

/// The public Ptg vocabulary excludes union and intersection. On either
/// operator, flush the preceding tokens and emit its BIFF opcode directly.
#[derive(Default)]
struct Rpn {
    pending: Vec<Ptg>,
    bytes: Vec<u8>,
}

impl Rpn {
    fn push(&mut self, token: Ptg) {
        self.pending.push(token);
    }

    fn flush(&mut self) -> Result<(), Error> {
        append_tokens(&mut self.bytes, &self.pending)?;
        self.pending.clear();
        Ok(())
    }

    fn require_reference(&self) -> Result<(), Error> {
        // An empty pending list after a flush ends in a reference operator.
        if matches!(self.pending.last(), Some(Ptg::Ref(_) | Ptg::Range))
            || (self.pending.is_empty() && !self.bytes.is_empty())
        {
            Ok(())
        } else {
            Err(Error::InvalidFormula("Expected a reference operand".into()))
        }
    }
}

impl FormulaTokenizer {
    /// Create a new formula tokenizer
    ///
    /// Its function table is static, so creating one allocates nothing: the
    /// writer creates one per formula.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            functions: &FUNCTIONS,
            extended: false,
        }
    }

    /// A tokenizer that also admits every built-in worksheet function of the
    /// BIFF8 function table except the ones that call code or other
    /// applications (`CALL`, `REGISTER.ID`, `EXEC`). Its token streams are
    /// encoded with [`encode_ptg_tokens_by_arity`].
    pub(crate) const fn extended() -> Self {
        Self {
            functions: &FUNCTIONS,
            extended: true,
        }
    }

    /// The Excel function-table index of the upper-case function `name`:
    /// the tokenizer's own table first, then, for an extended tokenizer,
    /// every other admitted built-in function.
    fn function_index(&self, name: &str) -> Option<u16> {
        self.functions
            .iter()
            .find(|(function, _)| *function == name)
            .map(|(_, index)| *index)
            .or_else(|| {
                if !self.extended || matches!(name, "CALL" | "REGISTER.ID" | "EXEC") {
                    return None;
                }
                crate::formula::built_in_function(name).map(|(index, _, _)| index)
            })
    }

    /// Tokenize a formula string to RPN tokens
    ///
    /// # Arguments
    ///
    /// * `formula` - Formula string (without leading '=')
    ///
    /// # Returns
    ///
    /// Vector of Ptg tokens in RPN order
    /// # Errors
    ///
    /// Returns an error for invalid syntax or operators outside [`Ptg`].
    /// Cell writers also support intersection and parenthesized union.
    pub fn tokenize(&self, formula: &str) -> Result<Vec<Ptg>, Error> {
        let output = self.parse(formula)?;
        if !output.bytes.is_empty() {
            return Err(Error::InvalidFormula(
                "Intersection and union require a cell formula".into(),
            ));
        }
        Ok(output.pending)
    }

    pub(crate) fn compile_cell(&self, formula: &str) -> Result<Vec<u8>, Error> {
        let mut output = self.parse(formula)?;
        if output.pending.is_empty() && !output.bytes.is_empty() {
            // PtgMemFunc supplies the value class for a reference at the
            // root of a cell formula ([MS-XLS] 2.5.198.3 and 2.5.198.72).
            let length = u16::try_from(output.bytes.len())
                .map_err(|_| Error::InvalidFormula("Reference expression exceeds u16".into()))?;
            let [lo, hi] = length.to_le_bytes();
            output.bytes.splice(..0, [0x49, lo, hi]);
        }
        output.flush()?;
        Ok(output.bytes)
    }

    fn parse(&self, formula: &str) -> Result<Rpn, Error> {
        let formula = formula.trim();
        let mut output = Rpn::default();
        if formula.is_empty() {
            return Ok(output);
        }

        let mut operators = Vec::new();
        let mut i = 0;
        let mut expect_operand = true;
        let chars: Vec<char> = formula.chars().collect();

        while i < chars.len() {
            let c = chars[i];

            if c.is_whitespace() {
                let start = i;
                while i < chars.len() && chars[i].is_whitespace() {
                    i += 1;
                }
                // Only a space between operands is an intersection. Spaces
                // around operators and argument separators are insignificant.
                if !expect_operand
                    && chars[start..i].contains(&' ')
                    && chars
                        .get(i)
                        .is_some_and(|c| c.is_ascii_alphabetic() || matches!(c, '$' | '('))
                {
                    self.handle_operator(&mut output, &mut operators, " ")?;
                    expect_operand = true;
                }
                continue;
            }
            if !expect_operand && (c.is_ascii_alphanumeric() || matches!(c, '.' | '"' | '$' | '('))
            {
                return Err(Error::InvalidFormula(
                    "Missing operator between operands".into(),
                ));
            }

            // Number literal
            if c.is_ascii_digit() || c == '.' {
                let start = i;
                while i < chars.len() && (chars[i].is_ascii_digit() || chars[i] == '.') {
                    i += 1;
                }
                let num_str: String = chars[start..i].iter().collect();
                if num_str.contains('.') {
                    let num = num_str.parse::<f64>().map_err(|_error| {
                        Error::InvalidData(format!("Invalid number: {num_str}"))
                    })?;
                    output.push(Ptg::Num(num));
                } else {
                    let num = num_str.parse::<u16>().map_err(|_error| {
                        Error::InvalidData(format!("Invalid integer: {num_str}"))
                    })?;
                    output.push(Ptg::Int(num));
                }
                expect_operand = false;
                continue;
            }

            // String literal
            if c == '"' {
                i += 1;
                let mut value = String::new();
                let mut closed = false;
                while i < chars.len() {
                    if chars[i] == '"' {
                        if i + 1 < chars.len() && chars[i + 1] == '"' {
                            value.push('"');
                            i += 2;
                            continue;
                        }
                        i += 1;
                        closed = true;
                        break;
                    }
                    value.push(chars[i]);
                    i += 1;
                }
                if !closed {
                    return Err(Error::InvalidFormula(
                        "Unterminated string literal".to_string(),
                    ));
                }
                checked_utf16_len(&value, FORMULA_STRING_UNITS, FORMULA_STRING_FIELD)?;
                output.push(Ptg::Str(value));
                expect_operand = false;
                continue;
            }

            // Cell reference or function
            if c.is_ascii_alphabetic() || c == '$' {
                let start = i;
                while i < chars.len() && (chars[i].is_ascii_alphanumeric() || chars[i] == '$') {
                    i += 1;
                }
                let token: String = chars[start..i].iter().collect();

                // Check if it's a function call
                if i < chars.len() && chars[i] == '(' {
                    let func_name = token.to_uppercase();
                    let func_idx = self.function_index(&func_name).ok_or_else(|| {
                        Error::InvalidData(format!("Unknown function: {func_name}"))
                    })?;
                    let mut next = i + 1;
                    while next < chars.len() && chars[next].is_whitespace() {
                        next += 1;
                    }
                    let argc = u8::from(next >= chars.len() || chars[next] != ')');
                    operators.push(("FUNC", func_idx, argc));
                    operators.push(("(", 0, 0));
                    i += 1; // Skip '('
                    expect_operand = true;
                } else {
                    if token.eq_ignore_ascii_case("TRUE") {
                        output.push(Ptg::Bool(true));
                        expect_operand = false;
                        continue;
                    }
                    if token.eq_ignore_ascii_case("FALSE") {
                        output.push(Ptg::Bool(false));
                        expect_operand = false;
                        continue;
                    }
                    output.push(parse_cell_ref(&token)?);
                    expect_operand = false;
                }
                continue;
            }

            // Operators
            if i + 1 < chars.len() {
                let two_char: String = chars[i..i + 2].iter().collect();
                if two_char == "<>" || two_char == "<=" || two_char == ">=" {
                    if expect_operand {
                        return Err(Error::InvalidFormula(format!(
                            "Operator {two_char} is missing its left operand"
                        )));
                    }
                    self.handle_operator(&mut output, &mut operators, &two_char)?;
                    expect_operand = true;
                    i += 2;
                    continue;
                }
            }

            let op_str = c.to_string();

            match op_str.as_str() {
                "(" => {
                    operators.push(("(", 0, 0));
                    expect_operand = true;
                },
                ")" => {
                    while let Some(&(op, _, _)) = operators.last() {
                        if op == "(" {
                            break;
                        }
                        if expect_operand {
                            return Err(Error::InvalidFormula("Missing operand before ')'".into()));
                        }
                        operators.pop();
                        self.push_operator(&mut output, op)?;
                    }
                    if operators.pop().is_none() {
                        return Err(Error::InvalidFormula("Mismatched parentheses".into()));
                    }
                    if let Some(&("FUNC", func_idx, argc)) = operators.last() {
                        operators.pop();
                        if expect_operand && argc != 0 {
                            output.push(Ptg::MissArg);
                        }
                        output.push(Ptg::Func(func_idx, argc));
                    } else if expect_operand {
                        return Err(Error::InvalidFormula("Empty parentheses".into()));
                    }
                    expect_operand = false;
                },
                "+" | "-" | "*" | "/" | "^" | "&" | "=" | "<" | ">" | ":" => {
                    if expect_operand && (op_str == "+" || op_str == "-") {
                        // A prefix has no left operand and cannot finish a pending operator.
                        operators.push((if c == '+' { "u+" } else { "u-" }, 0, 0));
                    } else if expect_operand {
                        return Err(Error::InvalidFormula(format!(
                            "Operator {op_str} is missing its left operand"
                        )));
                    } else {
                        self.handle_operator(&mut output, &mut operators, &op_str)?;
                        expect_operand = true;
                    }
                },
                "%" => {
                    if expect_operand {
                        return Err(Error::InvalidFormula(
                            "Percent operator is missing its operand".to_string(),
                        ));
                    }
                    self.handle_operator(&mut output, &mut operators, "%")?;
                },
                "," => {
                    let open = operators
                        .iter()
                        .rposition(|(op, _, _)| *op == "(")
                        .ok_or_else(|| Error::InvalidFormula("Comma outside parentheses".into()))?;
                    // A comma separates arguments only in the parentheses
                    // belonging to the call. SUM((A1,B1)) has one argument.
                    if open == 0 || operators[open - 1].0 != "FUNC" {
                        if expect_operand {
                            return Err(Error::InvalidFormula("Missing union operand".into()));
                        }
                        self.handle_operator(&mut output, &mut operators, ",")?;
                        expect_operand = true;
                        i += 1;
                        continue;
                    }
                    if expect_operand {
                        if operators.len() != open + 1 {
                            return Err(Error::InvalidFormula("Missing operand before ','".into()));
                        }
                        output.push(Ptg::MissArg);
                    }
                    for (op, _, _) in operators.drain(open + 1..).rev() {
                        self.push_operator(&mut output, op)?;
                    }
                    let argc = &mut operators[open - 1].2;
                    *argc = argc.checked_add(1).ok_or_else(|| {
                        Error::InvalidData("Too many function arguments".to_string())
                    })?;
                    expect_operand = true;
                },
                _ => {
                    return Err(Error::InvalidData(format!("Unknown operator: {op_str}")));
                },
            }

            // CRITICAL: Increment index after processing operator to avoid infinite loop
            i += 1;
        }

        if expect_operand {
            return Err(Error::InvalidFormula(
                "Formula ends with an operator".to_string(),
            ));
        }

        // Pop remaining operators
        while let Some((op, func_idx, argc)) = operators.pop() {
            if op == "(" {
                return Err(Error::InvalidData("Mismatched parentheses".to_string()));
            }
            if op == "FUNC" {
                output.push(Ptg::Func(func_idx, argc));
            } else {
                self.push_operator(&mut output, op)?;
            }
        }

        Ok(output)
    }

    fn push_operator(&self, output: &mut Rpn, op: &str) -> Result<(), Error> {
        if matches!(op, " " | ",") || (op == ":" && !self.extended) {
            output.require_reference()?;
        }
        let ptg = match op {
            "+" => Ptg::Add,
            "-" => Ptg::Sub,
            "*" => Ptg::Mul,
            "/" => Ptg::Div,
            "^" => Ptg::Power,
            "&" => Ptg::Concat,
            "=" => Ptg::Eq,
            "<>" => Ptg::Ne,
            "<" => Ptg::Lt,
            "<=" => Ptg::Le,
            ">" => Ptg::Gt,
            ">=" => Ptg::Ge,
            " " | "," => {
                output.flush()?;
                // PtgIsect and PtgUnion ([MS-XLS] 2.5.198.25).
                output.bytes.push(if op == " " { 0x0f } else { 0x10 });
                return Ok(());
            },
            ":" => Ptg::Range,
            "u+" => Ptg::UnaryPlus,
            "u-" => Ptg::UnaryMinus,
            _ => return Err(Error::InvalidData(format!("Unknown operator: {op}"))),
        };
        output.push(ptg);
        Ok(())
    }

    fn handle_operator(
        &self,
        output: &mut Rpn,
        operators: &mut Vec<(&'static str, u16, u8)>,
        op: &str,
    ) -> Result<(), Error> {
        // Convert string to static str for storage
        let op_static: &'static str = match op {
            "+" => "+",
            "-" => "-",
            "*" => "*",
            "/" => "/",
            "^" => "^",
            "&" => "&",
            "=" => "=",
            "<>" => "<>",
            "<" => "<",
            "<=" => "<=",
            ">" => ">",
            ">=" => ">=",
            ":" => ":",
            " " => " ",
            "," => ",",
            "%" => "%",
            _ => return Err(Error::InvalidData(format!("Unknown operator: {op}"))),
        };

        // All binary operators, including exponentiation, associate left.
        let prec = get_precedence(op);
        while let Some(&(top, _, _)) = operators.last()
            && get_precedence(top) >= prec
        {
            operators.pop();
            self.push_operator(output, top)?;
        }
        if matches!(op, " " | ",") || (op == ":" && !self.extended) {
            output.require_reference()?;
        }
        if op == "%" {
            output.push(Ptg::Percent);
        } else {
            operators.push((op_static, 0, 0));
        }
        Ok(())
    }
}

impl Default for FormulaTokenizer {
    fn default() -> Self {
        Self::new()
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ArrayOperandClass {
    Reference,
    Value,
    Array,
}

/// Compile the deliberately conservative, non-executing BIFF8 formula subset
/// accepted for newly authored Array records.
pub(crate) fn compile_array_formula(
    formula: &str,
    limits: crate::formula_metadata::array::Limits,
) -> Result<Vec<u8>, Error> {
    if formula.len() > limits.max_formula_bytes() {
        return Err(Error::InvalidFormula(format!(
            "array formula exceeds the {}-byte input limit",
            limits.max_formula_bytes()
        )));
    }
    let formula = formula.trim();
    let expression = formula.strip_prefix('=').unwrap_or(formula).trim();
    if expression.is_empty() {
        return Err(Error::InvalidFormula(
            "array formula cannot be empty".to_string(),
        ));
    }
    let mut scalars = 0usize;
    let mut nesting = 0usize;
    let mut in_string = false;
    let mut string_units = 0usize;
    let mut chars = expression.chars().peekable();
    while let Some(ch) = chars.next() {
        scalars = scalars.checked_add(1).ok_or_else(|| {
            Error::InvalidFormula("array formula scalar count overflows".to_string())
        })?;
        if scalars > limits.max_formula_scalars() {
            return Err(Error::InvalidFormula(format!(
                "array formula exceeds the {}-scalar input limit",
                limits.max_formula_scalars()
            )));
        }
        if in_string {
            if ch == '"' {
                if chars.peek() == Some(&'"') {
                    chars.next();
                    scalars = scalars.checked_add(1).ok_or_else(|| {
                        Error::InvalidFormula("array formula scalar count overflows".to_string())
                    })?;
                    if scalars > limits.max_formula_scalars() {
                        return Err(Error::InvalidFormula(format!(
                            "array formula exceeds the {}-scalar input limit",
                            limits.max_formula_scalars()
                        )));
                    }
                    string_units = string_units.checked_add(1).ok_or_else(|| {
                        Error::InvalidFormula("array string length overflows".to_string())
                    })?;
                } else {
                    in_string = false;
                    string_units = 0;
                }
            } else {
                string_units = string_units.checked_add(ch.len_utf16()).ok_or_else(|| {
                    Error::InvalidFormula("array string length overflows".to_string())
                })?;
            }
            if string_units > limits.max_string_utf16_units() {
                return Err(Error::InvalidFormula(format!(
                    "array string literal exceeds the {}-UTF-16-unit limit",
                    limits.max_string_utf16_units()
                )));
            }
            continue;
        }
        match ch {
            '"' => in_string = true,
            '(' => {
                nesting = nesting.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormula("array formula nesting overflows".to_string())
                })?;
                if nesting > limits.max_nesting_depth() {
                    return Err(Error::InvalidFormula(format!(
                        "array formula exceeds the operator-depth limit of {}",
                        limits.max_nesting_depth()
                    )));
                }
            },
            ')' => {
                nesting = nesting.checked_sub(1).ok_or_else(|| {
                    Error::InvalidFormula(
                        "array formula has an unmatched closing parenthesis".to_string(),
                    )
                })?;
            },
            '[' | ']' | '!' | '{' | '}' | ';' | '\'' | '\0' => {
                return Err(Error::UnsupportedFeature(
                    "external, structured, and code-bearing references are forbidden in authored array formulas"
                        .to_string(),
                ));
            },
            _ => {},
        }
    }

    let tokens = FormulaTokenizer::new().tokenize(expression)?;
    if tokens.is_empty() {
        return Err(Error::InvalidFormula(
            "array formula cannot be empty".to_string(),
        ));
    }
    if tokens.len() > limits.max_tokens() {
        return Err(Error::InvalidFormula(format!(
            "array formula emits {} tokens, exceeding the limit of {}",
            tokens.len(),
            limits.max_tokens()
        )));
    }
    if tokens.iter().any(|token| {
        matches!(token, Ptg::Num(value) if !value.is_finite() || value.is_subnormal() || (*value == 0.0 && value.is_sign_negative()))
            || matches!(token, Ptg::Area3d(..))
    }) {
        return Err(Error::UnsupportedFeature(
            "non-finite, subnormal, negative-zero numbers and external or 3-D references are forbidden in authored array formulas"
                .to_string(),
        ));
    }

    // Normalize the tokenizer's `Ref Ref Range` form to the canonical area
    // token so operand classes can be assigned without exposing raw tokens.
    let mut normalized = Vec::new();
    normalized
        .try_reserve_exact(tokens.len())
        .map_err(|_error| Error::Allocation("normalizing array-formula tokens"))?;
    for token in tokens {
        if matches!(token, Ptg::Range) {
            let Some(Ptg::Ref(last)) = normalized.pop() else {
                return Err(Error::InvalidFormula(
                    "array formula contains a non-rectangular range expression".to_string(),
                ));
            };
            let Some(Ptg::Ref(first)) = normalized.pop() else {
                return Err(Error::InvalidFormula(
                    "array formula contains a non-rectangular range expression".to_string(),
                ));
            };
            normalized.push(Ptg::Area(Area::new(first, last)?));
        } else {
            normalized.push(token);
        }
    }

    let classes = array_operand_classes(
        &normalized,
        limits.max_operator_depth(),
        limits.max_operands(),
    )?;
    try_encode_array_tokens(&normalized, &classes, limits.max_token_bytes())
}

fn array_operand_classes(
    tokens: &[Ptg],
    max_depth: usize,
    max_operands: usize,
) -> Result<Vec<Option<ArrayOperandClass>>, Error> {
    let mut classes = Vec::new();
    classes
        .try_reserve_exact(tokens.len())
        .map_err(|_error| Error::Allocation("classifying array-formula operands"))?;
    classes.resize(tokens.len(), None);
    let mut stack: Vec<Option<usize>> = Vec::new();
    stack
        .try_reserve_exact(tokens.len())
        .map_err(|_error| Error::Allocation("classifying array-formula expression depth"))?;
    let mut operand_count = 0usize;

    for (index, token) in tokens.iter().enumerate() {
        match token {
            Ptg::Int(_)
            | Ptg::Num(_)
            | Ptg::Str(_)
            | Ptg::Bool(_)
            | Ptg::Ref(_)
            | Ptg::Area(_)
            | Ptg::MissArg => {
                operand_count = operand_count.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormula("array-formula operand count overflows".to_string())
                })?;
                if operand_count > max_operands {
                    return Err(Error::InvalidFormula(format!(
                        "array formula exceeds the operand limit of {max_operands}"
                    )));
                }
                stack.push(Some(index));
            },
            Ptg::UnaryPlus | Ptg::UnaryMinus | Ptg::Percent | Ptg::Paren => {
                let operand = stack.pop().ok_or_else(|| {
                    Error::InvalidFormula("array formula is missing an operand".to_string())
                })?;
                assign_array_class(tokens, &mut classes, operand, false);
                stack.push(None);
            },
            Ptg::Add
            | Ptg::Sub
            | Ptg::Mul
            | Ptg::Div
            | Ptg::Power
            | Ptg::Concat
            | Ptg::Lt
            | Ptg::Le
            | Ptg::Eq
            | Ptg::Ge
            | Ptg::Gt
            | Ptg::Ne => {
                let right = stack.pop().ok_or_else(|| {
                    Error::InvalidFormula("array formula is missing its right operand".to_string())
                })?;
                let left = stack.pop().ok_or_else(|| {
                    Error::InvalidFormula("array formula is missing its left operand".to_string())
                })?;
                assign_array_class(tokens, &mut classes, left, false);
                assign_array_class(tokens, &mut classes, right, false);
                stack.push(None);
            },
            Ptg::Func(function, arguments) => {
                operand_count = operand_count.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormula("array-formula operand count overflows".to_string())
                })?;
                if operand_count > max_operands {
                    return Err(Error::InvalidFormula(format!(
                        "array formula exceeds the operand limit of {max_operands}"
                    )));
                }
                let argument_count = usize::from(*arguments);
                if let Some(expected) = crate::formula::fixed_function_arity(*function)
                    && argument_count != expected
                {
                    return Err(Error::InvalidFormula(format!(
                        "array function {function} requires {expected} arguments"
                    )));
                }
                if argument_count > stack.len() {
                    return Err(Error::InvalidFormula(
                        "array function is missing an argument".to_string(),
                    ));
                }
                for argument in (0..argument_count).rev() {
                    let operand = stack.pop().ok_or_else(|| {
                        Error::InvalidFormula("array function is missing an argument".to_string())
                    })?;
                    let reference = matches!(*function, 0 | 4 | 5 | 6 | 7)
                        || (*function == 102 && argument == 1);
                    assign_array_class(tokens, &mut classes, operand, reference);
                }
                stack.push(None);
            },
            Ptg::Range | Ptg::Area3d(..) => {
                return Err(Error::UnsupportedFeature(
                    "unsupported reference token in authored array formula".to_string(),
                ));
            },
        }
        if stack.len() > max_depth {
            return Err(Error::InvalidFormula(format!(
                "array formula exceeds the operator-depth limit of {max_depth}"
            )));
        }
    }
    if stack.len() != 1 {
        return Err(Error::InvalidFormula(
            "array formula does not reduce to one expression".to_string(),
        ));
    }
    assign_array_class(tokens, &mut classes, stack.pop().flatten(), false);
    Ok(classes)
}

fn assign_array_class(
    tokens: &[Ptg],
    classes: &mut [Option<ArrayOperandClass>],
    operand: Option<usize>,
    reference: bool,
) {
    let Some(index) = operand else { return };
    classes[index] = match tokens[index] {
        Ptg::Ref(_) => Some(if reference {
            ArrayOperandClass::Reference
        } else {
            ArrayOperandClass::Value
        }),
        Ptg::Area(_) => Some(if reference {
            ArrayOperandClass::Reference
        } else {
            ArrayOperandClass::Array
        }),
        _ => classes[index],
    };
}

fn try_encode_array_tokens(
    tokens: &[Ptg],
    classes: &[Option<ArrayOperandClass>],
    byte_limit: usize,
) -> Result<Vec<u8>, Error> {
    let mut length = 0usize;
    for token in tokens {
        let token_length = match token {
            Ptg::Int(_) => 3,
            Ptg::Num(value) => {
                if !value.is_finite()
                    || value.is_subnormal()
                    || (*value == 0.0 && value.is_sign_negative())
                {
                    return Err(Error::UnsupportedFeature(
                        "invalid BIFF8 Xnum value in authored array formula".to_string(),
                    ));
                }
                9
            },
            Ptg::Str(value) => {
                let units = checked_utf16_len(value, FORMULA_STRING_UNITS, FORMULA_STRING_FIELD)?;
                let width = if value.encode_utf16().all(|unit| unit <= 0xff) {
                    1
                } else {
                    2
                };
                3usize
                    .checked_add(units.checked_mul(width).ok_or_else(|| {
                        Error::InvalidFormula("array string token length overflows".to_string())
                    })?)
                    .ok_or_else(|| {
                        Error::InvalidFormula("array string token length overflows".to_string())
                    })?
            },
            Ptg::Bool(_) => 2,
            Ptg::Ref(_) => 5,
            Ptg::Area(_) => 9,
            Ptg::Add
            | Ptg::Sub
            | Ptg::Mul
            | Ptg::Div
            | Ptg::Power
            | Ptg::Concat
            | Ptg::Lt
            | Ptg::Le
            | Ptg::Eq
            | Ptg::Ge
            | Ptg::Gt
            | Ptg::Ne
            | Ptg::Range
            | Ptg::UnaryPlus
            | Ptg::UnaryMinus
            | Ptg::Percent
            | Ptg::Paren
            | Ptg::MissArg => 1,
            Ptg::Func(_, _) => 4,
            Ptg::Area3d(..) => 11,
        };
        length = length.checked_add(token_length).ok_or_else(|| {
            Error::InvalidFormula("array token stream length overflows".to_string())
        })?;
        if length > byte_limit {
            return Err(Error::InvalidFormula(format!(
                "array token stream exceeds the {byte_limit}-byte limit"
            )));
        }
    }

    let mut bytes = Vec::new();
    bytes
        .try_reserve_exact(length)
        .map_err(|_error| Error::Allocation("encoding array-formula tokens"))?;
    for (index, token) in tokens.iter().enumerate() {
        match token {
            Ptg::Int(value) => {
                bytes.push(0x1e);
                bytes.extend_from_slice(&value.to_le_bytes());
            },
            Ptg::Num(value) => {
                bytes.push(0x1f);
                bytes.extend_from_slice(&value.to_le_bytes());
            },
            Ptg::Str(value) => {
                let units = value.encode_utf16().count();
                let compressed = value.encode_utf16().all(|unit| unit <= 0xff);
                bytes.push(0x17);
                bytes.push(u8_len(units, FORMULA_STRING_FIELD)?);
                if compressed {
                    bytes.push(0);
                    bytes.extend(value.encode_utf16().map(crate::utils::truncate_u16_to_u8));
                } else {
                    bytes.push(1);
                    for unit in value.encode_utf16() {
                        bytes.extend_from_slice(&unit.to_le_bytes());
                    }
                }
            },
            Ptg::Bool(value) => bytes.extend_from_slice(&[0x1d, u8::from(*value)]),
            Ptg::Ref(reference) => {
                bytes.push(match classes[index].unwrap_or(ArrayOperandClass::Value) {
                    ArrayOperandClass::Reference => 0x24,
                    ArrayOperandClass::Value => 0x44,
                    ArrayOperandClass::Array => 0x64,
                });
                bytes.extend_from_slice(&reference.row().to_le_bytes());
                bytes.extend_from_slice(&reference.col_flags().to_le_bytes());
            },
            Ptg::Area(area) => {
                bytes.push(match classes[index].unwrap_or(ArrayOperandClass::Array) {
                    ArrayOperandClass::Reference => 0x25,
                    ArrayOperandClass::Value => 0x45,
                    ArrayOperandClass::Array => 0x65,
                });
                let first = area.first();
                let last = area.last();
                bytes.extend_from_slice(&first.row().to_le_bytes());
                bytes.extend_from_slice(&last.row().to_le_bytes());
                bytes.extend_from_slice(&first.col_flags().to_le_bytes());
                bytes.extend_from_slice(&last.col_flags().to_le_bytes());
            },
            Ptg::Add => bytes.push(0x03),
            Ptg::Sub => bytes.push(0x04),
            Ptg::Mul => bytes.push(0x05),
            Ptg::Div => bytes.push(0x06),
            Ptg::Power => bytes.push(0x07),
            Ptg::Concat => bytes.push(0x08),
            Ptg::Lt => bytes.push(0x09),
            Ptg::Le => bytes.push(0x0a),
            Ptg::Eq => bytes.push(0x0b),
            Ptg::Ge => bytes.push(0x0c),
            Ptg::Gt => bytes.push(0x0d),
            Ptg::Ne => bytes.push(0x0e),
            Ptg::UnaryPlus => bytes.push(0x12),
            Ptg::UnaryMinus => bytes.push(0x13),
            Ptg::Percent => bytes.push(0x14),
            Ptg::Paren => bytes.push(0x15),
            Ptg::MissArg => bytes.push(0x16),
            Ptg::Func(function, arguments) => {
                bytes.extend_from_slice(&[0x42, *arguments]);
                bytes.extend_from_slice(&function.to_le_bytes());
            },
            Ptg::Range | Ptg::Area3d(..) => {
                return Err(Error::UnsupportedFeature(
                    "unsupported token in authored array formula".to_string(),
                ));
            },
        }
    }
    Ok(bytes)
}

/// Encode an extended tokenizer's tokens: a function outside the
/// tokenizer's own table is a `PtgFunc` when its arity is fixed and a
/// `PtgFuncVar` otherwise, with an argument count the function takes; every
/// other token as [`encode_ptg_tokens`] encodes it.
pub(crate) fn encode_ptg_tokens_by_arity(
    tokens: &[Ptg],
    origin: Option<(u32, u32)>,
) -> Result<Vec<u8>, Error> {
    let mut bytes = Vec::new();
    for token in tokens {
        match token {
            Ptg::Ref(cell) => {
                crate::formula_expr::push_reference(
                    &mut bytes,
                    cell.as_cell_ref(),
                    None,
                    0x20,
                    None,
                    origin,
                );
            },
            Ptg::Area(area) => {
                crate::formula_expr::push_reference(
                    &mut bytes,
                    area.first().as_cell_ref(),
                    Some(area.last().as_cell_ref()),
                    0x20,
                    None,
                    origin,
                );
            },
            Ptg::Func(index, arguments) if !FUNCTIONS.iter().any(|(_, held)| held == index) => {
                let (min, max) = crate::formula::function_arity_range(*index).ok_or_else(|| {
                    Error::InvalidFormula(format!("function {index} is not a built-in function"))
                })?;
                if *arguments < min || *arguments > max {
                    return Err(Error::InvalidFormula(format!(
                        "function {index} takes {min} to {max} arguments"
                    )));
                }
                if min == max {
                    bytes.push(0x41); // PtgFunc, value operand class
                } else {
                    bytes.push(0x42); // PtgFuncVar, value operand class
                    bytes.push(*arguments);
                }
                bytes.extend_from_slice(&index.to_le_bytes());
            },
            token => bytes.extend(encode_ptg_tokens(std::slice::from_ref(token))?),
        }
    }
    Ok(bytes)
}

/// Encode Ptg tokens to binary format for BIFF8
///
/// # Errors
///
/// Returns [`Error::StringTooLong`] for a [`Ptg::Str`] longer than the 255
/// UTF-16 code units a `PtgStr` can hold; a string is never truncated.
pub fn encode_ptg_tokens(tokens: &[Ptg]) -> Result<Vec<u8>, Error> {
    let mut bytes = Vec::new();
    append_tokens(&mut bytes, tokens)?;
    Ok(bytes)
}

fn append_tokens(bytes: &mut Vec<u8>, tokens: &[Ptg]) -> Result<(), Error> {
    for token in tokens {
        match token {
            Ptg::Int(val) => {
                bytes.push(0x1E); // PtgInt
                bytes.extend_from_slice(&val.to_le_bytes());
            },
            Ptg::Num(val) => {
                bytes.push(0x1F); // PtgNum
                bytes.extend_from_slice(&val.to_le_bytes());
            },
            Ptg::Str(s) => {
                let units = checked_utf16_len(s, FORMULA_STRING_UNITS, FORMULA_STRING_FIELD)?;
                let cch = u8_len(units, FORMULA_STRING_FIELD)?;
                let utf16: Vec<u16> = s.encode_utf16().collect();
                bytes.push(0x17); // PtgStr
                bytes.push(cch);
                if utf16.iter().all(|unit| *unit <= 0xff) {
                    bytes.push(0); // Compressed Unicode
                    bytes.extend(
                        utf16
                            .iter()
                            .map(|unit| crate::utils::truncate_u16_to_u8(*unit)),
                    );
                } else {
                    bytes.push(1); // UTF-16LE
                    for unit in utf16 {
                        bytes.extend_from_slice(&unit.to_le_bytes());
                    }
                }
            },
            Ptg::Bool(value) => {
                bytes.extend_from_slice(&[0x1d, u8::from(*value)]);
            },
            Ptg::Ref(reference) => {
                bytes.push(0x24); // PtgRef
                bytes.extend_from_slice(&reference.row().to_le_bytes());
                bytes.extend_from_slice(&reference.col_flags().to_le_bytes());
            },
            Ptg::Area(area) => {
                // BIFF8 PtgArea (2D area reference)
                let first = area.first();
                let last = area.last();
                bytes.push(0x25); // PtgArea
                bytes.extend_from_slice(&first.row().to_le_bytes());
                bytes.extend_from_slice(&last.row().to_le_bytes());
                bytes.extend_from_slice(&first.col_flags().to_le_bytes());
                bytes.extend_from_slice(&last.col_flags().to_le_bytes());
            },
            Ptg::Area3d(ixti, area) => {
                // BIFF8 PtgArea3d (3D area reference)
                //
                // Layout: opcode (1 byte) + ixti (2 bytes) + r1 (2) +
                // r2 (2) + c1 (2) + c2 (2).
                let first = area.first();
                let last = area.last();
                bytes.push(0x3B); // PtgArea3d
                bytes.extend_from_slice(&ixti.to_le_bytes());
                bytes.extend_from_slice(&first.row().to_le_bytes());
                bytes.extend_from_slice(&last.row().to_le_bytes());
                bytes.extend_from_slice(&first.col_flags().to_le_bytes());
                bytes.extend_from_slice(&last.col_flags().to_le_bytes());
            },
            Ptg::Add => bytes.push(0x03),
            Ptg::Sub => bytes.push(0x04),
            Ptg::Mul => bytes.push(0x05),
            Ptg::Div => bytes.push(0x06),
            Ptg::Power => bytes.push(0x07),
            Ptg::Concat => bytes.push(0x08),
            Ptg::Lt => bytes.push(0x09),
            Ptg::Le => bytes.push(0x0A),
            Ptg::Eq => bytes.push(0x0B),
            Ptg::Ge => bytes.push(0x0C),
            Ptg::Gt => bytes.push(0x0D),
            Ptg::Ne => bytes.push(0x0E),
            Ptg::Range => bytes.push(0x11),
            Ptg::UnaryPlus => bytes.push(0x12),
            Ptg::UnaryMinus => bytes.push(0x13),
            Ptg::Percent => bytes.push(0x14),
            Ptg::Func(func_idx, argc) => {
                bytes.push(0x42); // PtgFuncVar, value operand class
                bytes.push(*argc);
                bytes.extend_from_slice(&func_idx.to_le_bytes());
            },
            Ptg::Paren => bytes.push(0x15),
            Ptg::MissArg => bytes.push(0x16),
        }
    }

    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn assert_round_trip(input: &str, encoded: &[u8]) {
        let rendered = crate::formula::render_formula(encoded, None)
            .unwrap_or_else(|| panic!("cannot decompile {input}"));
        let reparsed = FormulaTokenizer::new()
            .compile_cell(&rendered[1..])
            .unwrap();
        assert_eq!(reparsed, encoded, "{input} -> {rendered}");
    }

    #[test]
    fn excel_operator_order_round_trips() {
        let tokenizer = FormulaTokenizer::new();
        for (formula, grouped) in [
            ("2^3^2", "(2^3)^2"),
            ("-2^2", "(-2)^2"),
            ("2^-3^2", "(2^(-3))^2"),
            ("-2%^2", "((-2)%)^2"),
            ("2^3%*4", "(2^(3%))*4"),
            ("8/4*2", "(8/4)*2"),
            ("3-2+1", "(3-2)+1"),
            ("A1&B1+2&C1", "(A1&(B1+2))&C1"),
            ("A1<=B1<>C1&D1", "(A1<=B1)<>(C1&D1)"),
            ("1=2<3>4>=5", "(((1=2)<3)>4)>=5"),
            ("SUM(A1:B2 B1:C3)", "SUM((A1:B2) (B1:C3))"),
            ("SUM((A1,B1 C1:D2),E1)", "SUM((A1,(B1 (C1:D2))),E1)"),
        ] {
            let tokens = tokenizer.compile_cell(formula).unwrap();
            assert_eq!(
                tokens,
                tokenizer.compile_cell(grouped).unwrap(),
                "{formula}"
            );
            assert_round_trip(formula, &tokens);
        }
        for (expr, opcode) in [("SUM(A1 B1)", 0x0f), ("SUM((A1,B1))", 0x10)] {
            assert!(matches!(
                tokenizer.tokenize(expr),
                Err(Error::InvalidFormula(_))
            ));
            let bytes = tokenizer.compile_cell(expr).unwrap();
            assert_eq!(&bytes[10..], &[opcode, 0x42, 1, 4, 0]);
        }
        for invalid in [
            "1 2",
            "SUM(A1 B1:)",
            "SUM((A1,))",
            "SUM((A1,-B1))",
            "SUM((1,A1))",
        ] {
            assert!(
                matches!(
                    tokenizer.compile_cell(invalid),
                    Err(Error::InvalidFormula(_))
                ),
                "{invalid}"
            );
        }
        for formula in [
            "2^(3^2)",
            "-(2%)",
            "A1-(B1-C1)",
            "IF(A1>0,(A1+1)*2,-(B1-1))",
            "SUM((A1,B1))",
            "(A1,B1)",
            "A1:B2 B1:C3",
            "SUM( A1 : B2   B1:C3 , D1 )",
            r#""A1 B1"&"()""#,
        ] {
            assert_round_trip(formula, &tokenizer.compile_cell(formula).unwrap());
        }
    }

    #[test]
    fn supported_fixture_formulas_round_trip() {
        let mut dirs =
            vec![std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data")];
        let mut total = 0;
        let mut compiled = 0;
        while let Some(dir) = dirs.pop() {
            for entry in std::fs::read_dir(dir).unwrap() {
                let entry = entry.unwrap();
                let path = entry.path();
                if entry.file_type().unwrap().is_dir() {
                    dirs.push(path);
                } else if path
                    .extension()
                    .is_some_and(|ext| ext.eq_ignore_ascii_case("xls"))
                    && let Ok(reader) = crate::raw::Reader::new(std::fs::File::open(&path).unwrap())
                {
                    for index in 0..reader.sheets().len() {
                        let Ok(sheet) = reader.xls_worksheet(index) else {
                            continue;
                        };
                        for formula in sheet.stored_cells().filter_map(crate::Cell::formula) {
                            total += 1;
                            let text = formula.strip_prefix('=').unwrap_or(formula);
                            // External references, names and most functions are read-only.
                            if let Ok(tokens) = FormulaTokenizer::new().compile_cell(text) {
                                assert_round_trip(formula, &tokens);
                                compiled += 1;
                            }
                        }
                    }
                }
            }
        }
        eprintln!("compiled {compiled} of {total} formulas");
        assert!(compiled > 0);
    }

    #[test]
    fn test_parse_cell_ref() {
        let ref_a1 = parse_cell_ref("A1").unwrap();
        assert_eq!(ref_a1, Ptg::Ref(Ref::new(0, 0).rel_row(true).rel_col(true)));

        let ref_abs = parse_cell_ref("$B$2").unwrap();
        assert_eq!(ref_abs, Ptg::Ref(Ref::new(1, 1)));
    }

    #[test]
    fn test_parse_cell_ref_row_abs() {
        let ref_row_abs = parse_cell_ref("A$5").unwrap();
        assert_eq!(ref_row_abs, Ptg::Ref(Ref::new(4, 0).rel_col(true)));
    }

    #[test]
    fn test_parse_cell_ref_col_abs() {
        let ref_col_abs = parse_cell_ref("$C10").unwrap();
        assert_eq!(ref_col_abs, Ptg::Ref(Ref::new(9, 2).rel_row(true)));
    }

    #[test]
    fn test_parse_cell_ref_biff8_edges() {
        let ref_aa1 = parse_cell_ref("AA1").unwrap();
        assert_eq!(
            ref_aa1,
            Ptg::Ref(Ref::new(0, 26).rel_row(true).rel_col(true))
        );

        let last = parse_cell_ref("IV65536").unwrap();
        assert_eq!(
            last,
            Ptg::Ref(Ref::new(u16::MAX, u8::MAX).rel_row(true).rel_col(true))
        );
    }

    #[test]
    fn test_parse_cell_ref_invalid() {
        for value in ["", "123", "ABC", "A0", "A65537", "IW1", "ZZZZ1"] {
            assert!(
                matches!(
                    parse_cell_ref(value),
                    Err(Error::InvalidCellReference(reference)) if reference == value
                ),
                "unexpected result for {value:?}"
            );
        }

        let oversized = format!("{}1", "Z".repeat(4_096));
        assert!(matches!(
            parse_cell_ref(&oversized),
            Err(Error::InvalidCellReference(reference)) if reference == oversized
        ));
    }

    #[test]
    fn checked_reference_and_area_construction_rejects_invalid_bounds() {
        assert_eq!(Ref::checked(0, 255).unwrap(), Ref::new(0, 255));
        assert!(matches!(
            Ref::checked(0, 256),
            Err(Error::InvalidCellReference(_))
        ));
        assert!(matches!(
            Area::new(Ref::new(1, 0), Ref::new(0, 0)),
            Err(Error::InvalidCellReference(_))
        ));
        assert!(matches!(
            Area::new(Ref::new(0, 1), Ref::new(0, 0)),
            Err(Error::InvalidCellReference(_))
        ));
    }

    #[test]
    fn tokenizer_preserves_invalid_reference_errors_without_unwinding() {
        let outcome = std::panic::catch_unwind(|| FormulaTokenizer::new().tokenize("ZZZZ1"));
        assert!(matches!(
            outcome,
            Ok(Err(Error::InvalidCellReference(reference))) if reference == "ZZZZ1"
        ));
        assert!(matches!(
            FormulaTokenizer::new().tokenize("IW1"),
            Err(Error::InvalidCellReference(reference)) if reference == "IW1"
        ));
    }

    #[test]
    fn test_tokenize_simple() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("A1+B1").unwrap();
        assert_eq!(tokens.len(), 3); // A1, B1, +
    }

    #[test]
    fn test_tokenize_complex() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("A1+B1*2").unwrap();
        // Should be: A1, B1, 2, *, + (RPN)
        assert_eq!(tokens.len(), 5);
    }

    #[test]
    fn test_tokenize_empty() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("").unwrap();
        assert!(tokens.is_empty());
    }

    #[test]
    fn test_tokenize_whitespace() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("  A1  +  B1  ").unwrap();
        assert_eq!(tokens.len(), 3);
    }

    #[test]
    fn test_tokenize_numbers() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("123+456.78").unwrap();
        assert_eq!(tokens.len(), 3);
        assert!(matches!(tokens[0], Ptg::Int(123)));
        assert!(matches!(tokens[1], Ptg::Num(456.78)));
        assert!(matches!(tokens[2], Ptg::Add));
    }

    #[test]
    fn test_tokenize_string() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("\"Hello World\"").unwrap();
        assert_eq!(tokens.len(), 1);
        assert!(matches!(&tokens[0], Ptg::Str(s) if s == "Hello World"));
    }

    #[test]
    fn test_tokenize_escaped_string_and_booleans() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("IF(TRUE,\"a\"\"b\",FALSE)").unwrap();
        assert!(matches!(tokens[0], Ptg::Bool(true)));
        assert!(matches!(&tokens[1], Ptg::Str(value) if value == "a\"b"));
        assert!(matches!(tokens[2], Ptg::Bool(false)));
        assert!(matches!(tokens[3], Ptg::Func(1, 3)));
        assert!(tokenizer.tokenize("\"unterminated").is_err());
    }

    #[test]
    fn test_tokenize_unary_percent_and_missing_arguments() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("--A1+50%").unwrap();
        assert!(matches!(tokens[0], Ptg::Ref(_)));
        assert!(matches!(tokens[1], Ptg::UnaryMinus));
        assert!(matches!(tokens[2], Ptg::UnaryMinus));
        assert!(matches!(tokens[3], Ptg::Int(50)));
        assert!(matches!(tokens[4], Ptg::Percent));
        assert!(matches!(tokens[5], Ptg::Add));

        let tokens = tokenizer.tokenize("IF(,A1,)").unwrap();
        assert!(matches!(tokens[0], Ptg::MissArg));
        assert!(matches!(tokens[1], Ptg::Ref(_)));
        assert!(matches!(tokens[2], Ptg::MissArg));
        assert!(matches!(tokens[3], Ptg::Func(1, 3)));
        assert!(tokenizer.tokenize("A1+").is_err());
        assert!(tokenizer.tokenize("*A1").is_err());
    }

    #[test]
    fn test_tokenize_subtraction() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("A1-B1").unwrap();
        assert_eq!(tokens.len(), 3);
        assert!(matches!(tokens[2], Ptg::Sub));
    }

    #[test]
    fn test_tokenize_multiplication() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("A1*B1").unwrap();
        assert_eq!(tokens.len(), 3);
        assert!(matches!(tokens[2], Ptg::Mul));
    }

    #[test]
    fn test_tokenize_division() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("A1/B1").unwrap();
        assert_eq!(tokens.len(), 3);
        assert!(matches!(tokens[2], Ptg::Div));
    }

    #[test]
    fn test_tokenize_power() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("A1^2").unwrap();
        assert_eq!(tokens.len(), 3);
        assert!(matches!(tokens[2], Ptg::Power));
    }

    #[test]
    fn test_tokenize_concatenation() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("A1&B1").unwrap();
        assert_eq!(tokens.len(), 3);
        assert!(matches!(tokens[2], Ptg::Concat));
    }

    #[test]
    fn test_tokenize_comparison_operators() {
        let tokenizer = FormulaTokenizer::new();

        let tokens_eq = tokenizer.tokenize("A1=B1").unwrap();
        assert!(matches!(tokens_eq[2], Ptg::Eq));

        let tokens_ne = tokenizer.tokenize("A1<>B1").unwrap();
        assert!(matches!(tokens_ne[2], Ptg::Ne));

        let tokens_lt = tokenizer.tokenize("A1<B1").unwrap();
        assert!(matches!(tokens_lt[2], Ptg::Lt));

        let tokens_le = tokenizer.tokenize("A1<=B1").unwrap();
        assert!(matches!(tokens_le[2], Ptg::Le));

        let tokens_gt = tokenizer.tokenize("A1>B1").unwrap();
        assert!(matches!(tokens_gt[2], Ptg::Gt));

        let tokens_ge = tokenizer.tokenize("A1>=B1").unwrap();
        assert!(matches!(tokens_ge[2], Ptg::Ge));
    }

    #[test]
    fn test_tokenize_parentheses() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("(A1+B1)*C1").unwrap();
        // Should be: A1, B1, +, C1, * (RPN)
        assert_eq!(tokens.len(), 5);
        assert!(matches!(tokens[2], Ptg::Add));
        assert!(matches!(tokens[4], Ptg::Mul));
    }

    #[test]
    fn test_tokenize_function() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("SUM(A1)").unwrap();
        assert!(tokens.iter().any(|t| matches!(t, Ptg::Func(4, 1))));
    }

    #[test]
    fn test_tokenize_function_arguments_and_following_operator() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("ROUND(A1,2)+SUM()").unwrap();
        assert!(matches!(tokens[2], Ptg::Func(27, 2)));
        assert!(matches!(tokens[3], Ptg::Func(4, 0)));
        assert!(matches!(tokens[4], Ptg::Add));
    }

    #[test]
    fn test_tokenize_unknown_function_is_rejected() {
        let tokenizer = FormulaTokenizer::new();
        assert!(tokenizer.tokenize("MADEUP(A1)").is_err());
    }

    #[test]
    fn test_tokenize_precedence() {
        let tokenizer = FormulaTokenizer::new();
        // Multiplication has higher precedence than addition
        let tokens = tokenizer.tokenize("A1+B1*C1").unwrap();
        // Should be: A1, B1, C1, *, + (RPN)
        assert_eq!(tokens.len(), 5);
        assert!(matches!(tokens[3], Ptg::Mul));
        assert!(matches!(tokens[4], Ptg::Add));
    }

    #[test]
    fn test_ptg_enum_variants() {
        // Test that all Ptg variants can be created
        let reference = Ref::new(0, 0);
        let area = Area::new(reference, Ref::new(1, 1)).unwrap();
        let _ = Ptg::Int(42);
        let _ = Ptg::Num(std::f64::consts::PI);
        let _ = Ptg::Str("test".to_string());
        let _ = Ptg::Bool(true);
        let _ = Ptg::Ref(reference);
        let _ = Ptg::Area(area);
        let _ = Ptg::Area3d(0, area);
        let _ = Ptg::Add;
        let _ = Ptg::Sub;
        let _ = Ptg::Mul;
        let _ = Ptg::Div;
        let _ = Ptg::Power;
        let _ = Ptg::Concat;
        let _ = Ptg::Lt;
        let _ = Ptg::Le;
        let _ = Ptg::Eq;
        let _ = Ptg::Ge;
        let _ = Ptg::Gt;
        let _ = Ptg::Ne;
        let _ = Ptg::Range;
        let _ = Ptg::UnaryPlus;
        let _ = Ptg::UnaryMinus;
        let _ = Ptg::Percent;
        let _ = Ptg::Func(0, 1);
        let _ = Ptg::Paren;
        let _ = Ptg::MissArg;
    }

    #[test]
    fn test_ptg_clone() {
        let ptg = Ptg::Ref(Ref::new(1, 2).rel_row(true));
        let cloned = ptg.clone();
        assert_eq!(ptg, cloned);
    }

    #[test]
    fn test_ptg_partial_eq() {
        assert_eq!(Ptg::Add, Ptg::Add);
        assert_eq!(Ptg::Int(42), Ptg::Int(42));
        assert_ne!(Ptg::Int(42), Ptg::Int(43));
    }

    #[test]
    fn test_ptg_debug() {
        let ptg = Ptg::Ref(Ref::new(0, 0).rel_row(true).rel_col(true));
        let debug_str = format!("{:?}", ptg);
        assert!(debug_str.contains("Ref"));
    }

    #[test]
    fn test_tokenizer_default() {
        let tokenizer: FormulaTokenizer = Default::default();
        let tokens = tokenizer.tokenize("A1").unwrap();
        assert_eq!(tokens.len(), 1);
    }

    #[test]
    fn test_encode_ptg_tokens() {
        let tokens = vec![Ptg::Int(42), Ptg::Add, Ptg::Num(std::f64::consts::PI)];
        let bytes = encode_ptg_tokens(&tokens).unwrap();
        assert!(!bytes.is_empty());
        assert_eq!(bytes[0], 0x1E); // PtgInt opcode
    }

    #[test]
    fn test_encode_ptg_ref() {
        let absolute = Ref::new(5, 3);
        let row_relative = absolute.rel_row(true);
        let column_relative = absolute.rel_col(true);
        let relative = row_relative.rel_col(true);

        assert_eq!(
            encode_ptg_tokens(&[Ptg::Ref(absolute)]).unwrap(),
            [0x24, 0x05, 0x00, 0x03, 0x00]
        );
        assert_eq!(
            encode_ptg_tokens(&[Ptg::Ref(row_relative)]).unwrap(),
            [0x24, 0x05, 0x00, 0x03, 0x80]
        );
        assert_eq!(
            encode_ptg_tokens(&[Ptg::Ref(column_relative)]).unwrap(),
            [0x24, 0x05, 0x00, 0x03, 0x40]
        );
        assert_eq!(
            encode_ptg_tokens(&[Ptg::Ref(relative)]).unwrap(),
            [0x24, 0x05, 0x00, 0x03, 0xc0]
        );
        assert_eq!(
            encode_ptg_tokens(&[Ptg::Ref(Ref::new(u16::MAX, u8::MAX))]).unwrap(),
            [0x24, 0xff, 0xff, 0xff, 0x00]
        );
    }

    #[test]
    fn test_encode_ptg_str() {
        let tokens = vec![Ptg::Str("Test".to_string())];
        let bytes = encode_ptg_tokens(&tokens).unwrap();
        assert_eq!(bytes[0], 0x17); // PtgStr opcode
        assert_eq!(bytes[1], 4); // String length
    }

    #[test]
    fn test_encode_ptg_str_as_utf16_when_required() {
        let bytes = encode_ptg_tokens(&[Ptg::Str("你好".to_string())]).unwrap();
        assert_eq!(bytes, [0x17, 2, 1, 0x60, 0x4f, 0x7d, 0x59]);
    }

    #[test]
    fn test_encode_ptg_bool() {
        assert_eq!(encode_ptg_tokens(&[Ptg::Bool(true)]).unwrap(), [0x1d, 1]);
        assert_eq!(encode_ptg_tokens(&[Ptg::Bool(false)]).unwrap(), [0x1d, 0]);
    }

    fn string_too_long(result: Result<impl std::fmt::Debug, Error>) -> (usize, usize) {
        match result {
            Err(Error::StringTooLong {
                field: "formula string literal",
                utf16_units,
                limit,
            }) => (utf16_units, limit),
            other => panic!("expected a formula-string refusal, got {other:?}"),
        }
    }

    #[test]
    fn test_encode_ptg_str_refuses_a_string_past_the_limit_instead_of_truncating_it() {
        // 254 units and a surrogate pair: the old encoder cut the string to
        // the 254 units in front of the pair.
        let straddling = format!("{}😀", "a".repeat(254));
        assert_eq!(
            string_too_long(encode_ptg_tokens(&[Ptg::Str(straddling)])),
            (256, 255)
        );
        for value in ["a".repeat(256), "é".repeat(256), "漢".repeat(256)] {
            assert_eq!(
                string_too_long(encode_ptg_tokens(&[Ptg::Int(1), Ptg::Str(value)])),
                (256, 255)
            );
        }
    }

    #[test]
    fn test_encode_ptg_str_writes_strings_up_to_the_limit_whole() {
        for units in [254usize, 255] {
            let ascii = "a".repeat(units);
            let bytes = encode_ptg_tokens(&[Ptg::Str(ascii.clone())]).unwrap();
            assert_eq!(usize::from(bytes[1]), units);
            assert_eq!(bytes[2], 0);
            assert_eq!(&bytes[3..], ascii.as_bytes());

            let wide = format!("{}😀", "漢".repeat(units - 2));
            let bytes = encode_ptg_tokens(&[Ptg::Str(wide.clone())]).unwrap();
            assert_eq!(usize::from(bytes[1]), units);
            assert_eq!(bytes[2], 1);
            let expected: Vec<u8> = wide.encode_utf16().flat_map(u16::to_le_bytes).collect();
            assert_eq!(&bytes[3..], expected.as_slice());
        }
    }

    #[test]
    fn test_tokenizer_refuses_a_string_literal_past_the_limit() {
        let tokenizer = FormulaTokenizer::new();
        for units in [254usize, 255] {
            let literal = "é".repeat(units);
            let tokens = tokenizer.tokenize(&format!("\"{literal}\"&A1")).unwrap();
            assert!(matches!(&tokens[0], Ptg::Str(value) if *value == literal));
        }
        // A doubled quote is one character of the literal.
        let quoted = format!("\"{}\"\"\"", "a".repeat(254));
        assert!(matches!(
            &tokenizer.tokenize(&quoted).unwrap()[0],
            Ptg::Str(value) if value.len() == 255
        ));
        let too_long = format!("\"{}\"\"\"", "a".repeat(255));
        assert_eq!(string_too_long(tokenizer.tokenize(&too_long)), (256, 255));
        let straddling = format!("\"{}😀\"", "a".repeat(254));
        assert_eq!(string_too_long(tokenizer.tokenize(&straddling)), (256, 255));
    }

    #[test]
    fn test_encode_ptg_area() {
        let area = Area::new(Ref::new(0, 0), Ref::new(5, 3)).unwrap();
        assert_eq!(
            encode_ptg_tokens(&[Ptg::Area(area)]).unwrap(),
            [0x25, 0x00, 0x00, 0x05, 0x00, 0x00, 0x00, 0x03, 0x00]
        );
    }

    #[test]
    fn test_encode_ptg_area3d() {
        let area = Area::new(Ref::new(0, 0), Ref::new(5, 3)).unwrap();
        assert_eq!(
            encode_ptg_tokens(&[Ptg::Area3d(2, area)]).unwrap(),
            [
                0x3b, 0x02, 0x00, 0x00, 0x00, 0x05, 0x00, 0x00, 0x00, 0x03, 0x00,
            ]
        );
    }

    #[test]
    fn test_encode_ptg_func() {
        let tokens = vec![Ptg::Func(4, 1)]; // SUM with 1 arg
        let bytes = encode_ptg_tokens(&tokens).unwrap();
        assert_eq!(bytes[0], 0x42); // PtgFuncVar opcode, value operand class
        assert_eq!(bytes[1], 1); // Arg count
    }

    #[test]
    fn test_encode_all_operators() {
        let operators = vec![
            (Ptg::Add, 0x03),
            (Ptg::Sub, 0x04),
            (Ptg::Mul, 0x05),
            (Ptg::Div, 0x06),
            (Ptg::Power, 0x07),
            (Ptg::Concat, 0x08),
            (Ptg::Lt, 0x09),
            (Ptg::Le, 0x0A),
            (Ptg::Eq, 0x0B),
            (Ptg::Ge, 0x0C),
            (Ptg::Gt, 0x0D),
            (Ptg::Ne, 0x0E),
            (Ptg::Range, 0x11),
            (Ptg::UnaryPlus, 0x12),
            (Ptg::UnaryMinus, 0x13),
            (Ptg::Percent, 0x14),
            (Ptg::Paren, 0x15),
            (Ptg::MissArg, 0x16),
        ];

        for (ptg, expected_opcode) in operators {
            let bytes = encode_ptg_tokens(std::slice::from_ref(&ptg)).unwrap();
            assert_eq!(bytes[0], expected_opcode, "Opcode mismatch for {:?}", ptg);
        }
    }

    #[test]
    fn test_tokenize_cell_range() {
        let tokenizer = FormulaTokenizer::new();
        let tokens = tokenizer.tokenize("SUM(A1:B1)").unwrap();
        assert_eq!(
            tokens[0],
            Ptg::Ref(Ref::new(0, 0).rel_row(true).rel_col(true))
        );
        assert_eq!(
            tokens[1],
            Ptg::Ref(Ref::new(0, 1).rel_row(true).rel_col(true))
        );
        assert!(matches!(tokens[2], Ptg::Range));
        assert!(matches!(tokens[3], Ptg::Func(4, 1)));
    }

    #[test]
    fn array_compiler_assigns_operand_classes_and_rejects_external_syntax() {
        let limits = crate::formula_metadata::array::Limits::default();
        let scalar = compile_array_formula("A1+1", limits).unwrap();
        assert_eq!(scalar[0], 0x44);
        let aggregate = compile_array_formula("SUM(A1:B2)", limits).unwrap();
        assert_eq!(aggregate[0], 0x25);
        assert_eq!(aggregate[9], 0x42);
        let vector = compile_array_formula("A1:A2*B1:B2", limits).unwrap();
        assert_eq!(vector[0], 0x65);
        assert_eq!(vector[9], 0x65);
        for hostile in [
            "[book.xls]Sheet1!A1",
            "'Sheet 1'!A1",
            "CALL(\"x\")",
            "DDE(\"server\",\"topic\")",
            "MADEUP(A1)",
        ] {
            assert!(compile_array_formula(hostile, limits).is_err(), "{hostile}");
        }

        let subnormal = format!("{:.324}", f64::from_bits(1));
        assert!(compile_array_formula(&subnormal, limits).is_err());
        assert!(try_encode_array_tokens(&[Ptg::Num(-0.0)], &[None], 1_800).is_err());
    }

    /// The static function table resolves every name the per-tokenizer
    /// map did, in any case, to the same Excel index, and nothing else.
    #[test]
    fn every_function_resolves_to_its_excel_index_in_any_case() {
        let expected = [
            ("SUM", 4),
            ("IF", 1),
            ("COUNT", 0),
            ("AVERAGE", 5),
            ("MAX", 7),
            ("MIN", 6),
            ("VLOOKUP", 102),
            ("CONCATENATE", 336),
            ("LEFT", 115),
            ("RIGHT", 116),
            ("MID", 31),
            ("LEN", 32),
            ("ROUND", 27),
            ("ABS", 24),
        ];
        let tokenizer = FormulaTokenizer::new();
        for (name, index) in expected {
            for spelling in [name.to_string(), name.to_lowercase()] {
                let tokens = tokenizer.tokenize(&format!("{spelling}(1)")).unwrap();
                assert!(
                    tokens
                        .iter()
                        .any(|token| matches!(token, Ptg::Func(found, _) if *found == index)),
                    "{spelling}: {tokens:?}"
                );
            }
        }
        for unknown in ["SUMX(1)", "SU(1)", "NOW()", "Sum2(1)"] {
            assert!(tokenizer.tokenize(unknown).is_err(), "{unknown}");
        }
    }
}
