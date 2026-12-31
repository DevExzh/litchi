//! BIFF8 formula token rendering.
//!
//! Formula expressions are stored as reverse-Polish `Ptg` token streams.  This
//! renderer resolves workbook-dependent names and 3-D references through a
//! bounded, inert context. Callers retain the original bytes when rendering
//! returns `None`, so malformed or unsupported expressions remain lossless.

mod grouping;
mod position;
pub(crate) use position::ShiftFormula;
mod stream;
use grouping::Operand;
pub(crate) use grouping::Rendered;
pub(crate) use stream::StreamRenderer;

use super::external_link::{Links, NameBody};
use litchi_sheet::formula::BinaryOp;
use std::fmt::{self, Write as _};
use std::sync::{Arc, Mutex};

const MAX_FORMULA_TOKEN_BYTES: usize = 1024 * 1024;
const MAX_FORMULA_STACK_ENTRIES: usize = 16 * 1024;
const MAX_RENDERED_FORMULA_BYTES: usize = 8 * 1024 * 1024;

/// Fallible, bounded text assembly for inert formula rendering.
struct BoundedText {
    value: String,
}

impl BoundedText {
    fn new() -> Self {
        Self {
            value: String::new(),
        }
    }

    fn push_str(&mut self, value: &str) -> Result<(), ()> {
        self.write_str(value).map_err(|_error| ())
    }

    fn finish(self) -> String {
        self.value
    }
}

impl fmt::Write for BoundedText {
    fn write_str(&mut self, value: &str) -> fmt::Result {
        let length = self
            .value
            .len()
            .checked_add(value.len())
            .ok_or(fmt::Error)?;
        if length > MAX_RENDERED_FORMULA_BYTES {
            return Err(fmt::Error);
        }
        self.value
            .try_reserve(value.len())
            .map_err(|_error| fmt::Error)?;
        self.value.push_str(value);
        Ok(())
    }
}

fn render_text(arguments: fmt::Arguments<'_>) -> Result<String, ()> {
    let mut text = BoundedText::new();
    fmt::write(&mut text, arguments).map_err(|_error| ())?;
    Ok(text.finish())
}

/// Workbook-global context needed to resolve BIFF `ixti` sheet references.
#[derive(Clone, Debug, Default)]
pub(crate) struct FormulaContext {
    sup_books: Vec<SupBookKind>,
    extern_sheets: Vec<ExternSheetRef>,
    sheet_names: Vec<String>,
    defined_names: Vec<Option<litchi_sheet::names::NameBinding>>,
    external_names: Vec<Vec<String>>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum SupBookKind {
    Internal,
    External(ExternalSupBook),
    Other,
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct ExternalSupBook {
    workbook: String,
    sheet_names: Vec<String>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct ExternSheetRef {
    sup_book: u16,
    first_sheet: i16,
    last_sheet: i16,
}

impl FormulaContext {
    pub(crate) fn add_sup_book(&mut self, data: &[u8]) {
        let kind = if data.len() == 4 && data[2..4] == [0x01, 0x04] {
            SupBookKind::Internal
        } else if let Some(external) = parse_external_sup_book(data) {
            SupBookKind::External(external)
        } else {
            SupBookKind::Other
        };
        self.sup_books.push(kind);
    }

    pub(crate) fn add_extern_sheet(&mut self, data: &[u8]) -> Result<(), &'static str> {
        let count_bytes = data.get(..2).ok_or("EXTERNSHEET is missing cXTI")?;
        let count = usize::from(u16::from_le_bytes([count_bytes[0], count_bytes[1]]));
        let expected = count
            .checked_mul(6)
            .and_then(|size| size.checked_add(2))
            .ok_or("EXTERNSHEET count overflows")?;
        if data.len() != expected {
            return Err("EXTERNSHEET length does not match cXTI");
        }

        for entry in data[2..].as_chunks::<6>().0.iter() {
            self.extern_sheets.push(ExternSheetRef {
                sup_book: u16::from_le_bytes([entry[0], entry[1]]),
                first_sheet: i16::from_le_bytes([entry[2], entry[3]]),
                last_sheet: i16::from_le_bytes([entry[4], entry[5]]),
            });
        }
        Ok(())
    }

    pub(crate) fn set_sheet_names(&mut self, sheet_names: Vec<String>) {
        self.sheet_names = sheet_names;
    }

    pub(crate) fn set_scoped_defined_names(
        &mut self,
        names: Vec<Option<litchi_sheet::names::NameBinding>>,
    ) {
        self.defined_names = names;
    }

    pub(crate) fn set_external_links(&mut self, links: &Links) {
        self.external_names = vec![Vec::new(); links.supporting_books().len()];
        for external_name in links.external_names() {
            let name = match external_name.body() {
                NameBody::ExternalDefinedName { name, .. }
                | NameBody::AddInFunction { name, .. }
                | NameBody::DdeOrOle { name, .. }
                | NameBody::DdeStandardDocumentName { name } => name,
            };
            let Some(book_names) = self
                .external_names
                .get_mut(usize::from(external_name.supporting_book_index()))
            else {
                continue;
            };
            book_names.push(name.clone());
        }
    }

    fn defined_name(&self, one_based_index: u32) -> Option<&litchi_sheet::names::NameBinding> {
        let index = usize::try_from(one_based_index.checked_sub(1)?).ok()?;
        self.defined_names.get(index)?.as_ref()
    }

    fn name_x(&self, extern_sheet: u16, one_based_index: u16) -> Option<String> {
        let reference = self.extern_sheets.get(usize::from(extern_sheet))?;
        let name_index = usize::from(one_based_index.checked_sub(1)?);
        if let Some(name) = self
            .external_names
            .get(usize::from(reference.sup_book))
            .and_then(|names| names.get(name_index))
        {
            return render_text(format_args!("{name}")).ok();
        }
        if reference.first_sheet != -2 || reference.last_sheet != -2 {
            return None;
        }
        let name = self.defined_names.get(name_index)?.as_ref()?;
        match name.scope {
            litchi_sheet::names::NameScope::Sheet(sheet_index) => {
                let sheet_name = escape_formula_name(self.sheet_names.get(sheet_index)?)?;
                render_text(format_args!("'{sheet_name}'!{}", name.spelling)).ok()
            },
            litchi_sheet::names::NameScope::Workbook => {
                render_text(format_args!("{}", name.spelling)).ok()
            },
        }
    }

    fn sheet_prefix(&self, extern_sheet: u16) -> Option<String> {
        let reference = self.extern_sheets.get(usize::from(extern_sheet))?;
        if (reference.first_sheet, reference.last_sheet) == (-1, -1)
            && matches!(
                self.sup_books.get(usize::from(reference.sup_book)),
                Some(SupBookKind::Internal)
            )
        {
            return Some("#REF!".into());
        }
        let first = usize::try_from(reference.first_sheet).ok()?;
        let last = usize::try_from(reference.last_sheet).ok()?;
        match self.sup_books.get(usize::from(reference.sup_book))? {
            SupBookKind::Internal => {
                let first_name = self.sheet_names.get(first)?;
                let last_name = self.sheet_names.get(last)?;
                let first_name = escape_formula_name(first_name)?;
                let last_name = escape_formula_name(last_name)?;
                if first == last {
                    render_text(format_args!("'{first_name}'!")).ok()
                } else {
                    render_text(format_args!("'{first_name}:{last_name}'!")).ok()
                }
            },
            SupBookKind::External(external) => {
                let first_name = external.sheet_names.get(first)?;
                let last_name = external.sheet_names.get(last)?;
                let workbook = normalize_external_workbook(&external.workbook)?;
                let workbook = escape_formula_name(&workbook)?;
                let first_name = escape_formula_name(first_name)?;
                if first == last {
                    render_text(format_args!("'[{workbook}]{first_name}'!")).ok()
                } else {
                    let last_name = escape_formula_name(last_name)?;
                    render_text(format_args!("'[{workbook}]{first_name}:{last_name}'!")).ok()
                }
            },
            SupBookKind::Other => None,
        }
    }
}

fn escape_formula_name(name: &str) -> Option<String> {
    let mut value = BoundedText::new();
    for character in name.chars() {
        if character == '\'' {
            value.push_str("''").ok()?;
        } else {
            fmt::Write::write_char(&mut value, character).ok()?;
        }
    }
    Some(value.finish())
}

fn normalize_external_workbook(value: &str) -> Option<String> {
    let mut output = BoundedText::new();
    for character in value.chars() {
        match character {
            '[' => output.push_str("(").ok()?,
            ']' => output.push_str(")").ok()?,
            character => fmt::Write::write_char(&mut output, character).ok()?,
        }
    }
    Some(output.finish())
}

fn parse_external_sup_book(data: &[u8]) -> Option<ExternalSupBook> {
    if data.len() <= 4 {
        return None;
    }
    let sheet_count = usize::from(u16::from_le_bytes([*data.first()?, *data.get(1)?]));
    let (encoded_workbook, mut offset) = parse_biff_unicode_string(data, 2)?;
    let workbook = decode_sup_book_url(&encoded_workbook)?;
    let mut sheet_names = Vec::with_capacity(sheet_count);
    for _ in 0..sheet_count {
        let (sheet_name, next) = parse_biff_unicode_string(data, offset)?;
        if sheet_name.is_empty()
            || sheet_name
                .chars()
                .any(|character| matches!(character, '\0' | '\r' | '\n'))
        {
            return None;
        }
        sheet_names.push(sheet_name);
        offset = next;
    }
    if offset != data.len() {
        return None;
    }
    Some(ExternalSupBook {
        workbook,
        sheet_names,
    })
}

fn parse_biff_unicode_string(data: &[u8], offset: usize) -> Option<(String, usize)> {
    let header = data.get(offset..offset.checked_add(3)?)?;
    let count = usize::from(u16::from_le_bytes([header[0], header[1]]));
    let flags = header[2];
    if flags & !1 != 0 {
        return None;
    }
    let width = if flags == 0 { 1usize } else { 2 };
    let start = offset.checked_add(3)?;
    let end = start.checked_add(count.checked_mul(width)?)?;
    let bytes = data.get(start..end)?;
    let value = if width == 1 {
        bytes.iter().map(|byte| char::from(*byte)).collect()
    } else {
        let units = bytes
            .as_chunks::<2>()
            .0
            .iter()
            .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
            .collect::<Vec<_>>();
        String::from_utf16(&units).ok()?
    };
    Some((value, end))
}

fn decode_sup_book_url(encoded: &str) -> Option<String> {
    const ENCODED_FILE: char = '\u{1}';
    const SELF_REFERENCE: char = '\u{2}';
    const EMPTY_WORKBOOK: char = '\0';
    const SAME_VOLUME: char = '\u{2}';
    const DOWN_DIRECTORY: char = '\u{3}';
    const UP_DIRECTORY: char = '\u{4}';
    const LONG_VOLUME: char = '\u{5}';
    const STARTUP_DIRECTORY: char = '\u{6}';
    const ALTERNATE_STARTUP_DIRECTORY: char = '\u{7}';
    const LIBRARY_DIRECTORY: char = '\u{8}';

    let mut characters = encoded.chars();
    match characters.next()? {
        EMPTY_WORKBOOK | SELF_REFERENCE => Some(characters.collect()),
        ENCODED_FILE => {
            let mut output = String::with_capacity(encoded.len());
            while let Some(character) = characters.next() {
                match character {
                    ENCODED_FILE => {
                        let volume = characters.next()?;
                        if volume == '@' {
                            output.push_str("\\\\");
                        } else {
                            output.push(volume);
                            output.push(':');
                        }
                    },
                    SAME_VOLUME | DOWN_DIRECTORY => output.push('\\'),
                    UP_DIRECTORY => output.push_str("..\\"),
                    LONG_VOLUME => {},
                    STARTUP_DIRECTORY | ALTERNATE_STARTUP_DIRECTORY | LIBRARY_DIRECTORY => {
                        output.push_str(".\\");
                    },
                    '\0' | '\r' | '\n' => return None,
                    other => output.push(other),
                }
            }
            Some(output)
        },
        _ => None,
    }
}

#[cfg(test)]
pub(crate) fn render_cell(tokens: &[u8], context: Option<&FormulaContext>) -> Option<Rendered> {
    render_cell_result(tokens, context, false)
}

pub(crate) fn render_array(
    owner: &crate::formula_metadata::array::Owner,
    context: Option<&FormulaContext>,
    pending: bool,
) -> Option<Rendered> {
    if owner.extra().is_empty() {
        return render_cell_result(owner.tokens(), context, pending);
    }
    let mut decoder = FormulaDecoder::new(owner.tokens(), context, None).with_equals_sign();
    decoder.extra = owner.extra();
    decoder.pending = pending;
    decoder.render_cell()
}

/// A shift leaves an empty result pending calculation. In this case a
/// deleted reference is the only way to show what the formula now uses.
/// Keep the existing cached-value fallback for saved error results.
pub(crate) fn render_cell_result(
    tokens: &[u8],
    context: Option<&FormulaContext>,
    pending: bool,
) -> Option<Rendered> {
    if tokens.len() > MAX_FORMULA_TOKEN_BYTES {
        return None;
    }
    let mut decoder = FormulaDecoder::new(tokens, context, None).with_equals_sign();
    decoder.pending = pending;
    decoder.render_cell()
}

/// Render a BIFF8 formula token stream in A1 notation.
pub(crate) fn render_formula(tokens: &[u8], context: Option<&FormulaContext>) -> Option<String> {
    if tokens.len() > MAX_FORMULA_TOKEN_BYTES {
        return None;
    }
    FormulaDecoder::new(tokens, context, None)
        .with_equals_sign()
        .render()
}

/// Certifies a bounded Formula token stream as independent of workbook or
/// worksheet coordinates. Unknown tokens, names, and every 2-D/3-D reference
/// form fail closed.
#[cfg(test)]
pub(crate) fn formula_is_reference_free(tokens: &[u8]) -> bool {
    formula_2d_reference_spans(tokens).is_some_and(|references| references.is_empty())
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum FormulaReferenceSpan {
    Cell {
        row: usize,
        column: usize,
    },
    Area {
        first_row: usize,
        last_row: usize,
        first_column: usize,
        last_column: usize,
    },
}

/// Returns the exact byte fields for every ordinary same-sheet `PtgRef` and
/// `PtgArea` after fully validating the bounded token expression. Names,
/// shared-relative references, 3-D references, and unknown tokens fail closed.
#[cfg(test)]
pub(crate) fn formula_2d_reference_spans(tokens: &[u8]) -> Option<Vec<FormulaReferenceSpan>> {
    if tokens.len() > MAX_FORMULA_TOKEN_BYTES {
        return None;
    }
    let mut decoder = FormulaDecoder::new(tokens, None, None);
    decoder.scan = ReferenceScan::SameSheet;
    decoder.decode().ok()?;
    Some(decoder.references)
}

/// One 3-D reference of a formula: its `ixti` (the EXTERNSHEET entry that
/// names its sheet span) and the token offsets of its coordinate fields.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct Formula3dSpan {
    /// The XTI index the reference names.
    pub(crate) extern_sheet: u16,
    /// The coordinate fields; `None` for `PtgRefErr3d`/`PtgAreaErr3d`, which
    /// keep no coordinate.
    pub(crate) reference: Option<FormulaReferenceSpan>,
}

/// Every reference of a fully validated token expression: the same-sheet
/// `PtgRef`/`PtgArea` fields and the 3-D references with their XTI index.
/// Defined-name, array and `#REF!` operands (`PtgName`, `PtgNameX`,
/// `PtgArray`, `PtgRefErr`, `PtgAreaErr`) carry no coordinate and are accepted;
/// shared-relative references and unknown tokens fail closed.
pub(crate) struct FormulaReferences {
    /// Same-sheet references.
    pub(crate) same_sheet: Vec<FormulaReferenceSpan>,
    /// 3-D references.
    pub(crate) three_d: Vec<Formula3dSpan>,
    /// Whether a name or `INDIRECT` can add references that are not listed.
    pub(crate) indirect: bool,
}

/// Returns [`FormulaReferences`] for a token expression, without a workbook
/// context: names and sheet prefixes are not resolved, only located.
pub(crate) fn formula_reference_spans(tokens: &[u8]) -> Option<FormulaReferences> {
    if tokens.len() > MAX_FORMULA_TOKEN_BYTES {
        return None;
    }
    let mut decoder = FormulaDecoder::new(tokens, None, None);
    decoder.scan = ReferenceScan::Workbook;
    decoder.decode().ok()?;
    Some(FormulaReferences {
        same_sheet: decoder.references,
        three_d: decoder.references_3d,
        indirect: decoder.indirect,
    })
}

/// The references of a `ShrFmla` template (`SharedParsedFormula`):
/// `(same_sheet, shared_relative, three_d)`, where `shared_relative` are the
/// `PtgRefN`/`PtgAreaN` fields, whose relative components are offsets from
/// each formula cell.
pub(crate) fn shared_formula_reference_spans(
    tokens: &[u8],
) -> Option<(
    Vec<FormulaReferenceSpan>,
    Vec<FormulaReferenceSpan>,
    Vec<Formula3dSpan>,
)> {
    if tokens.len() > MAX_FORMULA_TOKEN_BYTES {
        return None;
    }
    let mut decoder = FormulaDecoder::new(tokens, None, Some((0, 0)));
    decoder.scan = ReferenceScan::Workbook;
    decoder.decode().ok()?;
    Some((
        decoder.references,
        decoder.references_relative,
        decoder.references_3d,
    ))
}

/// Validate CFVOParsedFormula ([MS-XLS] 2.5.198.7) at token boundaries.
/// A scalar reference or function at the root is emitted with value class.
pub(crate) fn cfvo_value_formula(tokens: &[u8]) -> Option<Vec<u8>> {
    if tokens.is_empty() || tokens.len() > usize::from(u16::MAX) {
        return None;
    }
    let mut decoder = FormulaDecoder::new(tokens, None, Some((0, 0)));
    decoder.scan = ReferenceScan::Workbook;
    let mut root = None;
    let mut range_root = false;
    let mut previous_number = NumberSpelling::default();
    while decoder.pos < tokens.len() {
        let at = decoder.pos;
        let op = decoder.byte().ok()?;
        if op < 0x20 {
            match op {
                0x03..=0x0e | 0x11..=0x14 | 0x16..=0x17 | 0x1c..=0x1f => {
                    root = None;
                    range_root = op == 0x11;
                },
                0x15 => {},
                0x19 => {
                    if tokens.get(decoder.pos)? & 0x10 != 0 {
                        root = None;
                        range_root = false;
                    }
                },
                _ => return None,
            }
            decoder.decode_base(op, &mut previous_number).ok()?;
        } else {
            let base = (op & 0x1f) | 0x20;
            match base {
                0x21..=0x25 | 0x2a..=0x2d if op < 0x80 => {
                    root = Some(at);
                    range_root = matches!(base, 0x25 | 0x2d) && tokens.len() == 9;
                },
                0x29 if op < 0x80 => {},
                _ => return None,
            }
            decoder.decode_classified(op).ok()?;
        }
    }
    if decoder.operands.len() != 1 || range_root {
        return None;
    }
    let absolute = |column: usize| tokens[column + 1] & 0xc0 == 0;
    for span in decoder
        .references
        .iter()
        .chain(&decoder.references_relative)
    {
        let valid = match *span {
            FormulaReferenceSpan::Cell { column, .. } => absolute(column),
            FormulaReferenceSpan::Area {
                first_column,
                last_column,
                ..
            } => absolute(first_column) && absolute(last_column),
        };
        if !valid {
            return None;
        }
    }
    let mut value = tokens.to_vec();
    if let Some(index) = root {
        value[index] = (value[index] & 0x1f) | 0x40;
    }
    Some(value)
}

/// Shared-formula cells often repeat the same floating-point literals. Keep
/// one decimal representation per template, keyed by the exact IEEE bits.
#[derive(Debug, Default)]
pub(crate) struct NumberText {
    bits: Option<u64>,
    text: String,
}

impl NumberText {
    fn get(&mut self, value: f64) -> Result<&str, ()> {
        let bits = value.to_bits();
        if self.bits != Some(bits) {
            self.bits = None;
            self.text.clear();
            write!(
                OperandText {
                    text: &mut self.text,
                    base: 0
                },
                "{value}"
            )
            .map_err(|_| ())?;
            self.bits = Some(bits);
        }
        Ok(&self.text)
    }
}

/// The immutable inputs needed to render a shared formula after opening.
/// The cached decimal spelling is optional, so concurrent readers never
/// need to wait for another cell to finish rendering.
#[derive(Debug)]
pub(crate) struct SharedRendering {
    pub(crate) tokens: Vec<u8>,
    context: Option<Arc<FormulaContext>>,
    scratch: Mutex<SharedScratch>,
}

/// What one cell of a shared formula leaves for the next.
#[derive(Debug, Default)]
struct SharedScratch {
    numbers: NumberText,
    buffers: stream::Buffers,
}

impl SharedRendering {
    pub(crate) fn new(tokens: Vec<u8>, context: Option<&Arc<FormulaContext>>) -> Self {
        Self {
            tokens,
            context: context.cloned(),
            scratch: Mutex::default(),
        }
    }

    pub(crate) fn render(&self, row: u16, column: u16) -> Option<Rendered> {
        if self.tokens.len() > MAX_FORMULA_TOKEN_BYTES {
            return None;
        }
        let mut scratch = self.scratch.try_lock().ok();
        let (numbers, buffers) = scratch
            .as_deref_mut()
            .map(|scratch| (&mut scratch.numbers, &mut scratch.buffers))
            .unzip();
        let mut decoder =
            FormulaDecoder::new(&self.tokens, self.context.as_deref(), Some((row, column)));
        decoder.numbers = numbers;
        match buffers {
            Some(buffers) => buffers.lend(decoder, FormulaDecoder::render_cell),
            None => decoder.with_equals_sign().render_cell(),
        }
    }
}

/// Render a shared formula template at a particular formula-cell origin.
pub(crate) fn render_shared_formula(
    tokens: &[u8],
    context: Option<&FormulaContext>,
    row: u16,
    column: u16,
) -> Option<String> {
    render_shared_with_numbers(tokens, context, row, column, None)
}

pub(crate) fn render_shared_with_numbers(
    tokens: &[u8],
    context: Option<&FormulaContext>,
    row: u16,
    column: u16,
    numbers: Option<&mut NumberText>,
) -> Option<String> {
    if tokens.len() > MAX_FORMULA_TOKEN_BYTES {
        return None;
    }
    let mut decoder = FormulaDecoder::new(tokens, context, Some((row, column))).with_equals_sign();
    // Rules can contain a deleted cell or area after a shift. Unlike
    // worksheet cells they have no cached error to show in its place.
    decoder.pending = true;
    decoder.numbers = numbers;
    decoder.render()
}

/// Return the shared/array formula anchor encoded by a standalone `PtgExp`.
pub(crate) fn ptg_exp_anchor(tokens: &[u8]) -> Option<(u16, u16)> {
    if tokens.len() != 5 || tokens[0] != 0x01 || tokens[4] != 0 {
        return None;
    }
    Some((
        u16::from_le_bytes([tokens[1], tokens[2]]),
        u16::from_le_bytes([tokens[3], tokens[4]]),
    ))
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum ReferenceScan {
    Render,
    #[cfg(test)]
    SameSheet,
    Workbook,
}

/// Decodes one token stream into its A1 text.
///
/// The operands of the reverse-Polish stack are rendered next to one another
/// in a single buffer, bottom first: an operator rewrites the operands it
/// consumes in place instead of building a new string for each token.
struct FormulaDecoder<'a> {
    data: &'a [u8],
    extra: &'a [u8],
    pos: usize,
    /// The rendered operands, after a fixed prefix of `base` bytes.
    text: String,
    /// Bytes before the first operand; they do not count as operand text.
    base: usize,
    /// Each operand starts in `text`, bottom of the stack first.
    operands: Vec<Operand>,
    project: bool,
    // Only ordinary worksheet expressions can be replayed without consulting
    // the new workbook. Classify tokens as they are already decoded.
    local: bool,
    first_name: Option<std::num::NonZeroU32>,
    /// Scratch space an operator assembles its result in.
    scratch: String,
    name_x_operands: Vec<usize>,
    context: Option<&'a FormulaContext>,
    shared_origin: Option<(u16, u16)>,
    numbers: Option<&'a mut NumberText>,
    references: Vec<FormulaReferenceSpan>,
    /// Locate references without a workbook context: names and 3-D sheet
    /// prefixes render as placeholders and 3-D references are recorded.
    scan: ReferenceScan,
    pending: bool,
    references_3d: Vec<Formula3dSpan>,
    /// A defined name or `INDIRECT` was read during the workbook scan.
    indirect: bool,
    /// The shared-relative `PtgRefN`/`PtgAreaN` fields.
    references_relative: Vec<FormulaReferenceSpan>,
}

/// A short numeric operand already formatted in this token expression.
/// Operator rewrites can move its original bytes, so keep the spelling inline.
#[derive(Default)]
struct NumberSpelling {
    bits: u64,
    bytes: [u8; 32],
    len: usize,
}

/// Appends to the operand buffer while its operand text stays within the
/// rendering limit.
struct OperandText<'t> {
    text: &'t mut String,
    base: usize,
}

impl fmt::Write for OperandText<'_> {
    fn write_str(&mut self, value: &str) -> fmt::Result {
        reserve_operand_text(self.text, self.base, value.len()).map_err(|()| fmt::Error)?;
        self.text.push_str(value);
        Ok(())
    }
}

/// Makes room for `additional` more operand bytes, refusing operand text
/// beyond the rendering limit.
fn reserve_operand_text(text: &mut String, base: usize, additional: usize) -> Result<(), ()> {
    let length = (text.len() - base).checked_add(additional).ok_or(())?;
    if length > MAX_RENDERED_FORMULA_BYTES {
        return Err(());
    }
    text.try_reserve(additional).map_err(|_error| ())
}

impl<'a> FormulaDecoder<'a> {
    fn new(
        data: &'a [u8],
        context: Option<&'a FormulaContext>,
        shared_origin: Option<(u16, u16)>,
    ) -> Self {
        Self {
            data,
            extra: &[],
            pos: 0,
            text: String::new(),
            base: 0,
            operands: Vec::new(),
            project: false,
            local: true,
            first_name: None,
            scratch: String::new(),
            name_x_operands: Vec::new(),
            context,
            shared_origin,
            numbers: None,
            references: Vec::new(),
            scan: ReferenceScan::Render,
            pending: false,
            references_3d: Vec::new(),
            indirect: false,
            references_relative: Vec::new(),
        }
    }

    /// Starts the rendered text with `=`, as a cell formula is written.
    fn with_equals_sign(mut self) -> Self {
        self.text.push('=');
        self.base = self.text.len();
        self
    }

    /// Decodes the whole stream to exactly one operand.
    fn decode(&mut self) -> Result<(), ()> {
        if self.data.is_empty() {
            return Err(());
        }

        let mut previous_number = NumberSpelling::default();
        while self.pos < self.data.len() {
            self.decode_next(&mut previous_number)?;
        }

        if self.operands.len() != 1 {
            return Err(());
        }
        Ok(())
    }

    fn decode_next(&mut self, previous: &mut NumberSpelling) -> Result<(), ()> {
        let opcode = self.byte()?;
        if opcode < 0x20 {
            self.decode_base(opcode, previous)
        } else {
            self.decode_classified(opcode)
        }
    }

    fn render_cell(&mut self) -> Option<Rendered> {
        self.project = true;
        self.decode().ok()?;
        if self.text.len() > MAX_RENDERED_FORMULA_BYTES {
            return None;
        }
        // Below the text parser's recursion limit even a stream made
        // entirely of single-byte operators fits. Check longer inputs.
        let local = self.local && self.data.len() < 256 && self.text.len() <= 8192;
        Some(
            self.operands
                .pop()?
                .finish(&self.text, local, self.first_name),
        )
    }

    /// The native spelling of a cell formula alone.
    fn render_native(&mut self) -> Option<Rendered> {
        self.decode().ok()?;
        (self.text.len() <= MAX_RENDERED_FORMULA_BYTES)
            .then(|| Rendered::literal(self.text.as_str().into()))
    }

    /// Decodes the stream and returns its text, prefix included, which must
    /// itself stay within the rendering limit.
    fn render(mut self) -> Option<String> {
        self.decode().ok()?;
        (self.text.len() <= MAX_RENDERED_FORMULA_BYTES).then_some(self.text)
    }

    fn sink(&mut self) -> OperandText<'_> {
        OperandText {
            text: &mut self.text,
            base: self.base,
        }
    }

    /// Opens a new operand at the end of the buffer and returns its start.
    fn open_operand(&mut self) -> Result<usize, ()> {
        if self.operands.len() >= MAX_FORMULA_STACK_ENTRIES {
            return Err(());
        }
        self.operands.try_reserve(1).map_err(|_error| ())?;
        Ok(self.text.len())
    }

    fn push_text(&mut self, value: &str) -> Result<(), ()> {
        let start = self.open_operand()?;
        reserve_operand_text(&mut self.text, self.base, value.len())?;
        self.text.push_str(value);
        self.operands.push(Operand::atom(start));
        Ok(())
    }

    fn push_rendered(&mut self, arguments: fmt::Arguments<'_>) -> Result<(), ()> {
        let start = self.open_operand()?;
        fmt::write(&mut self.sink(), arguments).map_err(|_error| ())?;
        self.operands.push(Operand::atom(start));
        Ok(())
    }

    /// Pushes a cell reference, or with `last` an area, after an optional
    /// sheet prefix.
    fn push_reference(
        &mut self,
        prefix: &str,
        first: (u16, u16),
        last: Option<(u16, u16)>,
    ) -> Result<(), ()> {
        let start = self.open_operand()?;
        let mut sink = self.sink();
        fmt::Write::write_str(&mut sink, prefix).map_err(|_error| ())?;
        write_cell_reference(&mut sink, first.0, first.1)?;
        if let Some((row, column)) = last {
            fmt::Write::write_str(&mut sink, ":").map_err(|_error| ())?;
            write_cell_reference(&mut sink, row, column)?;
        }
        let operand = if self.project && !prefix.is_empty() {
            Operand::sheet_reference(start, prefix, &self.text[start + prefix.len()..])
        } else {
            Operand::atom(start)
        };
        self.operands.push(operand);
        Ok(())
    }

    /// Pop an operand, leaving its native spelling in the buffer.
    fn pop(&mut self) -> Result<Operand, ()> {
        let index = self.operands.len().checked_sub(1).ok_or(())?;
        self.name_x_operands.retain(|operand| *operand != index);
        self.operands.pop().ok_or(())
    }

    /// Push the operand at the end of the buffer.
    fn push_tail(&mut self, operand: Operand) -> Result<(), ()> {
        self.open_operand()?;
        self.operands.push(operand);
        Ok(())
    }

    /// Wraps the top operand in `before` and `after`.
    fn wrap_top(&mut self, before: &str, after: &str) -> Result<(), ()> {
        let operand = self.pop()?;
        let start = operand.start;
        let additional = before.len().checked_add(after.len()).ok_or(())?;
        reserve_operand_text(&mut self.text, self.base, additional)?;
        let operand = if self.project {
            operand.wrapped(before, after, &self.text)
        } else {
            operand
        };
        self.text.insert_str(start, before);
        self.text.push_str(after);
        self.push_tail(operand)
    }

    fn decode_base(&mut self, opcode: u8, previous: &mut NumberSpelling) -> Result<(), ()> {
        match opcode {
            0x03 => self.binary(BinaryOp::Add),
            0x04 => self.binary(BinaryOp::Sub),
            0x05 => self.binary(BinaryOp::Mul),
            0x06 => self.binary(BinaryOp::Div),
            0x07 => self.binary(BinaryOp::Power),
            0x08 => self.binary(BinaryOp::Concat),
            0x09 => self.binary(BinaryOp::Lt),
            0x0a => self.binary(BinaryOp::Le),
            0x0b => self.binary(BinaryOp::Eq),
            0x0c => self.binary(BinaryOp::Ge),
            0x0d => self.binary(BinaryOp::Gt),
            0x0e => self.binary(BinaryOp::Ne),
            0x0f => self.binary(BinaryOp::Intersect),
            0x10 => self.binary(BinaryOp::Union),
            0x11 => self.binary(BinaryOp::Range),
            // Negation binds more tightly than percent in Excel. Preserve
            // the reverse order when the percentage was computed first.
            0x12 if self.text.ends_with('%') => self.wrap_top("+(", ")"),
            0x13 if self.text.ends_with('%') => self.wrap_top("-(", ")"),
            0x12 => self.wrap_top("+", ""),
            0x13 => self.wrap_top("-", ""),
            0x14 => self.wrap_top("", "%"),
            0x15 => self.wrap_top("(", ")"),
            0x16 => {
                // A missing operand can render as an empty argument list
                // or leave an operator without an operand. Check on replay.
                self.local = false;
                self.push_text("")
            },
            0x17 => self.formula_string(),
            0x19 => self.attribute(),
            0x1c => {
                let error = match self.byte()? {
                    0x00 => "#NULL!",
                    0x07 => "#DIV/0!",
                    0x0f => "#VALUE!",
                    0x17 => "#REF!",
                    0x1d => "#NAME?",
                    0x24 => "#NUM!",
                    0x2a => "#N/A",
                    _ => return Err(()),
                };
                self.push_text(error)
            },
            0x1d => {
                let value = match self.byte()? {
                    0 => "FALSE",
                    1 => "TRUE",
                    _ => return Err(()),
                };
                self.push_text(value)
            },
            0x1e => {
                let value = self.u16()?;
                self.push_rendered(format_args!("{value}"))
            },
            0x1f => {
                let value = self.f64()?;
                if !value.is_finite() {
                    return Err(());
                }
                if self.project && value.abs() >= 1e21 {
                    let start = self.open_operand()?;
                    fmt::write(&mut self.sink(), format_args!("{value}")).map_err(|_| ())?;
                    self.operands.push(Operand::formatted(
                        start,
                        litchi_sheet::formula::text::number(value),
                    ));
                    return Ok(());
                }
                if let Some(numbers) = self.numbers.take() {
                    let result = self.push_text(numbers.get(value)?);
                    self.numbers = Some(numbers);
                    return result;
                }
                if previous.len != 0 && previous.bits == value.to_bits() {
                    let text =
                        std::str::from_utf8(&previous.bytes[..previous.len]).map_err(|_| ())?;
                    return self.push_text(text);
                }
                let start = self.text.len();
                self.push_rendered(format_args!("{value}"))?;
                let text = &self.text.as_bytes()[start..];
                if let Some(bytes) = previous.bytes.get_mut(..text.len()) {
                    bytes.copy_from_slice(text);
                    previous.bits = value.to_bits();
                    previous.len = bytes.len();
                } else {
                    previous.len = 0;
                }
                Ok(())
            },
            _ => Err(()),
        }
    }

    fn decode_classified(&mut self, opcode: u8) -> Result<(), ()> {
        let base = (opcode & 0x1f) | 0x20;
        self.local &= matches!(base, 0x21..=0x25 | 0x2c | 0x2d);
        match base {
            // Operands without an address: an array constant, whose values
            // follow the tokens, and `#REF!` for a deleted cell or area.
            // PtgElf* and PtgSxName (0x18) stay refused, because the first
            // hold label positions a scan would miss and the second only
            // occurs in PivotTables; PtgExp and PtgTbl are no expression.
            0x20 | 0x2a | 0x2b if self.scan == ReferenceScan::Workbook => {
                self.skip(match base {
                    0x20 => 7,
                    0x2a => 4,
                    _ => 8,
                })?;
                self.push_text("_")
            },
            0x20 if !self.extra.is_empty() => {
                self.skip(7)?;
                let text = crate::formula_expr::take_array(&mut self.extra).ok_or(())?;
                self.push_text(&text)
            },
            0x2a | 0x2b if self.pending => {
                self.skip(if base == 0x2a { 4 } else { 8 })?;
                self.push_text("#REF!")
            },
            0x28 if self.scan == ReferenceScan::Workbook => self.skip(6),
            0x21 => {
                let index = self.u16()?;
                let metadata = function_metadata(index).ok_or(())?;
                self.local &= !metadata.macro_only;
                self.function(metadata.name, metadata.fixed_arity().ok_or(())?)
            },
            0x22 => {
                let args = self.byte()? as usize;
                let raw_index = self.u16()?;
                if raw_index == 255 {
                    self.local = false;
                    return self.external_function(args);
                }
                const COMMAND_EQUIVALENT_BIT: u16 = 0x8000;
                let index = raw_index & !COMMAND_EQUIVALENT_BIT;
                if raw_index & COMMAND_EQUIVALENT_BIT != 0 {
                    self.local = false;
                    let name = command_function_name(index).ok_or(())?;
                    return self.function(name, args);
                }
                self.indirect |= index == 148;
                let metadata = function_metadata(index).ok_or(())?;
                self.local &= !metadata.macro_only;
                if !metadata.accepts_arity(args) {
                    return Err(());
                }
                self.function(metadata.name, args)
            },
            0x23 if self.scan == ReferenceScan::Workbook => {
                self.indirect = true;
                self.u32()?;
                self.name_x_operands.try_reserve(1).map_err(|_| ())?;
                self.name_x_operands.push(self.operands.len());
                self.push_text("_")
            },
            0x23 => {
                let index = self.u32()?;
                let name = self
                    .context
                    .and_then(|context| context.defined_name(index))
                    .ok_or(())?;
                if self.local && !name.kind.function {
                    self.first_name = std::num::NonZeroU32::new(index);
                }
                self.local = false;
                if name.kind.function {
                    self.name_x_operands.try_reserve(1).map_err(|_| ())?;
                    self.name_x_operands.push(self.operands.len());
                    let bare = name.spelling.strip_prefix("_xlfn.").ok_or(())?;
                    return self.push_text(bare.strip_prefix("_xlws.").unwrap_or(bare));
                }
                self.push_text(&name.spelling)
            },
            0x24 => {
                let row_offset = self.pos;
                let row = self.u16()?;
                let column_offset = self.pos;
                let col = self.u16()?;
                if self.scan != ReferenceScan::Render {
                    self.references.try_reserve(1).map_err(|_error| ())?;
                    self.references.push(FormulaReferenceSpan::Cell {
                        row: row_offset,
                        column: column_offset,
                    });
                }
                let first = resolve_shared_reference(row, col, self.shared_origin)?;
                self.push_reference("", first, None)
            },
            0x25 => {
                let first_row_offset = self.pos;
                let first_row = self.u16()?;
                let last_row_offset = self.pos;
                let last_row = self.u16()?;
                let first_column_offset = self.pos;
                let first_col = self.u16()?;
                let last_column_offset = self.pos;
                let last_col = self.u16()?;
                if self.scan != ReferenceScan::Render {
                    self.references.try_reserve(1).map_err(|_error| ())?;
                    self.references.push(FormulaReferenceSpan::Area {
                        first_row: first_row_offset,
                        last_row: last_row_offset,
                        first_column: first_column_offset,
                        last_column: last_column_offset,
                    });
                }
                let first = resolve_shared_reference(first_row, first_col, self.shared_origin)?;
                let last = resolve_shared_reference(last_row, last_col, self.shared_origin)?;
                self.push_reference("", first, Some(last))
            },
            // Memory tokens carry evaluator bookkeeping and do not contribute
            // an expression operand.
            0x26 | 0x27 => self.skip(6),
            0x29 => self.skip(2),
            0x2c => {
                if self.scan == ReferenceScan::Workbook {
                    self.references_relative
                        .try_reserve(1)
                        .map_err(|_error| ())?;
                    self.references_relative.push(FormulaReferenceSpan::Cell {
                        row: self.pos,
                        column: self.pos + 2,
                    });
                }
                let row = self.u16()?;
                let col = self.u16()?;
                let origin = self.shared_origin.ok_or(())?;
                let first = resolve_shared_reference(row, col, Some(origin))?;
                self.push_reference("", first, None)
            },
            0x2d => {
                if self.scan == ReferenceScan::Workbook {
                    self.references_relative
                        .try_reserve(1)
                        .map_err(|_error| ())?;
                    self.references_relative.push(FormulaReferenceSpan::Area {
                        first_row: self.pos,
                        last_row: self.pos + 2,
                        first_column: self.pos + 4,
                        last_column: self.pos + 6,
                    });
                }
                let first_row = self.u16()?;
                let last_row = self.u16()?;
                let first_col = self.u16()?;
                let last_col = self.u16()?;
                let origin = self.shared_origin.ok_or(())?;
                let first = resolve_shared_reference(first_row, first_col, Some(origin))?;
                let last = resolve_shared_reference(last_row, last_col, Some(origin))?;
                self.push_reference("", first, Some(last))
            },
            0x39 if self.scan == ReferenceScan::Workbook => {
                self.indirect = true;
                self.u16()?;
                self.u16()?;
                if self.u16()? != 0 {
                    return Err(());
                }
                self.name_x_operands.try_reserve(1).map_err(|_error| ())?;
                self.name_x_operands.push(self.operands.len());
                self.push_text("_")
            },
            0x3a..=0x3d if self.scan == ReferenceScan::Workbook => self.locate_3d(base),
            0x39 => {
                let extern_sheet = self.u16()?;
                let name_index = self.u16()?;
                if self.u16()? != 0 {
                    return Err(());
                }
                let name = self
                    .context
                    .and_then(|context| context.name_x(extern_sheet, name_index))
                    .ok_or(())?;
                self.name_x_operands.try_reserve(1).map_err(|_error| ())?;
                self.name_x_operands.push(self.operands.len());
                self.push_text(&name)
            },
            0x3a => {
                let extern_sheet = self.u16()?;
                let row = self.u16()?;
                let col = self.u16()?;
                let first = resolve_shared_reference(row, col, self.shared_origin)?;
                let prefix = self.sheet_prefix(extern_sheet)?;
                self.push_reference(&prefix, first, None)
            },
            0x3b => {
                let extern_sheet = self.u16()?;
                let first_row = self.u16()?;
                let last_row = self.u16()?;
                let first_col = self.u16()?;
                let last_col = self.u16()?;
                let first = resolve_shared_reference(first_row, first_col, self.shared_origin)?;
                let last = resolve_shared_reference(last_row, last_col, self.shared_origin)?;
                let prefix = self.sheet_prefix(extern_sheet)?;
                self.push_reference(&prefix, first, Some(last))
            },
            0x3c => {
                let extern_sheet = self.u16()?;
                self.skip(4)?;
                let prefix = self.sheet_prefix(extern_sheet)?;
                self.push_rendered(format_args!("{prefix}#REF!"))
            },
            0x3d => {
                let extern_sheet = self.u16()?;
                self.skip(8)?;
                let prefix = self.sheet_prefix(extern_sheet)?;
                self.push_rendered(format_args!("{prefix}#REF!"))
            },
            _ => Err(()),
        }
    }

    fn sheet_prefix(&self, extern_sheet: u16) -> Result<String, ()> {
        self.context
            .and_then(|context| context.sheet_prefix(extern_sheet))
            .ok_or(())
    }

    /// Records one 3-D reference token (`base` 0x3A–0x3D) without a context.
    fn locate_3d(&mut self, base: u8) -> Result<(), ()> {
        let extern_sheet = self.u16()?;
        let reference = match base {
            0x3a => {
                let row = self.pos;
                self.skip(2)?;
                let column = self.pos;
                self.skip(2)?;
                Some(FormulaReferenceSpan::Cell { row, column })
            },
            0x3b => {
                let first_row = self.pos;
                let last_row = first_row + 2;
                let first_column = first_row + 4;
                let last_column = first_row + 6;
                self.skip(8)?;
                Some(FormulaReferenceSpan::Area {
                    first_row,
                    last_row,
                    first_column,
                    last_column,
                })
            },
            0x3c => {
                self.skip(4)?;
                None
            },
            _ => {
                self.skip(8)?;
                None
            },
        };
        self.references_3d.try_reserve(1).map_err(|_error| ())?;
        self.references_3d.push(Formula3dSpan {
            extern_sheet,
            reference,
        });
        self.push_text("_")
    }

    fn attribute(&mut self) -> Result<(), ()> {
        let options = self.byte()?;
        let data = self.u16()? as usize;
        if options & 0x04 != 0 {
            self.skip((data + 1).checked_mul(2).ok_or(())?)?;
        }
        if options & 0x10 != 0 {
            return self.function("SUM", 1);
        }
        // Optimized control-flow, volatility, and whitespace attributes are
        // rendering hints rather than formula operands.
        if options & !0x4f == 0 {
            Ok(())
        } else {
            Err(())
        }
    }

    /// `(left operator right)` from the top two operands.
    fn binary(&mut self, op: BinaryOp) -> Result<(), ()> {
        // These operators need the writer to verify both operands are references.
        if matches!(op, BinaryOp::Range | BinaryOp::Union | BinaryOp::Intersect) {
            self.local = false;
        }
        let operator = op.text();
        // The result occupies the left operand's slot. Neither input
        // remains a callable external name after the operation.
        let index = self.operands.len().checked_sub(2).ok_or(())?;
        self.name_x_operands.retain(|operand| *operand < index);
        let right = self.operands.pop().ok_or(())?;
        let left = self.operands.last_mut().ok_or(())?;
        let additional = operator.len().checked_add(2).ok_or(())?;
        reserve_operand_text(&mut self.text, self.base, additional)?;
        if self.project {
            left.binary(&right, op, &self.text);
        }
        self.text.insert_str(right.start, operator);
        self.text.insert(left.start, '(');
        self.text.push(')');
        Ok(())
    }

    fn function(&mut self, name: &str, count: usize) -> Result<(), ()> {
        if self.operands.len() < count {
            return Err(());
        }
        let start = self.operands.len() - count;
        self.name_x_operands.retain(|operand| *operand < start);
        self.call(start, Some(name))
    }

    fn external_function(&mut self, count: usize) -> Result<(), ()> {
        if count == 0 || self.operands.len() < count {
            return Err(());
        }
        let start = self.operands.len() - count;
        if !self.name_x_operands.contains(&start) {
            return Err(());
        }
        self.name_x_operands.retain(|operand| *operand < start);
        self.call(start, None)
    }

    /// Replaces the operands from index `start` up with a call: `name(a,b)`,
    /// or with no `name` a call of the first of them on the rest.
    fn call(&mut self, start: usize, name: Option<&str>) -> Result<(), ()> {
        let from = self
            .operands
            .get(start)
            .map_or(self.text.len(), |operand| operand.start);
        let arguments = self.operands.len() - start - usize::from(name.is_none());
        let additional = name
            .map_or(0, str::len)
            .checked_add(2)
            .and_then(|length| length.checked_add(arguments.saturating_sub(1)))
            .ok_or(())?;
        reserve_operand_text(&mut self.text, self.base, additional)?;
        let mut scratch = std::mem::take(&mut self.scratch);
        scratch.clear();
        scratch
            .try_reserve(self.text.len() - from)
            .map_err(|_error| ())?;
        scratch.push_str(&self.text[from..]);
        self.text.truncate(from);
        let bounds = &self.operands[start..];
        let piece = |index: usize| {
            let first = bounds[index].start - from;
            let last = bounds
                .get(index + 1)
                .map_or(scratch.len(), |end| end.start - from);
            &scratch[first..last]
        };
        let mut index = 0;
        match name {
            Some(name) => self.text.push_str(name),
            None => {
                self.text.push_str(piece(0));
                index = 1;
            },
        }
        self.text.push('(');
        let mut inner = (self.project && bounds[index..].iter().any(Operand::changed)).then(|| {
            let mut text =
                String::with_capacity(self.text.len() - from + scratch.len() + arguments);
            text.push_str(&self.text[from..]);
            text
        });
        for (argument, operand) in bounds.iter().enumerate().skip(index) {
            if argument != index {
                self.text.push(',');
            }
            self.text.push_str(piece(argument));
            if let Some(text) = &mut inner {
                if argument != index {
                    text.push(',');
                }
                text.push_str(operand.argument(piece(argument)));
            }
        }
        self.text.push(')');
        self.scratch = scratch;
        self.operands.truncate(start);
        self.push_tail(match inner {
            Some(mut text) => {
                text.push(')');
                Operand::formatted(from, text)
            },
            None => Operand::atom(from),
        })
    }

    /// A `PtgStr` constant, quoted with its quotes doubled.
    fn formula_string(&mut self) -> Result<(), ()> {
        let count = self.byte()? as usize;
        let flags = self.byte()?;
        if flags & !0x01 != 0 {
            return Err(());
        }
        let start = self.open_operand()?;
        let bytes = if flags & 0x01 == 0 {
            self.take(count)?
        } else {
            self.take(count.checked_mul(2).ok_or(())?)?
        };
        let mut sink = self.sink();
        fmt::Write::write_char(&mut sink, '"').map_err(|_error| ())?;
        if flags & 0x01 == 0 {
            for &byte in bytes {
                write_quoted_char(&mut sink, char::from(byte))?;
            }
        } else {
            for result in char::decode_utf16(
                bytes
                    .as_chunks::<2>()
                    .0
                    .iter()
                    .map(|pair| u16::from_le_bytes([pair[0], pair[1]])),
            ) {
                write_quoted_char(&mut sink, result.map_err(|_error| ())?)?;
            }
        }
        fmt::Write::write_char(&mut sink, '"').map_err(|_error| ())?;
        self.operands.push(Operand::atom(start));
        Ok(())
    }

    fn byte(&mut self) -> Result<u8, ()> {
        let byte = *self.data.get(self.pos).ok_or(())?;
        self.pos += 1;
        Ok(byte)
    }

    fn u16(&mut self) -> Result<u16, ()> {
        let bytes = self.take(2)?;
        Ok(u16::from_le_bytes([bytes[0], bytes[1]]))
    }

    fn u32(&mut self) -> Result<u32, ()> {
        let bytes = self.take(4)?;
        Ok(u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
    }

    fn f64(&mut self) -> Result<f64, ()> {
        let bytes = self.take(8)?;
        let mut value = [0; 8];
        value.copy_from_slice(bytes);
        Ok(f64::from_le_bytes(value))
    }

    fn skip(&mut self, count: usize) -> Result<(), ()> {
        self.take(count).map(|_| ())
    }

    fn take(&mut self, count: usize) -> Result<&'a [u8], ()> {
        let end = self.pos.checked_add(count).ok_or(())?;
        let bytes = self.data.get(self.pos..end).ok_or(())?;
        self.pos = end;
        Ok(bytes)
    }
}

/// Writes one character of a quoted string constant, doubling a quote.
fn write_quoted_char(out: &mut impl fmt::Write, character: char) -> Result<(), ()> {
    if character == '"' {
        out.write_str("\"\"")
    } else {
        out.write_char(character)
    }
    .map_err(|_error| ())
}

pub(crate) fn resolve_shared_reference(
    row: u16,
    column_flags: u16,
    origin: Option<(u16, u16)>,
) -> Result<(u16, u16), ()> {
    let Some((origin_row, origin_column)) = origin else {
        return Ok((row, column_flags));
    };
    let row_relative = column_flags & 0x8000 != 0;
    let column_relative = column_flags & 0x4000 != 0;
    let resolved_row = if row_relative {
        origin_row.wrapping_add_signed(crate::utils::wrap_u16_to_i16(row))
    } else {
        row
    };
    let raw_column = column_flags & 0x00ff;
    let resolved_column = if column_relative {
        let offset = crate::utils::wrap_u8_to_i8(raw_column as u8);
        origin_column.wrapping_add_signed(i16::from(offset)) & 0x00ff
    } else {
        raw_column
    };
    Ok((resolved_row, resolved_column | (column_flags & 0xc000)))
}

/// Writes one A1 cell reference, `$` marking its absolute parts.
fn write_cell_reference(out: &mut impl fmt::Write, row: u16, column_flags: u16) -> Result<(), ()> {
    let column = usize::from(column_flags & 0x3fff);
    if column > 255 {
        return Err(());
    }
    let row_relative = column_flags & 0x8000 != 0;
    let column_relative = column_flags & 0x4000 != 0;
    // At most `$`, two letters, `$` and five digits.
    let mut reference = [0u8; 9];
    let mut length = 0;
    let mut put = |byte: u8| {
        reference[length] = byte;
        length += 1;
    };
    if !column_relative {
        put(b'$');
    }
    if column >= 26 {
        put(b'A' + crate::utils::truncate_usize_to_u8(column / 26 - 1));
    }
    put(b'A' + crate::utils::truncate_usize_to_u8(column % 26));
    if !row_relative {
        put(b'$');
    }
    let number = u32::from(row) + 1;
    let mut divisor = 10_000;
    while divisor > 1 && number < divisor {
        divisor /= 10;
    }
    while divisor > 0 {
        put(b'0' + u8::try_from(number / divisor % 10).unwrap_or(0));
        divisor /= 10;
    }
    let reference = std::str::from_utf8(&reference[..length]).map_err(|_error| ())?;
    out.write_str(reference).map_err(|_error| ())
}

include!("formula_function_metadata.rs");

/// Return the exact fixed arity of a built-in BIFF function, or `None` for
/// variable-arity and unknown functions.
pub(crate) fn fixed_function_arity(index: u16) -> Option<usize> {
    function_metadata(index)?.fixed_arity()
}

#[cfg(test)]
mod tests {
    use super::{
        FormulaContext, FormulaReferenceSpan, MAX_FORMULA_STACK_ENTRIES, MAX_FORMULA_TOKEN_BYTES,
        formula_2d_reference_spans, formula_is_reference_free, ptg_exp_anchor, render_formula,
        render_shared_formula,
    };

    #[test]
    fn rendering_cell_text_does_not_collect_edit_offsets() {
        let tokens = [0x24, 5, 0, 2, 0];
        let mut decoder = super::FormulaDecoder::new(&tokens, None, None);
        decoder.decode().unwrap();
        assert!(decoder.references.is_empty());
        assert_eq!(formula_2d_reference_spans(&tokens).unwrap().len(), 1);
    }

    #[test]
    fn shared_numeric_text_matches_uncached_rendering_across_cells() {
        let mut cache = super::NumberText::default();
        for (row, value) in (0..).zip([18.8176, 18.8176, -0.0, 0.0, f64::MIN_POSITIVE]) {
            let mut tokens = vec![0x2c, 0, 0, 0, 0xc0, 0x1f];
            tokens.extend(value.to_le_bytes());
            tokens.push(0x03);
            let cached = super::render_shared_with_numbers(&tokens, None, row, 0, Some(&mut cache));
            let expected = render_shared_formula(&tokens, None, row, 0).unwrap();
            assert_eq!(cached.as_deref(), Some(expected.as_str()));
            assert_eq!(cache.bits, Some(value.to_bits()));
        }
    }

    #[test]
    fn reference_free_certification_rejects_coordinate_tokens() {
        assert!(formula_is_reference_free(&[0x1e, 1, 0]));
        assert!(formula_is_reference_free(&[0x1e, 1, 0, 0x1e, 2, 0, 0x03,]));
        assert!(!formula_is_reference_free(&[0x24, 0, 0, 0, 0]));
        assert!(!formula_is_reference_free(&[0x25, 0, 0, 1, 0, 0, 0, 1, 0]));
        assert!(!formula_is_reference_free(&[0xff]));
    }

    #[test]
    fn ordinary_reference_certification_returns_exact_wire_fields() {
        let tokens = [
            0x24, 2, 0, 1, 0xc0, 0x25, 4, 0, 8, 0, 2, 0x40, 3, 0x80, 0x10,
        ];
        assert_eq!(
            formula_2d_reference_spans(&tokens),
            Some(vec![
                FormulaReferenceSpan::Cell { row: 1, column: 3 },
                FormulaReferenceSpan::Area {
                    first_row: 6,
                    last_row: 8,
                    first_column: 10,
                    last_column: 12,
                },
            ])
        );
        assert!(formula_2d_reference_spans(&[0x3a, 0, 0, 0, 0, 0, 0]).is_none());
    }

    #[test]
    fn renders_constants_operators_and_references() {
        let tokens = [
            0x24, 0x00, 0x00, 0x00, 0xc0, // A1
            0x24, 0x00, 0x00, 0x01, 0xc0, // B1
            0x1e, 0x02, 0x00, // 2
            0x05, // multiply
            0x03, // add
        ];
        assert_eq!(
            render_formula(&tokens, None).as_deref(),
            Some("=(A1+(B1*2))")
        );
    }

    #[test]
    fn renders_long_operator_chains_in_token_order() {
        let reference = [0x24, 0x00, 0x00, 0x00, 0xc0]; // A1
        let mut tokens = reference.to_vec();
        for _ in 0..3 {
            tokens.extend_from_slice(&reference);
            tokens.push(0x03);
        }
        assert_eq!(
            render_formula(&tokens, None).as_deref(),
            Some("=(((A1+A1)+A1)+A1)")
        );
        let mut tokens = reference.to_vec();
        for _ in 0..5_000 {
            tokens.extend_from_slice(&reference);
            tokens.push(0x03);
        }
        let rendered = render_formula(&tokens, None).unwrap();
        assert_eq!(rendered.len(), 1 + 2 + 5_000 * 5);
        assert!(rendered.starts_with("=((((") && rendered.ends_with("+A1)+A1)"));
    }

    #[test]
    fn renders_absolute_area_and_optimized_sum() {
        let tokens = [
            0x25, 0x00, 0x00, 0x09, 0x00, 0x00, 0x00, 0x02, 0x00, // $A$1:$C$10
            0x19, 0x10, 0x00, 0x00,
        ];
        assert_eq!(
            render_formula(&tokens, None).as_deref(),
            Some("=SUM($A$1:$C$10)")
        );
    }

    #[test]
    fn renders_unicode_strings_and_variable_functions() {
        let tokens = [
            0x17, 0x02, 0x01, 0x60, 0x4f, 0x7d, 0x59, // "你好"
            0x1e, 0x02, 0x00, // 2
            0x42, 0x02, 0x50, 0x01, // CONCATENATE, two arguments
        ];
        assert_eq!(
            render_formula(&tokens, None).as_deref(),
            Some("=CONCATENATE(\"你好\",2)")
        );
    }

    #[test]
    fn rejects_workbook_dependent_and_malformed_tokens() {
        assert_eq!(render_formula(&[0x3a, 0, 0, 0, 0, 0, 0], None), None);
        assert_eq!(render_formula(&[0x1f, 0, 0], None), None);
        assert_eq!(render_formula(&[0x1e, 1, 0, 0x1e, 2, 0], None), None);
    }

    #[test]
    fn rejects_oversized_token_streams_and_operand_stacks() {
        let oversized = vec![0x16; MAX_FORMULA_TOKEN_BYTES + 1];
        assert_eq!(render_formula(&oversized, None), None);

        let too_many_operands = vec![0x16; MAX_FORMULA_STACK_ENTRIES + 1];
        assert_eq!(render_formula(&too_many_operands, None), None);
    }

    #[test]
    fn decodes_surrogate_pairs_without_allocating_a_unit_buffer() {
        let tokens = [0x17, 0x02, 0x01, 0x3d, 0xd8, 0x00, 0xde];
        assert_eq!(render_formula(&tokens, None).as_deref(), Some("=\"😀\""));
    }

    #[test]
    fn renders_internal_3d_references_from_workbook_context() {
        let mut context = FormulaContext::default();
        context.add_sup_book(&[2, 0, 0x01, 0x04]);
        context
            .add_extern_sheet(&[
                2, 0, // cXTI
                0, 0, 0, 0, 0, 0, // Sheet One
                0, 0, 0, 0, 1, 0, // Sheet One:O'Brien
            ])
            .unwrap();
        context.set_sheet_names(vec!["Sheet One".to_string(), "O'Brien".to_string()]);

        let reference = [0x5a, 0, 0, 2, 0, 1, 0xc0];
        assert_eq!(
            render_formula(&reference, Some(&context)).as_deref(),
            Some("='Sheet One'!B3")
        );

        let area = [
            0x3b, 1, 0, 0, 0, 2, 0, 0, 0, 1, 0, // $A$1:$B$3
        ];
        assert_eq!(
            render_formula(&area, Some(&context)).as_deref(),
            Some("='Sheet One:O''Brien'!$A$1:$B$3")
        );
    }

    #[test]
    fn renders_deleted_internal_3d_references() {
        let mut context = FormulaContext::default();
        context.add_sup_book(&[2, 0, 0x01, 0x04]);
        context.add_extern_sheet(&[1, 0, 0, 0, 0, 0, 0, 0]).unwrap();
        context.set_sheet_names(vec!["Sheet1".to_string()]);

        assert_eq!(
            render_formula(&[0x3c, 0, 0, 0, 0, 0, 0], Some(&context)).as_deref(),
            Some("='Sheet1'!#REF!")
        );
        assert_eq!(
            render_formula(&[0x3d, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0], Some(&context)).as_deref(),
            Some("='Sheet1'!#REF!")
        );
    }

    #[test]
    fn renders_one_based_internal_name_without_expanding_it() {
        let mut context = FormulaContext::default();
        context.set_scoped_defined_names(vec![
            None,
            Some(litchi_sheet::names::NameBinding::new(
                1,
                litchi_sheet::names::NameScope::Workbook,
                None,
                "TaxRate".into(),
            )),
        ]);
        assert_eq!(
            render_formula(&[0x23, 2, 0, 0, 0], Some(&context)).as_deref(),
            Some("=TaxRate")
        );
        assert_eq!(render_formula(&[0x23, 1, 0, 0, 0], Some(&context)), None);
        assert_eq!(render_formula(&[0x23, 3, 0, 0, 0], Some(&context)), None);
        assert_eq!(render_formula(&[0x23, 0, 0, 0, 0], Some(&context)), None);
    }

    #[test]
    fn rejects_external_or_malformed_sheet_context() {
        let mut context = FormulaContext::default();
        context.add_sup_book(&[1, 0, 1, 0, 0]);
        context.add_extern_sheet(&[1, 0, 0, 0, 0, 0, 0, 0]).unwrap();
        context.set_sheet_names(vec!["Sheet1".to_string()]);
        assert_eq!(
            render_formula(&[0x3a, 0, 0, 0, 0, 0, 0], Some(&context)),
            None
        );
        assert!(context.add_extern_sheet(&[2, 0, 0, 0]).is_err());
    }

    #[test]
    fn repeated_numeric_operands_keep_their_exact_spelling() {
        for (a, b) in [
            (18.82f64, 18.82),
            (0.0, -0.0),
            (f64::MIN_POSITIVE, f64::MIN_POSITIVE),
        ] {
            let mut tokens = vec![0x1f];
            tokens.extend(a.to_le_bytes());
            tokens.push(0x1f);
            tokens.extend(b.to_le_bytes());
            tokens.push(0x03);
            assert_eq!(render_formula(&tokens, None), Some(format!("=({a}+{b})")));
        }
    }

    #[test]
    fn renders_shared_relative_references_at_each_origin() {
        let tokens = [
            0x4c, 0xff, 0xff, 0xff, 0xc0, // previous row/column
            0x1e, 0x02, 0x00, 0x05, // * 2
        ];
        assert_eq!(
            render_shared_formula(&tokens, None, 5, 3).as_deref(),
            Some("=(C5*2)")
        );
        assert_eq!(
            render_shared_formula(&tokens, None, 6, 4).as_deref(),
            Some("=(D6*2)")
        );
        assert_eq!(ptg_exp_anchor(&[0x01, 5, 0, 3, 0]), Some((5, 3)));
        assert_eq!(ptg_exp_anchor(&[0x01, 5, 0]), None);
    }

    fn push_biff_unicode(data: &mut Vec<u8>, value: &str) {
        let units = value.encode_utf16().collect::<Vec<_>>();
        data.extend_from_slice(&(units.len() as u16).to_le_bytes());
        let compressed = units.iter().all(|unit| *unit <= 0xff);
        data.push(u8::from(!compressed));
        for unit in units {
            if compressed {
                data.push(unit as u8);
            } else {
                data.extend_from_slice(&unit.to_le_bytes());
            }
        }
    }

    #[test]
    fn renders_inert_external_workbook_cell_and_sheet_range_references() {
        let mut sup_book = 2u16.to_le_bytes().to_vec();
        push_biff_unicode(&mut sup_book, "\u{1}\u{1}C\u{3}Book.xls");
        push_biff_unicode(&mut sup_book, "Data One");
        push_biff_unicode(&mut sup_book, "Data Two");
        let mut context = FormulaContext::default();
        context.add_sup_book(&sup_book);
        context
            .add_extern_sheet(&[2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0])
            .unwrap();

        assert_eq!(
            render_formula(&[0x3a, 0, 0, 0, 0, 0, 0], Some(&context)).as_deref(),
            Some("='[C:\\Book.xls]Data One'!$A$1")
        );
        assert_eq!(
            render_formula(&[0x3b, 1, 0, 0, 0, 1, 0, 0, 0, 1, 0], Some(&context)).as_deref(),
            Some("='[C:\\Book.xls]Data One:Data Two'!$A$1:$B$2")
        );
    }

    #[test]
    fn malformed_or_add_in_sup_books_remain_lossless_and_unrendered() {
        let mut malformed = 1u16.to_le_bytes().to_vec();
        malformed.extend_from_slice(&[1, 0, 0x80, b'X']);
        let mut context = FormulaContext::default();
        context.add_sup_book(&malformed);
        context.add_sup_book(&[1, 0, 1, 0x3a]);
        context
            .add_extern_sheet(&[2, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0xff, 0xff, 0xff, 0xff])
            .unwrap();
        assert_eq!(
            render_formula(&[0x3a, 0, 0, 0, 0, 0, 0], Some(&context)),
            None
        );
        assert_eq!(
            render_formula(&[0x3a, 1, 0, 0, 0, 0, 0], Some(&context)),
            None
        );
    }

    #[test]
    fn renders_external_and_internal_name_x_tokens_by_contextual_index() {
        let mut external = FormulaContext::default();
        external.add_sup_book(&[1, 0, 1, 0x3a]);
        external
            .add_extern_sheet(&[1, 0, 0, 0, 0xfe, 0xff, 0xfe, 0xff])
            .unwrap();
        external.external_names = vec![vec!["ISODD".to_string(), "RemoteName".to_string()]];
        assert_eq!(
            render_formula(&[0x59, 0, 0, 2, 0, 0, 0], Some(&external)).as_deref(),
            Some("=RemoteName")
        );

        let mut internal = FormulaContext::default();
        internal.add_sup_book(&[1, 0, 1, 4]);
        internal
            .add_extern_sheet(&[1, 0, 0, 0, 0xfe, 0xff, 0xfe, 0xff])
            .unwrap();
        internal.set_sheet_names(vec!["Data One".to_string()]);
        internal.set_scoped_defined_names(vec![Some(litchi_sheet::names::NameBinding::new(
            0,
            litchi_sheet::names::NameScope::Sheet(0),
            None,
            "LocalRate".into(),
        ))]);
        assert_eq!(
            render_formula(&[0x39, 0, 0, 1, 0, 0, 0], Some(&internal)).as_deref(),
            Some("='Data One'!LocalRate")
        );
    }

    #[test]
    fn rejects_invalid_name_x_indices_and_reserved_field() {
        let mut context = FormulaContext::default();
        context.add_sup_book(&[1, 0, 1, 0x3a]);
        context
            .add_extern_sheet(&[1, 0, 0, 0, 0xfe, 0xff, 0xfe, 0xff])
            .unwrap();
        context.external_names = vec![vec!["Fn".to_string()]];
        for tokens in [
            [0x39, 0, 0, 0, 0, 0, 0],
            [0x39, 0, 0, 2, 0, 0, 0],
            [0x39, 0, 0, 1, 0, 1, 0],
        ] {
            assert_eq!(render_formula(&tokens, Some(&context)), None);
        }
    }

    #[test]
    fn renders_inert_add_in_functions_from_name_x_and_func_var() {
        let mut context = FormulaContext::default();
        context.add_sup_book(&[1, 0, 1, 0x3a]);
        context
            .add_extern_sheet(&[1, 0, 0, 0, 0xfe, 0xff, 0xfe, 0xff])
            .unwrap();
        context.external_names = vec![vec!["ISODD".to_string()]];

        assert_eq!(
            render_formula(
                &[
                    0x39, 0, 0, 1, 0, 0, 0, // NameX ISODD
                    0x1e, 3, 0, // integer 3
                    0x42, 2, 0xff, 0, // external FuncVar with two operands
                ],
                Some(&context),
            )
            .as_deref(),
            Some("=ISODD(3)")
        );
        assert_eq!(
            render_formula(
                &[
                    0x39, 0, 0, 1, 0, 0, 0, // NameX ISODD
                    0x42, 1, 0xff, 0, // external FuncVar with no call arguments
                ],
                Some(&context),
            )
            .as_deref(),
            Some("=ISODD()")
        );
    }

    #[test]
    fn rejects_external_func_var_without_leading_name_x() {
        assert_eq!(render_formula(&[0x1e, 3, 0, 0x42, 1, 0xff, 0], None), None);
        assert_eq!(render_formula(&[0x42, 0, 0xff, 0], None), None);
    }

    #[test]
    fn renders_complete_biff_builtin_metadata_and_checks_arity() {
        assert_eq!(
            render_formula(&[0x1e, 0, 0, 0x41, 15, 0], None).as_deref(),
            Some("=SIN(0)")
        );
        assert_eq!(
            render_formula(&[0x1e, 2, 0, 0x1e, 8, 0, 0x41, 0x51, 0x01], None,).as_deref(),
            Some("=POWER(2,8)")
        );
        assert_eq!(
            render_formula(&[0x1e, 2, 0, 0x1e, 8, 0, 0x42, 2, 0xe3, 0], None,).as_deref(),
            Some("=MEDIAN(2,8)")
        );
        assert_eq!(
            render_formula(&[0x1e, 1, 0, 0x1e, 2, 0, 0x42, 2, 102, 0], None),
            None
        );
    }

    #[test]
    fn renders_command_equivalents_as_inert_text_only() {
        assert_eq!(
            render_formula(&[0x42, 0, 0, 0x80], None).as_deref(),
            Some("=BEEP()")
        );
        assert_eq!(render_formula(&[0x42, 0, 0x29, 0x83], None), None);
    }
}
