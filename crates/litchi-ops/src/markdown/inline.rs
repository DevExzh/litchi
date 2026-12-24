//! Inline semantics shared across Markdown projections: embedded
//! images, note references and note definitions.
//!
//! By default an image is written `![alt](<data URI> "title")` with its bytes as a
//! base64 `data:` URI. An image whose bytes cannot be read or have no
//! portable MIME type is written as its alternative-text placeholder
//! `![alt]`. A note reference is written `[^label]` where it stands, and its
//! definition `[^label]: text` after the document body, as `CommonMark`
//! extensions with footnotes (GitHub Flavored Markdown, Pandoc) read them.

use base64::{Engine as _, engine::general_purpose::STANDARD as BASE64};
use litchi_markdown::escape;
use std::{
    cell::{Cell, RefCell},
    collections::HashMap,
    hash::{BuildHasher as _, RandomState},
    rc::Rc,
};

fn write_alt(output: &mut String, alt: &str) {
    let mut separator = false;
    for line in alt.split(['\r', '\n', '\u{000b}', '\u{2028}', '\u{2029}']) {
        if !line.is_empty() {
            if separator {
                output.push(' ');
            }
            output.push_str(&escape::text(line));
            separator = true;
        }
    }
}

/// An image in the exported document.
#[derive(Clone, Debug)]
pub(super) struct EmbeddedImage<T = Rc<String>> {
    /// The alternative text.
    pub(super) alt: String,
    /// The title, when the source names the image.
    pub(super) title: Option<String>,
    /// A data URI or resource path, or `None` for the alternative-text placeholder.
    source: Option<T>,
}

impl<T> EmbeddedImage<T> {
    /// The alternative-text placeholder of an image whose bytes are not
    /// available.
    #[cfg(any(feature = "doc", feature = "docx", feature = "ods"))]
    pub(super) fn placeholder(alt: String) -> Self {
        Self {
            alt,
            title: None,
            source: None,
        }
    }
}

#[cfg(any(
    test,
    feature = "doc",
    feature = "docx",
    feature = "rtf",
    feature = "odt",
    feature = "pages",
    presentation_view,
    workbook_view
))]
impl EmbeddedImage {
    /// Append the image's Markdown to `output`.
    pub(super) fn write(&self, output: &mut String) {
        write_image(
            output,
            &self.alt,
            self.title.as_deref(),
            self.source.as_ref().map(|s| ImageTarget::Uri(s)),
        );
    }
}

impl<T> EmbeddedImage<T> {
    #[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
    /// Whether the image is its alternative-text placeholder.
    pub(super) fn is_placeholder(&self) -> bool {
        self.source.is_none()
    }

    #[cfg(any(feature = "doc", feature = "docx"))]
    pub(super) fn is_empty(&self) -> bool {
        self.is_placeholder() && self.alt.trim().is_empty()
    }
}

enum ImageTarget<'a> {
    Uri(&'a str),
    #[cfg(feature = "docx")]
    Inline(&'a str, &'a [u8]),
}

#[inline(never)]
fn write_image(
    output: &mut String,
    alt: &str,
    title: Option<&str>,
    source: Option<ImageTarget<'_>>,
) {
    output.push_str("![");
    write_alt(output, alt);
    output.push(']');
    let Some(source) = source else {
        return;
    };
    output.push_str("(<");
    match source {
        ImageTarget::Uri(uri) => output.push_str(uri),
        #[cfg(feature = "docx")]
        ImageTarget::Inline(mime, bytes) => write_data_uri(output, mime, bytes),
    }
    output.push('>');
    if let Some(title) = title {
        output.push_str(" \"");
        output.push_str(&escape::link_title(title));
        output.push('"');
    }
    output.push(')');
}

#[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
impl EmbeddedImage {
    /// Append the image as an HTML `img` element to `output`, for table
    /// cells written as HTML.
    pub(super) fn write_html(&self, output: &mut String) {
        let Some(data_uri) = &self.source else {
            output.push_str("![");
            escape_html_attribute(output, &self.alt);
            output.push(']');
            return;
        };
        output.push_str("<img src=\"");
        output.push_str(data_uri);
        output.push_str("\" alt=\"");
        escape_html_attribute(output, &self.alt);
        output.push('"');
        if let Some(title) = &self.title {
            output.push_str(" title=\"");
            escape_html_attribute(output, title);
            output.push('"');
        }
        output.push('>');
    }
}

static IMAGE_TYPES: &[(&str, &str)] = &[
    ("png", "image/png"),
    ("jpg", "image/jpeg"),
    ("tiff", "image/tiff"),
    ("gif", "image/gif"),
    ("bmp", "image/bmp"),
    ("svg", "image/svg+xml"),
    ("webp", "image/webp"),
    ("wmf", "image/x-wmf"),
    ("emf", "image/x-emf"),
    ("pict", "image/x-pict"),
    ("jpeg", "image/jpeg"),
    ("tif", "image/tiff"),
    ("pct", "image/x-pict"),
    ("dib", "image/bmp"),
];

/// The bytes one export may spend on images and embedded equations: the bytes it inflates
/// and saves, and each URI or path it writes. Once they are
/// spent, an image is written as its alternative-text placeholder, so a
/// picture referenced many times, or many large pictures, cannot make the
/// export unbounded.
pub(super) struct ImageBudget {
    remaining: Cell<u64>,
    /// Resolved part names span all stories. A failed decode is cached too.
    #[cfg(all(feature = "docx", feature = "markdown-equations"))]
    pub(super) equations: RefCell<HashMap<litchi_opc::PackURI, Option<Rc<str>>>>,
    pub(super) warnings: super::ExportWarnings,
    pub(super) export: Option<super::MarkdownExport>,
    assets: RefCell<Vec<(String, Vec<u8>)>>,
    /// Distinct sources can produce identical files after conversion.
    asset_indices: RefCell<HashMap<u64, usize>>,
    /// The image references already built, by the length and two keyed
    /// hashes of their source bytes.
    uris: RefCell<HashMap<(usize, u64, u64), Rc<String>>>,
    hashers: (RandomState, RandomState),
}

impl ImageBudget {
    /// The budget of one export: the default ceiling of a text conversion's
    /// output.
    pub(super) fn new(export: Option<&super::MarkdownExport>) -> Self {
        Self {
            export: export.copied(),
            ..Self::with_limit(litchi_core::text_output::DEFAULT_MAX_TEXT_OUTPUT_BYTES)
        }
    }

    pub(super) fn into_assets(self) -> Vec<(String, Vec<u8>)> {
        self.assets.into_inner()
    }

    /// A budget of `limit` bytes.
    pub(super) fn with_limit(limit: u64) -> Self {
        Self {
            remaining: Cell::new(limit),
            #[cfg(all(feature = "docx", feature = "markdown-equations"))]
            equations: RefCell::default(),
            warnings: super::ExportWarnings::default(),
            export: None,
            assets: RefCell::default(),
            asset_indices: RefCell::default(),
            uris: RefCell::new(HashMap::new()),
            hashers: (RandomState::new(), RandomState::new()),
        }
    }

    #[cfg(feature = "docx")]
    fn spend_inline(&self, mime: &str, len: usize) -> bool {
        usize::try_from(data_uri_len(mime, len)).is_ok_and(|size| self.spend(size))
    }

    #[cold]
    pub(super) fn exhausted(&self) {
        if !self.warnings.image_limit.replace(true)
            && let Some(warn) = self.export.and_then(|e| e.on_image_limit)
        {
            warn();
        }
    }

    /// Spend `bytes` bytes, if that many remain.
    pub(super) fn spend(&self, bytes: usize) -> bool {
        let bytes = u64::try_from(bytes).unwrap_or(u64::MAX);
        match self.remaining.get().checked_sub(bytes) {
            Some(rest) => {
                self.remaining.set(rest);
                true
            },
            None => {
                self.exhausted();
                false
            },
        }
    }

    #[cfg(any(feature = "doc", all(test, feature = "docx")))]
    /// The image of the stored bytes `source`, of MIME type `mime`, with
    /// `load` making the bytes to embed from them (inflating them, or
    /// adding a file header; it spends what it inflates). Bytes stored once
    /// and referenced again are loaded and encoded once. The image is its
    /// placeholder when `load` gives nothing or the budget is spent.
    pub(super) fn image<'s>(
        &self,
        alt: String,
        title: Option<String>,
        mime: &str,
        source: &'s [u8],
        load: impl FnMut(&Self, &'s [u8]) -> Option<std::borrow::Cow<'s, [u8]>>,
    ) -> EmbeddedImage {
        match self.source(mime, source, load) {
            Some(uri) => EmbeddedImage {
                alt,
                title,
                source: Some(uri),
            },
            None => EmbeddedImage::placeholder(alt),
        }
    }

    /// A part name or BLIP id identifies an immutable resource in one export.
    /// Use the same keyed cache as byte sources, with an impossible slice length.
    /// An empty entry remembers an unavailable or over-budget resource.
    #[cfg(any(
        feature = "pptx",
        feature = "ppt",
        feature = "xls",
        feature = "xlsx",
        feature = "xlsb",
        feature = "docx"
    ))]
    #[inline(never)]
    pub(super) fn cached(
        &self,
        id: &[u8],
        load: &mut dyn FnMut() -> Option<Rc<String>>,
    ) -> Option<Rc<String>> {
        let key = (
            usize::MAX,
            self.hashers.0.hash_one(id),
            self.hashers.1.hash_one(id),
        );
        self.lookup(key, load)
    }

    #[inline(never)]
    fn lookup(
        &self,
        key: (usize, u64, u64),
        load: &mut dyn FnMut() -> Option<Rc<String>>,
    ) -> Option<Rc<String>> {
        if self.remaining.get() == 0 {
            self.exhausted();
            return None;
        }
        if let Some(uri) = self.uris.borrow().get(&key) {
            return (!uri.is_empty() && self.spend(uri.len())).then(|| Rc::clone(uri));
        }
        let uri = load();
        self.uris
            .borrow_mut()
            .insert(key, uri.clone().unwrap_or_default());
        uri
    }

    fn source<'s>(
        &self,
        mime: &str,
        source: &'s [u8],
        mut load: impl FnMut(&Self, &'s [u8]) -> Option<std::borrow::Cow<'s, [u8]>>,
    ) -> Option<Rc<String>> {
        let key = (
            source.len(),
            self.hashers.0.hash_one(source),
            self.hashers.1.hash_one(source),
        );
        self.lookup(key, &mut || {
            let uri = Rc::new(self.reference(mime, load(self, source)?)?);
            self.spend(uri.len()).then_some(uri)
        })
    }

    fn reference(&self, mime: &str, bytes: std::borrow::Cow<'_, [u8]>) -> Option<String> {
        let export = self.export.unwrap_or_default();
        if self.export.is_some() && bytes.is_empty() {
            return None;
        }
        if mime.starts_with("image/x-")
            && let Some(convert) = export.convert_image
            && let Some((kind, data)) = convert(mime, &bytes)
            && !data.is_empty()
            && let Some(uri) =
                self.store(kind, std::borrow::Cow::Owned(data), export.external_images)
        {
            return Some(uri);
        }
        self.store(mime, bytes, export.external_images).or_else(|| {
            self.exhausted();
            None
        })
    }

    fn store(
        &self,
        mime: &str,
        bytes: std::borrow::Cow<'_, [u8]>,
        external: bool,
    ) -> Option<String> {
        if !external {
            return (data_uri_len(mime, bytes.len()) <= self.remaining.get())
                .then(|| data_uri(mime, &bytes));
        }
        let hash = self.hashers.0.hash_one(bytes.as_ref());
        let mut indices = self.asset_indices.borrow_mut();
        let mut assets = self.assets.borrow_mut();
        if let Some(&index) = indices.get(&hash)
            && assets[index].1 == bytes.as_ref()
        {
            return Some(assets[index].0.clone());
        }
        let ext = IMAGE_TYPES
            .iter()
            .find(|(_, kind)| *kind == mime)
            .map_or("bin", |(ext, _)| *ext);
        let path = format!("assets/image{}.{ext}", assets.len() + 1);
        if bytes.len().saturating_add(path.len()) as u64 > self.remaining.get() {
            return None;
        }
        self.spend(bytes.len());
        indices.insert(hash, assets.len());
        assets.push((path.clone(), bytes.into_owned()));
        Some(path)
    }
}

/// The length of the `data:` URI of `len` bytes of MIME type `mime`.
fn data_uri_len(mime: &str, len: usize) -> u64 {
    let encoded = u64::try_from(len.div_ceil(3))
        .unwrap_or(u64::MAX)
        .saturating_mul(4);
    u64::try_from(mime.len())
        .unwrap_or(u64::MAX)
        .saturating_add(13)
        .saturating_add(encoded)
}

/// A base64 `data:` URI of `bytes`, of MIME type `mime`.
fn data_uri(mime: &str, bytes: &[u8]) -> String {
    let mut uri = String::with_capacity(
        mime.len()
            .saturating_add(13)
            .saturating_add(bytes.len().div_ceil(3).saturating_mul(4)),
    );
    write_data_uri(&mut uri, mime, bytes);
    uri
}

fn write_data_uri(uri: &mut String, mime: &str, bytes: &[u8]) {
    uri.push_str("data:");
    uri.push_str(mime);
    uri.push_str(";base64,");
    BASE64.encode_string(bytes, uri);
}

#[cfg(any(
    feature = "rtf",
    feature = "odt",
    feature = "pages",
    presentation_view,
    workbook_view
))]
impl ImageBudget {
    #[cfg(any(
        feature = "rtf",
        feature = "odt",
        feature = "pages",
        feature = "keynote",
        feature = "odp",
        feature = "pptx",
        workbook_view
    ))]
    pub(super) fn picture(&self, hint: &str, data: &[u8], alt: &str) -> Option<EmbeddedImage> {
        self.labeled(self.picture_uri(hint, data), alt)
    }

    pub(super) fn labeled(&self, source: Option<Rc<String>>, alt: &str) -> Option<EmbeddedImage> {
        let alt = if source.is_none() && alt.trim().is_empty() {
            if self.export.is_some_and(|e| e.omit_empty) {
                return None;
            }
            "Image"
        } else {
            alt
        };
        Some(EmbeddedImage {
            source,
            alt: alt.to_owned(),
            title: None,
        })
    }

    /// Resolve only known image types. Never interpolate an arbitrary
    /// package content type into a Markdown data URI.
    #[inline(never)]
    pub(super) fn picture_uri(&self, hint: &str, data: &[u8]) -> Option<Rc<String>> {
        if data.is_empty() {
            return None;
        }
        let ext = hint.rsplit('.').next().unwrap_or_default();
        let mime = match data {
            [0x89, b'P', b'N', b'G', ..] => "image/png",
            [0xff, 0xd8, ..] => "image/jpeg",
            [b'G', b'I', b'F', b'8', ..] => "image/gif",
            [b'B', b'M', ..] => "image/bmp",
            [b'I', b'I', 42, 0, ..] | [b'M', b'M', 0, 42, ..] => "image/tiff",
            _ if data.starts_with(b"RIFF") && data.get(8..12) == Some(b"WEBP") => "image/webp",
            _ if data.starts_with(b"\xd7\xcd\xc6\x9a") => "image/x-wmf",
            _ if data.get(40..44) == Some(b" EMF") => "image/x-emf",
            _ if data.starts_with(b"<svg") => "image/svg+xml",
            _ => IMAGE_TYPES
                .iter()
                .find(|(name, _)| name.eq_ignore_ascii_case(ext))
                .map_or("", |(_, mime)| *mime),
        };
        if mime.is_empty() {
            return None;
        }
        self.source(mime, data, |_, data| {
            #[cfg(any(feature = "doc", feature = "rtf", feature = "xls", feature = "ppt"))]
            if ext == "dib" && !data.starts_with(b"BM") {
                return bmp(data).map(std::borrow::Cow::Owned);
            }
            Some(std::borrow::Cow::Borrowed(data))
        })
    }

    #[cfg(any(feature = "xls", feature = "ppt"))]
    pub(super) fn remaining(&self) -> u64 {
        self.remaining.get()
    }
}

#[cfg(any(feature = "doc", feature = "rtf", feature = "xls", feature = "ppt"))]
/// A BMP file of the packed device-independent bitmap `dib`: the 14-byte
/// `BITMAPFILEHEADER` in front of it.
pub(super) fn bmp(dib: &[u8]) -> Option<Vec<u8>> {
    let read_u32 = |at: usize| {
        dib.get(at..at + 4)
            .and_then(|bytes| bytes.try_into().ok())
            .map(u32::from_le_bytes)
    };
    let header = read_u32(0)?;
    if header < 12 {
        return None;
    }
    let (bit_count, compression, used) = if header == 12 {
        // BITMAPCOREHEADER: 3-byte palette entries.
        (
            u32::from(u16::from_le_bytes(dib.get(10..12)?.try_into().ok()?)),
            0,
            0,
        )
    } else {
        (
            u32::from(u16::from_le_bytes(dib.get(14..16)?.try_into().ok()?)),
            read_u32(16)?,
            read_u32(32)?,
        )
    };
    let entries = if used != 0 {
        used
    } else if bit_count <= 8 {
        1u32.checked_shl(bit_count)?
    } else {
        0
    };
    let entry_size = if header == 12 { 3 } else { 4 };
    // BI_BITFIELDS with a BITMAPINFOHEADER: three colour masks follow it.
    let masks = if header == 40 && compression == 3 {
        12
    } else {
        0
    };
    let offset = 14u32
        .checked_add(header)?
        .checked_add(masks)?
        .checked_add(entries.checked_mul(entry_size)?)?;
    let total = u32::try_from(dib.len()).ok()?.checked_add(14)?;
    if offset > total {
        return None;
    }
    let mut bytes = Vec::new();
    bytes.try_reserve_exact(dib.len().checked_add(14)?).ok()?;
    bytes.extend_from_slice(b"BM");
    bytes.extend_from_slice(&total.to_le_bytes());
    bytes.extend_from_slice(&[0; 4]);
    bytes.extend_from_slice(&offset.to_le_bytes());
    bytes.extend_from_slice(dib);
    Some(bytes)
}

/// A DOCX image already lives in the package. Charge its complete URI
/// during projection and encode directly into the final output on demand.
#[cfg(feature = "docx")]
pub(super) type PackageImage<'p> = EmbeddedImage<PackageSource<'p>>;

#[cfg(feature = "docx")]
#[derive(Clone, Debug)]
pub(super) enum PackageSource<'p> {
    Inline(&'static str, std::borrow::Cow<'p, [u8]>, &'p str),
    Reference(Rc<String>),
}

#[cfg(feature = "docx")]
impl<'p> PackageImage<'p> {
    pub(super) fn new(
        budget: &ImageBudget,
        alt: String,
        title: Option<String>,
        mime: &'static str,
        bytes: std::borrow::Cow<'p, [u8]>,
        part: &'p str,
    ) -> Self {
        if budget.export.is_some() && bytes.is_empty() {
            return Self::placeholder(alt);
        }
        if budget.export.is_none() && !budget.spend_inline(mime, bytes.len()) {
            return Self::placeholder(alt);
        }
        Self {
            alt,
            title,
            source: Some(PackageSource::Inline(mime, bytes, part)),
        }
    }

    /// Resolve resources only after fields have hidden their instruction runs.
    pub(super) fn prepare(&mut self, budget: &ImageBudget) {
        let Some(PackageSource::Inline(mime, bytes, part)) = &self.source else {
            return;
        };
        if let Some(export) = budget.export {
            if export.external_images
                || (export.convert_image.is_some() && mime.starts_with("image/x-"))
            {
                let mut load = || {
                    budget.source(mime, bytes, |_, bytes| {
                        Some(std::borrow::Cow::Borrowed(bytes))
                    })
                };
                let uri = budget.cached(part.as_bytes(), &mut load);
                self.source = uri.map(PackageSource::Reference);
            } else if !budget.spend_inline(mime, bytes.len()) {
                self.source = None;
            }
        }
    }

    /// A table cell owns its data until its table style is known.
    pub(super) fn into_embedded(self) -> EmbeddedImage {
        EmbeddedImage {
            alt: self.alt,
            title: self.title,
            source: self.source.map(|source| match source {
                PackageSource::Inline(mime, bytes, _) => Rc::new(data_uri(mime, &bytes)),
                PackageSource::Reference(uri) => uri,
            }),
        }
    }

    pub(super) fn write(&self, output: &mut String) {
        let target = self.source.as_ref().map(|source| match source {
            PackageSource::Inline(mime, bytes, _) => ImageTarget::Inline(mime, bytes),
            PackageSource::Reference(uri) => ImageTarget::Uri(uri),
        });
        write_image(output, &self.alt, self.title.as_deref(), target);
    }
}

/// Escape `text` for a double-quoted HTML attribute value.
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
pub(super) fn escape_html_attribute(output: &mut String, text: &str) {
    for character in text.chars() {
        match character {
            '&' => output.push_str("&amp;"),
            '<' => output.push_str("&lt;"),
            '>' => output.push_str("&gt;"),
            '"' => output.push_str("&quot;"),
            other => output.push(other),
        }
    }
}

/// The type of the field whose instruction is `instruction`: its first
/// word, in upper case.
#[cfg(any(feature = "doc", feature = "docx"))]
pub(super) fn field_keyword(instruction: &str) -> String {
    instruction
        .split_whitespace()
        .next()
        .unwrap_or_default()
        .to_ascii_uppercase()
}

/// Whether a field of type `keyword` draws what it shows from its
/// instruction when it has no cached result, in a way Markdown cannot
/// show: an equation (`EQ`).
#[cfg(any(feature = "doc", feature = "docx"))]
pub(super) fn draws_from_instruction(keyword: &str) -> bool {
    keyword == "EQ"
}

/// The character a `SYMBOL` field without a cached result shows, from its
/// instruction `SYMBOL code [\f font] [\u] ...` (ECMA-376 Part 1
/// §17.16.5.64): a character of a symbol font as the private-use form
/// `F000` plus its code, as Word stores symbol characters, a code with
/// `\u` or above 255 as that Unicode character, and another code as its
/// Windows-1252 character. `None` when the instruction is not a `SYMBOL`
/// field or cannot be read, or names a Shift-JIS character (`\j`).
#[cfg(any(feature = "doc", feature = "docx"))]
pub(super) fn symbol_field_text(instruction: &str) -> Option<String> {
    let words = field_words(instruction);
    if !words.first()?.eq_ignore_ascii_case("SYMBOL") {
        return None;
    }
    let code = words.get(1)?;
    let code = match code.strip_prefix("0x").or_else(|| code.strip_prefix("0X")) {
        Some(hex) => u32::from_str_radix(hex, 16).ok()?,
        None => code.parse::<u32>().ok()?,
    };
    let mut font = None;
    let mut unicode = false;
    let mut rest = words.iter().skip(2);
    while let Some(word) = rest.next() {
        match word.to_ascii_lowercase().as_str() {
            "\\f" => font = rest.next(),
            "\\u" => unicode = true,
            "\\j" => return None,
            _ => {},
        }
    }
    let symbol_font = font.is_some_and(|font| {
        let font = font.to_ascii_lowercase();
        font == "symbol"
            || font.starts_with("wingdings")
            || font == "webdings"
            || font == "zapf dingbats"
            || font == "marlett"
    });
    let character = if symbol_font && code < 0x100 {
        char::from_u32(0xF000 + code)
    } else if unicode || code >= 0x100 {
        char::from_u32(code)
    } else {
        windows_1252(code)
    }?;
    Some(character.to_string())
}

/// The words of a field instruction: runs of non-space characters, or the
/// text between double quotes.
#[cfg(any(feature = "doc", feature = "docx"))]
fn field_words(instruction: &str) -> Vec<String> {
    let mut words = Vec::new();
    let mut characters = instruction.chars().peekable();
    while let Some(&character) = characters.peek() {
        if character.is_whitespace() || character.is_control() {
            characters.next();
        } else if character == '"' {
            characters.next();
            words.push(characters.by_ref().take_while(|&c| c != '"').collect());
        } else {
            let mut word = String::new();
            while let Some(&character) = characters.peek() {
                if character.is_whitespace() || character.is_control() || character == '"' {
                    break;
                }
                word.push(character);
                characters.next();
            }
            words.push(word);
        }
    }
    words
}

/// The Windows-1252 character of the byte `code`.
#[cfg(any(feature = "doc", feature = "docx"))]
fn windows_1252(code: u32) -> Option<char> {
    const HIGH: [u32; 32] = [
        0x20AC, 0x81, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021, 0x02C6, 0x2030, 0x0160,
        0x2039, 0x0152, 0x8D, 0x017D, 0x8F, 0x90, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013,
        0x2014, 0x02DC, 0x2122, 0x0161, 0x203A, 0x0153, 0x9D, 0x017E, 0x0178,
    ];
    let code = match code {
        0x80..=0x9F => HIGH[usize::try_from(code - 0x80).ok()?],
        _ => code,
    };
    char::from_u32(code)
}

#[cfg(any(feature = "doc", feature = "docx", feature = "rtf", feature = "pages"))]
/// A footnote or endnote a paragraph refers to.
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub(super) enum NoteKey {
    /// A footnote, by the number the format identifies it with.
    Footnote(u32),
    /// An endnote, by the number the format identifies it with.
    Endnote(u32),
}

#[cfg(any(feature = "doc", feature = "docx", feature = "rtf", feature = "pages"))]
impl NoteKey {
    /// The Markdown footnote label: `fn-N` or `en-N`.
    pub(super) fn label(self) -> String {
        match self {
            Self::Footnote(id) => format!("fn-{id}"),
            Self::Endnote(id) => format!("en-{id}"),
        }
    }

    /// Append the note reference `[^label]` to `output`.
    pub(super) fn write_reference(self, output: &mut String) {
        output.push_str("[^");
        output.push_str(&self.label());
        output.push(']');
    }

    /// Stream continuation lines into the caller's output budget.
    pub(super) fn definition(self, body: &str) -> impl std::fmt::Display + '_ {
        std::fmt::from_fn(move |out| {
            write!(out, "[^{}]: ", self.label())?;
            for (index, line) in body.split('\n').enumerate() {
                if index != 0 {
                    out.write_str("\n    ")?;
                }
                out.write_str(line)?;
            }
            out.write_str("\n")
        })
    }
}

/// Word separates the note mark from the body with layout whitespace.
/// The paragraph writer may have escaped the first tab or space.
#[cfg(any(feature = "doc", feature = "docx"))]
pub(super) fn strip_note_separator(body: &str) -> &str {
    body.strip_prefix("&#9;")
        .or_else(|| body.strip_prefix("&#32;"))
        .map_or(body, str::trim_start)
}

/// Append the note definition `[^label]: body` to `output`, with the body's
/// continuation lines indented by four spaces so that they stay inside it.
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
pub(super) fn append_note_definition(output: &mut String, key: NoteKey, body: &str) {
    use std::fmt::Write;
    write!(output, "{}", key.definition(body)).expect("writing to a string");
}

/// One piece of a projected paragraph, with the index of the run it comes
/// from.
#[cfg(any(feature = "doc", feature = "rtf"))]
#[derive(Debug)]
pub(super) enum Piece {
    /// Shown text of the run, written with the run's formatting.
    Text(String),
    /// Text written without the run's formatting: a field result the
    /// format keeps apart from the runs.
    #[cfg_attr(
        not(feature = "rtf"),
        allow(dead_code, reason = "only the RTF projection writes unformatted text")
    )]
    Plain(String),
    /// The whole run, through the ordinary run writer (an equation).
    #[cfg(feature = "doc")]
    Run,
    /// A paragraph break in projected content.
    Break,
    /// The start of a link.
    LinkStart,
    /// The end of a link and its destination.
    LinkEnd {
        destination: String,
        title: Option<String>,
    },
    /// A note reference.
    Note(NoteKey),
    /// A picture.
    Image(EmbeddedImage),
}

#[cfg(all(test, any(feature = "doc", feature = "docx")))]
mod tests {
    use std::borrow::Cow;
    use std::cell::Cell;

    use super::{ImageBudget, symbol_field_text};

    #[test]
    fn symbol_fields_show_their_character() {
        let symbol = |instruction: &str| symbol_field_text(instruction);
        assert_eq!(
            symbol(" SYMBOL 183 \\f \"Symbol\" \\s 10 \\h").as_deref(),
            Some("\u{f0b7}")
        );
        assert_eq!(symbol("SYMBOL 169 \\f Arial").as_deref(), Some("\u{a9}"));
        assert_eq!(symbol("SYMBOL 0x93").as_deref(), Some("\u{201c}"));
        assert_eq!(symbol("SYMBOL 8364 \\u").as_deref(), Some("\u{20ac}"));
        assert_eq!(symbol("SYMBOL 130 \\j"), None);
        assert_eq!(symbol("SYMBOL"), None);
        assert_eq!(symbol("PAGE"), None);
    }

    #[cfg(feature = "docx")]
    #[test]
    fn package_images_charge_each_occurrence_before_rendering() {
        let budget = ImageBudget::with_limit(26);
        let image = || {
            super::PackageImage::new(
                &budget,
                "alt".to_owned(),
                Some("title".to_owned()),
                "image/png",
                Cow::Borrowed(b"abc"),
                "/word/media/logo.png",
            )
        };
        let first = image();
        let second = image();
        let mut output = String::from("prefix ");
        second.write(&mut output);
        first.write(&mut output);
        assert_eq!(
            output,
            r#"prefix ![alt]![alt](<data:image/png;base64,YWJj> "title")"#
        );
    }

    #[cfg(feature = "docx")]
    #[test]
    fn repeated_part_reuses_the_uri_but_spends_every_reference() {
        use std::sync::atomic::{AtomicUsize, Ordering};
        static WARNINGS: AtomicUsize = AtomicUsize::new(0);
        let mut budget = ImageBudget::with_limit(6);
        budget.export = Some(crate::markdown::MarkdownExport {
            on_image_limit: Some(|| {
                WARNINGS.fetch_add(1, Ordering::Relaxed);
            }),
            ..Default::default()
        });
        let loads = Cell::new(0);
        let mut load = || {
            loads.set(loads.get() + 1);
            budget
                .spend(3)
                .then(|| std::rc::Rc::new(String::from("uri")))
        };
        for present in [true, true, false, false] {
            assert_eq!(
                budget.cached(b"/ppt/media/photo.png", &mut load).is_some(),
                present
            );
        }
        assert_eq!(loads.get(), 1);
        assert_eq!(WARNINGS.load(Ordering::Relaxed), 1);
    }

    #[test]
    fn assets_charge_one_payload_and_every_reference() {
        let path = "assets/image1.png";
        let mut budget = ImageBudget::with_limit((path.len() * 2 + 3) as u64);
        budget.export = Some(crate::markdown::MarkdownExport {
            external_images: true,
            ..Default::default()
        });
        let image = || {
            budget.image("logo".into(), None, "image/png", b"abc", |_, bytes| {
                Some(Cow::Borrowed(bytes))
            })
        };
        let mut text = String::new();
        image().write(&mut text);
        image().write(&mut text);
        assert!(image().is_placeholder());
        assert_eq!(text, format!("![logo](<{path}>)").repeat(2));
        assert_eq!(budget.into_assets(), [(path.to_owned(), b"abc".to_vec())]);
    }

    #[test]
    fn distinct_sources_share_identical_converted_bytes() {
        let mut budget = ImageBudget::with_limit(2 * 17 + 3);
        budget.export = Some(crate::markdown::MarkdownExport {
            external_images: true,
            convert_image: Some(|_, _| Some(("image/png", b"abc".to_vec()))),
            ..Default::default()
        });
        let mut text = String::new();
        for source in [b"one", b"two"] {
            budget
                .image(String::new(), None, "image/x-wmf", source, |_, bytes| {
                    Some(Cow::Borrowed(bytes))
                })
                .write(&mut text);
        }
        assert_eq!(text, "![](<assets/image1.png>)".repeat(2));
        assert_eq!(budget.into_assets().len(), 1);
    }

    #[test]
    fn oversized_conversion_keeps_the_original() {
        let mut budget = ImageBudget::with_limit(32);
        budget.export = Some(crate::markdown::MarkdownExport {
            external_images: true,
            convert_image: Some(|_, _| Some(("image/png", vec![0; 33]))),
            ..Default::default()
        });
        let image = budget.image(String::new(), None, "image/x-wmf", b"abc", |_, bytes| {
            Some(Cow::Borrowed(bytes))
        });
        assert!(!image.is_placeholder());
        assert_eq!(
            budget.into_assets(),
            [("assets/image1.wmf".into(), b"abc".to_vec())]
        );
    }

    #[test]
    fn repeated_image_is_loaded_once_and_spent_each_time() {
        // "data:image/png;base64," and four base64 characters: 26 bytes.
        let budget = ImageBudget::with_limit(60);
        let loads = Cell::new(0);
        let source = b"abc".to_vec();
        let mut images = Vec::new();
        for _ in 0..3 {
            images.push(
                budget.image(String::new(), None, "image/png", &source, |_, bytes| {
                    loads.set(loads.get() + 1);
                    Some(Cow::Borrowed(bytes))
                }),
            );
        }
        assert_eq!(loads.get(), 1);
        assert!(!images[0].is_placeholder());
        assert!(!images[1].is_placeholder());
        // The third copy would pass the budget: it is the placeholder.
        assert!(images[2].is_placeholder());
        let mut written = String::new();
        images[1].write(&mut written);
        assert_eq!(written, "![](<data:image/png;base64,YWJj>)");
    }

    #[test]
    fn spent_budget_skips_loading_and_failed_load_is_placeholder() {
        let budget = ImageBudget::with_limit(10);
        let image = budget.image("alt".to_owned(), None, "image/png", b"xyz", |budget, _| {
            // Inflating more than the budget leaves nothing to embed.
            budget.spend(11).then(|| Cow::Owned(vec![0; 11]))
        });
        assert!(image.is_placeholder());
        let mut written = String::new();
        image.write(&mut written);
        assert_eq!(written, "![alt]");
        assert!(budget.spend(10));
        let mut called = false;
        let image = budget.image(String::new(), None, "image/png", b"other", |_, bytes| {
            called = true;
            Some(Cow::Borrowed(bytes))
        });
        assert!(image.is_placeholder());
        assert!(!called);
    }
}
