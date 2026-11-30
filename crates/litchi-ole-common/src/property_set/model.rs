//! Semantic OLE Property Set values, sections, streams, and metadata projections.

#[path = "model/composite.rs"]
mod composite;

use crate::leniency::ToleranceReport;
use chrono::{DateTime, Duration, Utc};
use litchi_cfb::OleError;
use litchi_cfb::consts::{
    VT_BOOL, VT_BSTR, VT_CF, VT_CLSID, VT_CY, VT_DATE, VT_DECIMAL, VT_ERROR, VT_FILETIME, VT_I1,
    VT_I2, VT_I4, VT_I8, VT_INT, VT_LPSTR, VT_LPWSTR, VT_R4, VT_R8, VT_UI1, VT_UI2, VT_UI4, VT_UI8,
    VT_UINT, VT_VARIANT,
};
use litchi_codepage::Mbcs;
use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;
use std::hash::{Hash, Hasher};

pub use composite::{DocParts, HeadingPair, HeadingPairs, TextEncoding};

pub(crate) const DEFAULT_CODEPAGE: u16 = 1252;
pub(crate) const UNICODE_CODEPAGE: u16 = 1200;
pub(crate) const MAX_TYPED_TEXT_BYTES: usize = 1 << 20;
pub(crate) const PID_DICTIONARY: u32 = 0;
pub(crate) const PID_CODEPAGE: u32 = 1;
pub(crate) const PID_LOCALE: u32 = 0x8000_0000;
pub(crate) const PID_BEHAVIOR: u32 = 0x8000_0003;
pub const PID_HEADING_PAIRS: u32 = 0x0000_000C;
pub const PID_DOC_PARTS: u32 = 0x0000_000D;
pub(crate) const MAX_NAMED_PROPERTY_ID: u32 = 0x7fff_ffff;
pub(crate) const MAX_COMPOSITE_ELEMENTS: usize = 1_000_000;
pub(crate) const VT_ARRAY: u16 = 0x2000;
pub(crate) const VT_VERSIONED_STREAM: u16 = 0x0049;
/// `[MS-OLEPS]` `VT_STREAM` indirect property type.
pub const VT_STREAM: u16 = 0x0042;
/// `[MS-OLEPS]` `VT_STORAGE` indirect property type.
pub const VT_STORAGE: u16 = 0x0043;
/// `[MS-OLEPS]` `VT_STREAMED_OBJECT` indirect property type.
pub const VT_STREAMED_OBJECT: u16 = 0x0044;
/// `[MS-OLEPS]` `VT_STORED_OBJECT` indirect property type.
///
/// The local MS-OLEPS 2.22 table contains a `0x0044` typo; 2.10, 2.15, and
/// the CFB property-type constants identify this family as `0x0045`.
pub const VT_STORED_OBJECT: u16 = 0x0045;
const MAX_ARRAY_ELEMENTS: usize = 1_000_000;
const MAX_ARRAY_DIMENSIONS: usize = 31;

pub const SUMMARY_INFORMATION_FMTID: Guid = Guid::from_bytes([
    0xE0, 0x85, 0x9F, 0xF2, 0xF9, 0x4F, 0x68, 0x10, 0xAB, 0x91, 0x08, 0x00, 0x2B, 0x27, 0xB3, 0xD9,
]);
pub const DOCUMENT_SUMMARY_INFORMATION_FMTID: Guid = Guid::from_bytes([
    0x02, 0xD5, 0xCD, 0xD5, 0x9C, 0x2E, 0x1B, 0x10, 0x93, 0x97, 0x08, 0x00, 0x2B, 0x2C, 0xF9, 0xAE,
]);
pub const USER_DEFINED_PROPERTIES_FMTID: Guid = Guid::from_bytes([
    0x05, 0xD5, 0xCD, 0xD5, 0x9C, 0x2E, 0x1B, 0x10, 0x93, 0x97, 0x08, 0x00, 0x2B, 0x2C, 0xF9, 0xAE,
]);

#[derive(Clone, Copy)]
pub(crate) struct AsciiInsensitive<'a>(pub(crate) &'a str);

impl PartialEq for AsciiInsensitive<'_> {
    fn eq(&self, other: &Self) -> bool {
        self.0.eq_ignore_ascii_case(other.0)
    }
}

impl Eq for AsciiInsensitive<'_> {}

impl Hash for AsciiInsensitive<'_> {
    fn hash<H: Hasher>(&self, state: &mut H) {
        state.write_usize(self.0.len());
        for byte in self.0.bytes() {
            state.write_u8(byte.to_ascii_lowercase());
        }
    }
}

/// A serialized OLE GUID. The byte representation is preserved exactly as stored.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Guid([u8; 16]);

impl Guid {
    #[must_use]
    pub const fn from_bytes(bytes: [u8; 16]) -> Self {
        Self(bytes)
    }

    #[must_use]
    pub const fn as_bytes(&self) -> &[u8; 16] {
        &self.0
    }
}

/// Text encoding permitted by an OLE Property Set section.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum CodePage {
    /// UTF-16 little endian (code page 1200).
    Utf16Le,
    /// Checked NUL-terminated byte-stream code page.
    Mbcs(Mbcs),
}

/// The checked `propN` selector carried by an indirect OLE Property Set
/// value.
///
/// The original CodePageString spelling is retained after parsing so an
/// unchanged non-simple property set can be replayed without inventing a
/// selector. Newly authored values use the canonical `prop{identifier}`
/// spelling required by [MS-OLEPS] section 2.10.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct IndirectPropertyName {
    property_identifier: u32,
    spelling: String,
}

impl IndirectPropertyName {
    /// Creates the canonical selector for a normal property identifier.
    pub fn new(property_identifier: u32) -> Result<Self, OleError> {
        Ok(Self {
            property_identifier,
            spelling: make_indirect_property_name(property_identifier)?,
        })
    }

    /// The normal property identifier represented by this selector.
    #[must_use]
    pub const fn property_identifier(&self) -> u32 {
        self.property_identifier
    }

    /// The source or canonical `propN` spelling.
    #[must_use]
    pub fn as_str(&self) -> &str {
        &self.spelling
    }

    pub(crate) fn from_wire(
        spelling: String,
        expected_property_identifier: Option<u32>,
    ) -> Result<Self, OleError> {
        let identifier = indirect_property_identifier(&spelling)?;
        if let Some(expected) = expected_property_identifier
            && expected != identifier
        {
            return Err(invalid(
                "Indirect property name does not match its property identifier",
            ));
        }
        Ok(Self {
            property_identifier: identifier,
            spelling,
        })
    }

    pub(crate) fn validate_for_property(&self, property_identifier: u32) -> Result<(), OleError> {
        if self.property_identifier != property_identifier {
            return Err(invalid(
                "Indirect property name does not match its property identifier",
            ));
        }
        Ok(())
    }
}

impl CodePage {
    /// Windows-1252, the Property Set default.
    pub const WINDOWS_1252: Self = Self::Mbcs(Mbcs::WINDOWS_1252);

    /// Validate a raw Property Set code-page identifier.
    pub fn new(page: u16) -> Option<Self> {
        if page == UNICODE_CODEPAGE {
            Some(Self::Utf16Le)
        } else {
            Mbcs::new(u32::from(page)).map(Self::Mbcs)
        }
    }

    /// Numeric identifier stored in PID 1.
    #[must_use]
    pub const fn id(self) -> u16 {
        match self {
            Self::Utf16Le => UNICODE_CODEPAGE,
            Self::Mbcs(page) => page.id16(),
        }
    }
}

/// A typed `[MS-OLEPS]` `VT_VERSIONED_STREAM` value.
///
/// The stream payload itself belongs to the non-simple Property Set storage
/// layer. This common owner keeps only the version GUID and the inert,
/// specification-derived stream selector; it never opens or executes the
/// referenced CFB stream.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct VersionedStream {
    version_guid: Guid,
    stream_name: String,
}

impl VersionedStream {
    /// Create a versioned-stream value for a property identifier.
    ///
    /// # Errors
    ///
    /// Returns an error if `property_identifier` is reserved or cannot be
    /// represented by an indirect property name.
    pub fn new(version_guid: Guid, property_identifier: u32) -> Result<Self, OleError> {
        Ok(Self {
            version_guid,
            stream_name: make_indirect_property_name(property_identifier)?,
        })
    }

    /// The application-specific version GUID stored in the packet.
    #[must_use]
    pub const fn version_guid(&self) -> Guid {
        self.version_guid
    }

    /// The inert CFB stream selector (`prop` followed by the property ID).
    #[must_use]
    pub fn stream_name(&self) -> &str {
        &self.stream_name
    }

    pub(crate) fn from_wire(version_guid: Guid, stream_name: String) -> Result<Self, OleError> {
        indirect_property_identifier(&stream_name)?;
        Ok(Self {
            version_guid,
            stream_name,
        })
    }

    pub(crate) fn validate_for_property(&self, property_identifier: u32) -> Result<(), OleError> {
        if indirect_property_identifier(&self.stream_name)? != property_identifier {
            return Err(invalid(
                "Versioned stream name does not match its property identifier",
            ));
        }
        Ok(())
    }
}

impl TryFrom<u16> for CodePage {
    type Error = OleError;

    fn try_from(page: u16) -> Result<Self, Self::Error> {
        Self::new(page).ok_or_else(|| invalid(format!("unsupported Property Set code page {page}")))
    }
}

/// One complete OLE Property Set stream.
///
/// Equality compares the property-set content only; the
/// [`Self::tolerance_report`] describing how a parse reached that content is
/// not part of it.
#[derive(Debug, Clone)]
pub struct Stream {
    pub version: u16,
    pub system_identifier: u32,
    pub class_identifier: Guid,
    pub sections: Vec<Section>,
    /// Every reference-compatible repair the parse applied.
    pub(crate) tolerance: ToleranceReport,
}

impl PartialEq for Stream {
    fn eq(&self, other: &Self) -> bool {
        self.version == other.version
            && self.system_identifier == other.system_identifier
            && self.class_identifier == other.class_identifier
            && self.sections == other.sections
    }
}

/// One independently bounded section within a Property Set stream.
#[derive(Debug, Clone, PartialEq)]
pub struct Section {
    pub format_identifier: Guid,
    pub(crate) codepage: Option<CodePage>,
    pub(crate) dictionary: HashMap<u32, String>,
    pub(crate) properties: HashMap<u32, Value>,
    /// Property descriptor order as stored on disk, including PID 0 when present.
    pub(crate) property_order: Vec<u32>,
    /// Dictionary entry order as stored on disk.
    pub(crate) dictionary_order: Vec<u32>,
    /// A PID 0 that did not parse as a dictionary
    /// ([`crate::leniency::PropertyDefect::OpaqueDictionary`]); written back
    /// unchanged in PID 0's place.
    pub(crate) opaque_dictionary: Option<OpaqueDictionary>,
}

/// The exact source bytes of an unreadable PID 0 and the code page the
/// section was read with, which the bytes stay tied to.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct OpaqueDictionary {
    pub(crate) bytes: Vec<u8>,
    /// The effective code page: PID 1, or Windows-1252 when it is absent.
    pub(crate) codepage: CodePage,
}

impl Section {
    #[must_use]
    pub fn new(format_identifier: Guid) -> Self {
        Self {
            format_identifier,
            codepage: None,
            dictionary: HashMap::new(),
            properties: HashMap::new(),
            property_order: Vec::new(),
            dictionary_order: Vec::new(),
            opaque_dictionary: None,
        }
    }
    #[must_use]
    pub fn property(&self, identifier: u32) -> Option<&Value> {
        self.properties.get(&identifier)
    }

    /// Whether the section holds no property at all, not even a code page or
    /// a dictionary.
    ///
    /// Such a section carries no information: the format crates' property-set
    /// transactions treat a blank `SummaryInformation` or
    /// `DocumentSummaryInformation` section like an absent one.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.properties.is_empty() && self.dictionary.is_empty() && self.opaque_dictionary.is_none()
    }

    pub fn property_name(&self, identifier: u32) -> Option<&str> {
        self.dictionary.get(&identifier).map(String::as_str)
    }

    pub fn named_properties(&self) -> impl Iterator<Item = (&str, &Value)> {
        self.dictionary_order
            .iter()
            .filter_map(|identifier| {
                self.dictionary
                    .get(identifier)
                    .map(|name| (*identifier, name))
            })
            .filter_map(|(identifier, name)| {
                self.properties
                    .get(&identifier)
                    .map(|value| (name.as_str(), value))
            })
    }

    pub fn property_ids(&self) -> impl Iterator<Item = u32> + '_ {
        self.property_order.iter().copied().filter(|identifier| {
            *identifier != PID_DICTIONARY && self.properties.contains_key(identifier)
        })
    }

    #[must_use]
    pub fn find_named(&self, name: &str) -> Option<(u32, &Value)> {
        self.dictionary_order.iter().find_map(|identifier| {
            self.dictionary
                .get(identifier)
                .filter(|candidate| candidate.eq_ignore_ascii_case(name))
                .and_then(|_| {
                    self.properties
                        .get(identifier)
                        .map(|value| (*identifier, value))
                })
        })
    }

    /// Adds a non-reserved property while preserving descriptor order.
    ///
    /// # Errors
    ///
    /// Returns an error if `identifier` is reserved or already present, or if
    /// allocating storage for the property fails.
    pub fn add(&mut self, identifier: u32, value: Value) -> Result<(), OleError> {
        if !valid_property_identifier(identifier)
            || matches!(identifier, PID_DICTIONARY | PID_CODEPAGE)
            || self.properties.contains_key(&identifier)
        {
            return Err(invalid(format!(
                "Duplicate or reserved property identifier {identifier}"
            )));
        }
        validate_indirect_value_for_property(identifier, &value)?;
        self.properties
            .try_reserve(1)
            .map_err(|source| allocation("property values", source))?;
        self.property_order
            .try_reserve(1)
            .map_err(|source| allocation("property order", source))?;
        self.properties.insert(identifier, value);
        self.property_order.push(identifier);
        Ok(())
    }

    /// Adds a named property and its dictionary entry.
    ///
    /// # Errors
    ///
    /// Returns an error if the identifier or name is invalid or duplicated, or
    /// if allocating storage for the property and dictionary fails.
    pub fn add_named(
        &mut self,
        identifier: u32,
        name: String,
        value: Value,
    ) -> Result<(), OleError> {
        validate_property_name(&name)?;
        self.require_readable_dictionary()?;
        if !valid_named_property_identifier(identifier) {
            return Err(invalid(format!(
                "Named property identifier {identifier} is outside the normal property range"
            )));
        }
        if self
            .dictionary
            .values()
            .any(|existing| existing.eq_ignore_ascii_case(&name))
        {
            return Err(invalid(format!("Duplicate property name '{name}'")));
        }
        if self.properties.contains_key(&identifier) {
            return Err(invalid(format!(
                "Duplicate or reserved property identifier {identifier}"
            )));
        }
        validate_indirect_value_for_property(identifier, &value)?;
        self.properties
            .try_reserve(1)
            .map_err(|source| allocation("property values", source))?;
        self.property_order
            .try_reserve(1)
            .map_err(|source| allocation("property order", source))?;
        self.dictionary
            .try_reserve(1)
            .map_err(|source| allocation("property dictionary", source))?;
        self.dictionary_order
            .try_reserve(1)
            .map_err(|source| allocation("dictionary order", source))?;
        if !self.property_order.contains(&PID_DICTIONARY) {
            self.property_order
                .try_reserve(1)
                .map_err(|source| allocation("property order", source))?;
        }
        self.properties.insert(identifier, value);
        self.property_order.push(identifier);
        self.dictionary.insert(identifier, name);
        self.dictionary_order.push(identifier);
        if !self.property_order.contains(&PID_DICTIONARY) {
            self.property_order.insert(0, PID_DICTIONARY);
        }
        Ok(())
    }

    /// Replaces an existing non-code-page property.
    ///
    /// # Errors
    ///
    /// Returns an error if `identifier` is the code-page property or does not
    /// identify an existing property.
    pub fn update(&mut self, identifier: u32, value: Value) -> Result<Value, OleError> {
        if identifier == PID_CODEPAGE {
            return Err(invalid("Use set_page to update PID 1"));
        }
        validate_indirect_value_for_property(identifier, &value)?;
        let target = self
            .properties
            .get_mut(&identifier)
            .ok_or_else(|| invalid(format!("Property {identifier} does not exist")))?;
        Ok(std::mem::replace(target, value))
    }

    pub fn replace(&mut self, identifier: u32, value: Value) -> Option<Value> {
        if matches!(identifier, PID_DICTIONARY | PID_CODEPAGE) {
            return None;
        }
        if !self.properties.contains_key(&identifier) {
            self.property_order.push(identifier);
        }
        self.properties.insert(identifier, value)
    }

    pub fn remove(&mut self, identifier: u32) -> Option<Value> {
        if identifier == PID_CODEPAGE {
            return None;
        }
        self.property_order.retain(|value| *value != identifier);
        self.dictionary_order.retain(|value| *value != identifier);
        self.dictionary.remove(&identifier);
        let removed = self.properties.remove(&identifier);
        if self.dictionary.is_empty() && self.opaque_dictionary.is_none() {
            self.property_order.retain(|value| *value != PID_DICTIONARY);
        }
        removed
    }

    pub fn remove_named(&mut self, name: &str) -> Option<Value> {
        let identifier = self.dictionary_order.iter().copied().find(|identifier| {
            self.dictionary
                .get(identifier)
                .is_some_and(|value| value.eq_ignore_ascii_case(name))
        })?;
        self.remove(identifier)
    }

    /// Creates or changes the name for an existing regular property.
    ///
    /// # Errors
    ///
    /// Returns an error if the identifier or name is invalid or duplicated, the
    /// property does not exist, or allocating dictionary storage fails.
    pub fn rename(&mut self, identifier: u32, name: String) -> Result<(), OleError> {
        if identifier == PID_CODEPAGE || !valid_named_property_identifier(identifier) {
            return Err(invalid("PID 1 cannot be a named property"));
        }
        validate_property_name(&name)?;
        self.require_readable_dictionary()?;
        if self
            .dictionary
            .iter()
            .any(|(other, existing)| *other != identifier && existing.eq_ignore_ascii_case(&name))
        {
            return Err(invalid(format!("Duplicate property name '{name}'")));
        }
        if !self.properties.contains_key(&identifier) {
            return Err(invalid(format!("Property {identifier} does not exist")));
        }
        if !self.dictionary.contains_key(&identifier) {
            self.dictionary
                .try_reserve(1)
                .map_err(|source| allocation("property dictionary", source))?;
        }
        if !self.dictionary_order.contains(&identifier) {
            self.dictionary_order
                .try_reserve(1)
                .map_err(|source| allocation("dictionary order", source))?;
        }
        if !self.property_order.contains(&PID_DICTIONARY) {
            self.property_order
                .try_reserve(1)
                .map_err(|source| allocation("property order", source))?;
        }
        self.dictionary.insert(identifier, name);
        if !self.dictionary_order.contains(&identifier) {
            self.dictionary_order.push(identifier);
        }
        if !self.property_order.contains(&PID_DICTIONARY) {
            self.property_order.insert(0, PID_DICTIONARY);
        }
        Ok(())
    }

    /// Reorders property descriptors without changing their values.
    ///
    /// # Errors
    ///
    /// Returns an error if `order` does not contain every current descriptor
    /// exactly once or cloning the order fails.
    pub fn reorder(&mut self, order: &[u32]) -> Result<(), OleError> {
        let mut current =
            try_hash_set_with_capacity(self.property_order.len(), "property order set")?;
        for identifier in self.property_order.iter().copied() {
            current.insert(identifier);
        }
        let mut proposed = try_hash_set_with_capacity(order.len(), "property reorder set")?;
        for identifier in order.iter().copied() {
            proposed.insert(identifier);
        }
        if current != proposed || proposed.len() != order.len() {
            return Err(invalid(
                "Property reorder must contain every identifier exactly once",
            ));
        }
        self.property_order = try_clone_vec(order, "property order")?;
        Ok(())
    }

    pub fn clear(&mut self) {
        self.properties.clear();
        self.dictionary.clear();
        self.property_order.clear();
        self.dictionary_order.clear();
        self.opaque_dictionary = None;
        self.codepage = None;
    }

    /// Names cannot be merged into a PID 0 kept as opaque source bytes.
    fn require_readable_dictionary(&self) -> Result<(), OleError> {
        if self.opaque_dictionary.is_some() {
            return Err(invalid(
                "the section's PID 0 is not a readable dictionary; property names cannot be added",
            ));
        }
        Ok(())
    }

    /// Return the checked text page declared by PID 1.
    #[must_use]
    pub const fn page(&self) -> Option<CodePage> {
        self.codepage
    }

    /// Set PID 1 from a checked text-page capability.
    pub fn set_page(&mut self, page: CodePage) {
        let codepage = page.id();
        self.codepage = Some(page);
        self.properties.insert(
            PID_CODEPAGE,
            Value::I2(i16::from_ne_bytes(codepage.to_ne_bytes())),
        );
        if !self.property_order.contains(&PID_CODEPAGE) {
            self.property_order.insert(0, PID_CODEPAGE);
        }
    }

    /// Validate a raw identifier and set PID 1.
    ///
    /// # Errors
    ///
    /// Returns an error if `page` is not a supported Property Set code page.
    pub fn set_page_id(&mut self, page: u16) -> Result<(), OleError> {
        self.set_page(CodePage::try_from(page)?);
        Ok(())
    }

    /// Remove the typed PID 1 declaration.
    pub fn clear_page(&mut self) -> Option<CodePage> {
        self.property_order.retain(|value| *value != PID_CODEPAGE);
        self.properties.remove(&PID_CODEPAGE);
        self.codepage.take()
    }
}

/// Metadata projected from `SummaryInformation` and `DocumentSummaryInformation`.
#[derive(Debug, Clone, Default)]
pub struct Metadata {
    pub codepage: Option<u32>,
    pub title: Option<String>,
    pub subject: Option<String>,
    pub author: Option<String>,
    pub keywords: Option<String>,
    pub comments: Option<String>,
    pub template: Option<String>,
    pub last_saved_by: Option<String>,
    pub revision_number: Option<String>,
    pub edit_time: Option<Duration>,
    pub create_time: Option<DateTime<Utc>>,
    pub last_printed_time: Option<DateTime<Utc>>,
    pub last_saved_time: Option<DateTime<Utc>>,
    pub num_pages: Option<u32>,
    pub num_words: Option<u32>,
    pub num_chars: Option<u32>,
    pub creating_application: Option<String>,
    pub security: Option<u32>,
    pub category: Option<String>,
    pub manager: Option<String>,
    pub company: Option<String>,
    pub custom_properties: HashMap<String, Value>,
}

/// Scalar type carried by an OLE `VT_ARRAY` property.
///
/// The variants are the scalar types permitted by [MS-OLEPS] 2.14.1 for
/// multi-dimensional arrays. `Variant` retains the per-element type headers
/// required by `VT_ARRAY | VT_VARIANT`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Scalar {
    I2,
    I4,
    R4,
    R8,
    Currency,
    Date,
    Bstr,
    Error,
    Bool,
    Decimal,
    I1,
    UI1,
    UI2,
    UI4,
    I8,
    UI8,
    Int,
    UInt,
    Clsid,
    Lpstr,
    Lpwstr,
    Filetime,
    Clipboard,
    Variant,
}

impl Scalar {
    #[must_use]
    pub const fn raw(self) -> u16 {
        match self {
            Self::I2 => VT_I2,
            Self::I4 => VT_I4,
            Self::R4 => VT_R4,
            Self::R8 => VT_R8,
            Self::Currency => VT_CY,
            Self::Date => VT_DATE,
            Self::Bstr => VT_BSTR,
            Self::Error => VT_ERROR,
            Self::Bool => VT_BOOL,
            Self::Decimal => VT_DECIMAL,
            Self::I1 => VT_I1,
            Self::UI1 => VT_UI1,
            Self::UI2 => VT_UI2,
            Self::UI4 => VT_UI4,
            Self::I8 => VT_I8,
            Self::UI8 => VT_UI8,
            Self::Int => VT_INT,
            Self::UInt => VT_UINT,
            Self::Clsid => VT_CLSID,
            Self::Lpstr => VT_LPSTR,
            Self::Lpwstr => VT_LPWSTR,
            Self::Filetime => VT_FILETIME,
            Self::Clipboard => VT_CF,
            Self::Variant => VT_VARIANT,
        }
    }

    pub(crate) const fn from_raw(raw: u16) -> Option<Self> {
        Some(match raw {
            VT_I2 => Self::I2,
            VT_I4 => Self::I4,
            VT_R4 => Self::R4,
            VT_R8 => Self::R8,
            VT_CY => Self::Currency,
            VT_DATE => Self::Date,
            VT_BSTR => Self::Bstr,
            VT_ERROR => Self::Error,
            VT_BOOL => Self::Bool,
            VT_DECIMAL => Self::Decimal,
            VT_I1 => Self::I1,
            VT_UI1 => Self::UI1,
            VT_UI2 => Self::UI2,
            VT_UI4 => Self::UI4,
            VT_I8 => Self::I8,
            VT_UI8 => Self::UI8,
            VT_INT => Self::Int,
            VT_UINT => Self::UInt,
            VT_CLSID => Self::Clsid,
            VT_LPSTR => Self::Lpstr,
            VT_LPWSTR => Self::Lpwstr,
            VT_FILETIME => Self::Filetime,
            VT_CF => Self::Clipboard,
            VT_VARIANT => Self::Variant,
            _ => return None,
        })
    }

    pub(crate) const fn allows_array(self) -> bool {
        !matches!(
            self,
            Self::I8
                | Self::UI8
                | Self::Lpstr
                | Self::Lpwstr
                | Self::Filetime
                | Self::Clipboard
                | Self::Clsid
        )
    }

    pub(crate) const fn allows_vector(self) -> bool {
        !matches!(self, Self::Decimal | Self::Int | Self::UInt)
    }

    pub(crate) fn matches_value(self, value: &Value) -> bool {
        scalar_of(value).is_some_and(|value_scalar| {
            if self == Self::Variant {
                value_scalar.allows_array_variant_element()
            } else {
                value_scalar == self
            }
        })
    }

    pub(crate) fn matches_vector_value(self, value: &Value) -> bool {
        scalar_of(value).is_some_and(|value_scalar| {
            if self == Self::Variant {
                value_scalar.allows_vector_variant_element()
            } else {
                value_scalar == self
            }
        })
    }

    const fn allows_array_variant_element(self) -> bool {
        !matches!(
            self,
            Self::I8
                | Self::UI8
                | Self::Lpstr
                | Self::Lpwstr
                | Self::Filetime
                | Self::Clipboard
                | Self::Clsid
        )
    }

    const fn allows_vector_variant_element(self) -> bool {
        !matches!(self, Self::Decimal | Self::Int | Self::UInt)
    }
}

/// One dimension of an OLE `VT_ARRAY` value.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Dimension {
    size: u32,
    index_offset: i32,
}

impl Dimension {
    /// Creates a dimension with an explicit element count and lower bound.
    #[must_use]
    pub const fn new(size: u32, index_offset: i32) -> Self {
        Self { size, index_offset }
    }

    /// Number of elements along this dimension.
    #[must_use]
    pub const fn size(self) -> u32 {
        self.size
    }

    /// Lower-bound index offset for this dimension.
    #[must_use]
    pub const fn index_offset(self) -> i32 {
        self.index_offset
    }
}

/// A checked, row-major multi-dimensional OLE property array.
#[derive(Debug, Clone, PartialEq)]
pub struct Array {
    scalar: Scalar,
    dimensions: Vec<Dimension>,
    values: Vec<Value>,
}

impl Array {
    /// Creates an array after checking scalar type, dimensions, and element count.
    ///
    /// # Errors
    ///
    /// Returns an error if the scalar is unsupported, the dimensions or count
    /// are invalid, or an element has the wrong scalar type.
    pub fn new(
        scalar: Scalar,
        dimensions: Vec<Dimension>,
        values: Vec<Value>,
    ) -> Result<Self, OleError> {
        validate_array_parts(scalar, &dimensions, &values)?;
        Ok(Self {
            scalar,
            dimensions,
            values,
        })
    }

    /// Creates a variable-typed array whose elements carry their own VARIANT types.
    ///
    /// # Errors
    ///
    /// Returns an error if the dimensions or count are invalid, or an element
    /// is not permitted in a variant array.
    pub fn variant(dimensions: Vec<Dimension>, values: Vec<Value>) -> Result<Self, OleError> {
        Self::new(Scalar::Variant, dimensions, values)
    }

    /// Returns the array scalar type.
    #[must_use]
    pub const fn scalar(&self) -> Scalar {
        self.scalar
    }

    /// Returns dimensions in wire order; the final dimension varies fastest.
    #[must_use]
    pub fn dimensions(&self) -> &[Dimension] {
        &self.dimensions
    }

    /// Returns row-major values without materializing nested vectors.
    #[must_use]
    pub fn values(&self) -> &[Value] {
        &self.values
    }

    /// Returns one row-major value by checked zero-based offset.
    #[must_use]
    pub fn value(&self, index: usize) -> Option<&Value> {
        self.values.get(index)
    }

    pub(crate) fn validate(&self) -> Result<(), OleError> {
        validate_array_parts(self.scalar, &self.dimensions, &self.values)
    }
}

/// A checked one-dimensional OLE `VT_VECTOR` value.
#[derive(Debug, Clone, PartialEq)]
pub struct Vector {
    scalar: Scalar,
    values: Vec<Value>,
}

impl Vector {
    /// Creates a vector after checking scalar type and element values.
    ///
    /// # Errors
    ///
    /// Returns an error if the scalar is unsupported, the vector is too large,
    /// or an element has the wrong scalar type.
    pub fn new(scalar: Scalar, values: Vec<Value>) -> Result<Self, OleError> {
        validate_vector_parts(scalar, &values)?;
        Ok(Self { scalar, values })
    }

    /// Creates a variable-typed vector whose elements carry their own VARIANT types.
    ///
    /// # Errors
    ///
    /// Returns an error if the vector is too large or contains an unsupported
    /// variant element.
    pub fn variant(values: Vec<Value>) -> Result<Self, OleError> {
        Self::new(Scalar::Variant, values)
    }

    /// Returns the vector scalar type.
    #[must_use]
    pub const fn scalar(&self) -> Scalar {
        self.scalar
    }

    /// Returns vector values without materializing another collection.
    #[must_use]
    pub fn values(&self) -> &[Value] {
        &self.values
    }

    /// Returns one vector value by checked zero-based offset.
    #[must_use]
    pub fn value(&self, index: usize) -> Option<&Value> {
        self.values.get(index)
    }

    pub(crate) fn validate(&self) -> Result<(), OleError> {
        validate_vector_parts(self.scalar, &self.values)
    }
}

/// A typed OLE property value. Unsupported variants retain their bounded raw bytes.
#[derive(Debug, Clone, PartialEq)]
pub enum Value {
    Empty,
    Null,
    I1(i8),
    UI1(u8),
    I2(i16),
    UI2(u16),
    I4(i32),
    UI4(u32),
    I8(i64),
    UI8(u64),
    Int(i32),
    UInt(u32),
    R4(f32),
    R8(f64),
    Currency(i64),
    Date(f64),
    Bstr(String),
    Error(u32),
    Bool(bool),
    Decimal([u8; 16]),
    Lpstr(String),
    Lpwstr(String),
    Filetime(u64),
    Blob(Vec<u8>),
    Clipboard {
        format: i32,
        data: Vec<u8>,
    },
    Clsid(Guid),
    /// A non-simple property-set stream element.
    Stream(IndirectPropertyName),
    /// A non-simple property-set storage element.
    Storage(IndirectPropertyName),
    /// A streamed object represented by a non-simple stream element.
    StreamedObject(IndirectPropertyName),
    /// A stored object represented by a non-simple storage element.
    StoredObject(IndirectPropertyName),
    VersionedStream(VersionedStream),
    HeadingPairs(HeadingPairs),
    DocParts(DocParts),
    Vector(Vector),
    Array(Array),
    Unknown {
        variant_type: u16,
        data: Vec<u8>,
    },
}

impl Stream {
    /// Version 0 property sets use only the original OLE Property Set types.
    pub const VERSION_0: u16 = 0;
    /// Version 1 property sets add the versioned numeric families.
    pub const VERSION_1: u16 = 1;

    #[must_use]
    pub fn new(section: Section) -> Self {
        Self {
            version: Self::VERSION_0,
            system_identifier: 0,
            class_identifier: Guid::from_bytes([0; 16]),
            sections: vec![section],
            tolerance: ToleranceReport::default(),
        }
    }

    /// Every reference-compatible repair applied while this stream was
    /// parsed.
    ///
    /// The report is empty for a conformant stream and for a stream built in
    /// memory. See [`crate::leniency`] for the repairs it can list and how
    /// format crates merge it.
    #[must_use]
    pub fn tolerance_report(&self) -> &ToleranceReport {
        &self.tolerance
    }
    #[must_use]
    pub fn section(&self, format_identifier: Guid) -> Option<&Section> {
        self.sections
            .iter()
            .find(|section| section.format_identifier == format_identifier)
    }
    pub fn section_mut(&mut self, format_identifier: Guid) -> Option<&mut Section> {
        self.sections
            .iter_mut()
            .find(|section| section.format_identifier == format_identifier)
    }
    /// Adds a distinct section to the stream.
    ///
    /// # Errors
    ///
    /// Returns an error if the stream already has two sections, the FMTID is
    /// duplicated, or allocating section storage fails.
    pub fn add_section(&mut self, section: Section) -> Result<(), OleError> {
        if self.sections.len() == 2 || self.section(section.format_identifier).is_some() {
            return Err(invalid("Duplicate or excess Property Set section"));
        }
        self.sections
            .try_reserve(1)
            .map_err(|source| allocation("property-set sections", source))?;
        self.sections.push(section);
        Ok(())
    }
    pub fn remove_section(&mut self, format_identifier: Guid) -> Option<Section> {
        let index = self
            .sections
            .iter()
            .position(|section| section.format_identifier == format_identifier)?;
        Some(self.sections.remove(index))
    }
    /// Reorders all sections without changing their contents.
    ///
    /// # Errors
    ///
    /// Returns an error if `order` is incomplete or duplicated, references an
    /// unknown FMTID, or cloning the sections fails.
    pub fn reorder_sections(&mut self, order: &[Guid]) -> Result<(), OleError> {
        if order.len() != self.sections.len() {
            return Err(invalid("Section reorder is incomplete or duplicated"));
        }
        let mut proposed = try_hash_set_with_capacity(order.len(), "section reorder set")?;
        for identifier in order.iter().copied() {
            proposed.insert(identifier);
        }
        if proposed.len() != order.len() {
            return Err(invalid("Section reorder is incomplete or duplicated"));
        }
        let mut reordered = try_vec_with_capacity(order.len(), "property-set sections")?;
        for id in order {
            let index = self
                .sections
                .iter()
                .position(|section| section.format_identifier == *id)
                .ok_or_else(|| invalid("Section reorder references an unknown format ID"))?;
            reordered.push(try_clone_property_set(&self.sections[index])?);
        }
        self.sections = reordered;
        Ok(())
    }
    pub fn clear_sections(&mut self) {
        self.sections.clear();
    }
}

impl From<Metadata> for litchi_core::Metadata {
    fn from(ole_metadata: Metadata) -> Self {
        litchi_core::Metadata {
            title: ole_metadata.title,
            subject: ole_metadata.subject,
            author: ole_metadata.author,
            keywords: ole_metadata
                .keywords
                .as_deref()
                .map(litchi_core::metadata::keywords::split)
                .unwrap_or_default(),
            description: ole_metadata.comments,
            identifier: None,
            language: None,
            template: ole_metadata.template,
            last_modified_by: ole_metadata.last_saved_by,
            revision: ole_metadata.revision_number,
            created: ole_metadata
                .create_time
                .map(litchi_core::metadata::Timestamp::Utc),
            modified: ole_metadata
                .last_saved_time
                .map(litchi_core::metadata::Timestamp::Utc),
            page_count: ole_metadata.num_pages,
            word_count: ole_metadata.num_words,
            character_count: ole_metadata.num_chars,
            character_count_with_spaces: None,
            editing_time_minutes: None,
            application: ole_metadata.creating_application,
            category: ole_metadata.category,
            company: ole_metadata.company,
            manager: ole_metadata.manager,
            content_status: None,
            content_type: None,
            version: None,
            last_printed: ole_metadata
                .last_printed_time
                .map(litchi_core::metadata::Timestamp::Utc),
            last_backup: None,
            hyperlink_base: None,
            security: ole_metadata.security,
            codepage: ole_metadata.codepage,
        }
    }
}

fn validate_vector_parts(scalar: Scalar, values: &[Value]) -> Result<(), OleError> {
    if !scalar.allows_vector() {
        return Err(invalid(
            "DECIMAL, INT, and UINT are not supported OLE vector scalar types",
        ));
    }
    if values.len() > MAX_ARRAY_ELEMENTS {
        return Err(invalid("OLE vector exceeds the element safety limit"));
    }
    if values
        .iter()
        .any(|value| !scalar.matches_vector_value(value))
    {
        return Err(invalid(
            "OLE vector contains a value with the wrong scalar type",
        ));
    }
    Ok(())
}

fn validate_array_parts(
    scalar: Scalar,
    dimensions: &[Dimension],
    values: &[Value],
) -> Result<(), OleError> {
    if !scalar.allows_array() {
        return Err(invalid(
            "I8, UI8, LPSTR, LPWSTR, FILETIME, CF, and CLSID are not supported OLE array scalar types",
        ));
    }
    if dimensions.is_empty() || dimensions.len() > MAX_ARRAY_DIMENSIONS {
        return Err(invalid("OLE array dimensions must contain 1..=31 entries"));
    }
    let expected = dimensions.iter().try_fold(1usize, |count, dimension| {
        count
            .checked_mul(
                usize::try_from(dimension.size)
                    .map_err(|_conversion_error| invalid("OLE array dimension is too large"))?,
            )
            .ok_or_else(|| invalid("OLE array element count overflows usize"))
    })?;
    if expected > MAX_ARRAY_ELEMENTS || values.len() > MAX_ARRAY_ELEMENTS {
        return Err(invalid("OLE array exceeds the element safety limit"));
    }
    if expected != values.len() {
        return Err(invalid(format!(
            "OLE array dimensions require {expected} values, got {}",
            values.len()
        )));
    }
    if values.iter().any(|value| !scalar.matches_value(value)) {
        return Err(invalid(
            "OLE array contains a value with the wrong scalar type",
        ));
    }
    Ok(())
}

fn scalar_of(property_value: &Value) -> Option<Scalar> {
    Some(match property_value {
        Value::I2(_) => Scalar::I2,
        Value::I4(_) => Scalar::I4,
        Value::R4(_) => Scalar::R4,
        Value::R8(_) => Scalar::R8,
        Value::Currency(_) => Scalar::Currency,
        Value::Date(_) => Scalar::Date,
        Value::Bstr(_) => Scalar::Bstr,
        Value::Error(_) => Scalar::Error,
        Value::Bool(_) => Scalar::Bool,
        Value::Decimal(_) => Scalar::Decimal,
        Value::I1(_) => Scalar::I1,
        Value::UI1(_) => Scalar::UI1,
        Value::UI2(_) => Scalar::UI2,
        Value::UI4(_) => Scalar::UI4,
        Value::I8(_) => Scalar::I8,
        Value::UI8(_) => Scalar::UI8,
        Value::Int(_) => Scalar::Int,
        Value::UInt(_) => Scalar::UInt,
        Value::Clsid(_) => Scalar::Clsid,
        Value::Lpstr(_) => Scalar::Lpstr,
        Value::Lpwstr(_) => Scalar::Lpwstr,
        Value::Filetime(_) => Scalar::Filetime,
        Value::Clipboard { .. } => Scalar::Clipboard,
        Value::Empty
        | Value::Null
        | Value::Blob(_)
        | Value::Stream(_)
        | Value::Storage(_)
        | Value::StreamedObject(_)
        | Value::StoredObject(_)
        | Value::VersionedStream(_)
        | Value::HeadingPairs(_)
        | Value::DocParts(_)
        | Value::Vector(_)
        | Value::Array(_)
        | Value::Unknown { .. } => return None,
    })
}

pub(crate) fn validate_indirect_value_for_property(
    property_identifier: u32,
    value: &Value,
) -> Result<(), OleError> {
    match value {
        Value::Stream(name)
        | Value::Storage(name)
        | Value::StreamedObject(name)
        | Value::StoredObject(name) => name.validate_for_property(property_identifier),
        Value::VersionedStream(value) => value.validate_for_property(property_identifier),
        _ => Ok(()),
    }
}

pub(crate) fn try_clone_property_value(property_value: &Value) -> Result<Value, OleError> {
    Ok(match property_value {
        Value::Empty => Value::Empty,
        Value::Null => Value::Null,
        Value::I1(value) => Value::I1(*value),
        Value::UI1(value) => Value::UI1(*value),
        Value::I2(value) => Value::I2(*value),
        Value::UI2(value) => Value::UI2(*value),
        Value::I4(value) => Value::I4(*value),
        Value::UI4(value) => Value::UI4(*value),
        Value::I8(value) => Value::I8(*value),
        Value::UI8(value) => Value::UI8(*value),
        Value::Int(value) => Value::Int(*value),
        Value::UInt(value) => Value::UInt(*value),
        Value::R4(value) => Value::R4(*value),
        Value::R8(value) => Value::R8(*value),
        Value::Currency(value) => Value::Currency(*value),
        Value::Date(value) => Value::Date(*value),
        Value::Bstr(value) => Value::Bstr(try_clone_string(value, "property value string")?),
        Value::Error(value) => Value::Error(*value),
        Value::Bool(value) => Value::Bool(*value),
        Value::Decimal(value) => Value::Decimal(*value),
        Value::Lpstr(value) => Value::Lpstr(try_clone_string(value, "property value string")?),
        Value::Lpwstr(value) => Value::Lpwstr(try_clone_string(value, "property value string")?),
        Value::Filetime(value) => Value::Filetime(*value),
        Value::Blob(value) => Value::Blob(try_copy_bytes(value, "property value blob")?),
        Value::Clipboard { format, data } => Value::Clipboard {
            format: *format,
            data: try_copy_bytes(data, "property value clipboard data")?,
        },
        Value::Clsid(value) => Value::Clsid(*value),
        Value::Stream(value) => Value::Stream(value.clone()),
        Value::Storage(value) => Value::Storage(value.clone()),
        Value::StreamedObject(value) => Value::StreamedObject(value.clone()),
        Value::StoredObject(value) => Value::StoredObject(value.clone()),
        Value::VersionedStream(value) => Value::VersionedStream(VersionedStream {
            version_guid: value.version_guid,
            stream_name: try_clone_string(&value.stream_name, "indirect property name")?,
        }),
        Value::HeadingPairs(value) => Value::HeadingPairs(value.try_clone()?),
        Value::DocParts(value) => Value::DocParts(value.try_clone()?),
        Value::Vector(vector) => {
            let mut cloned = try_vec_with_capacity(vector.values.len(), "property value vector")?;
            for value in &vector.values {
                cloned.push(try_clone_property_value(value)?);
            }
            Value::Vector(Vector::new(vector.scalar, cloned)?)
        },
        Value::Array(array) => Value::Array(Array::new(
            array.scalar,
            try_clone_vec(&array.dimensions, "property array dimensions")?,
            {
                let mut values =
                    try_vec_with_capacity(array.values.len(), "property array values")?;
                for value in &array.values {
                    values.push(try_clone_property_value(value)?);
                }
                values
            },
        )?),
        Value::Unknown { variant_type, data } => Value::Unknown {
            variant_type: *variant_type,
            data: try_copy_bytes(data, "unknown property value")?,
        },
    })
}

pub(crate) fn try_clone_property_set(section: &Section) -> Result<Section, OleError> {
    let mut dictionary =
        try_hash_map_with_capacity(section.dictionary.len(), "property dictionary")?;
    for (identifier, name) in &section.dictionary {
        dictionary.insert(
            *identifier,
            try_clone_string(name, "property dictionary name")?,
        );
    }

    let mut properties = try_hash_map_with_capacity(section.properties.len(), "property values")?;
    for (identifier, value) in &section.properties {
        properties.insert(*identifier, try_clone_property_value(value)?);
    }

    Ok(Section {
        format_identifier: section.format_identifier,
        codepage: section.codepage,
        dictionary,
        properties,
        property_order: try_clone_vec(&section.property_order, "property order")?,
        dictionary_order: try_clone_vec(&section.dictionary_order, "dictionary order")?,
        opaque_dictionary: section
            .opaque_dictionary
            .as_ref()
            .map(|opaque| {
                Ok::<_, OleError>(OpaqueDictionary {
                    bytes: try_copy_bytes(&opaque.bytes, "opaque property dictionary")?,
                    codepage: opaque.codepage,
                })
            })
            .transpose()?,
    })
}

fn allocation(resource: &'static str, source: std::collections::TryReserveError) -> OleError {
    OleError::Allocation { resource, source }
}

pub(crate) fn try_vec_with_capacity<T>(
    capacity: usize,
    resource: &'static str,
) -> Result<Vec<T>, OleError> {
    let mut values = Vec::new();
    values
        .try_reserve_exact(capacity)
        .map_err(|source| allocation(resource, source))?;
    Ok(values)
}

pub(crate) fn try_hash_map_with_capacity<K, V>(
    capacity: usize,
    resource: &'static str,
) -> Result<HashMap<K, V>, OleError>
where
    K: Eq + Hash,
{
    let mut values = HashMap::new();
    values
        .try_reserve(capacity)
        .map_err(|source| allocation(resource, source))?;
    Ok(values)
}

pub(crate) fn try_hash_set_with_capacity<T>(
    capacity: usize,
    resource: &'static str,
) -> Result<HashSet<T>, OleError>
where
    T: Eq + Hash,
{
    let mut values = HashSet::new();
    values
        .try_reserve(capacity)
        .map_err(|source| allocation(resource, source))?;
    Ok(values)
}

pub(crate) fn try_clone_vec<T: Clone>(
    source: &[T],
    resource: &'static str,
) -> Result<Vec<T>, OleError> {
    let mut values = try_vec_with_capacity(source.len(), resource)?;
    values.extend(source.iter().cloned());
    Ok(values)
}

pub(crate) fn try_copy_bytes(source: &[u8], resource: &'static str) -> Result<Vec<u8>, OleError> {
    let mut values = try_vec_with_capacity(source.len(), resource)?;
    values.extend_from_slice(source);
    Ok(values)
}

pub(crate) fn try_clone_string(source: &str, resource: &'static str) -> Result<String, OleError> {
    let mut value = String::new();
    value
        .try_reserve_exact(source.len())
        .map_err(|allocation_error| allocation(resource, allocation_error))?;
    value.push_str(source);
    Ok(value)
}

pub(crate) fn checked_u32(value: usize, description: &str) -> Result<u32, OleError> {
    u32::try_from(value).map_err(|_conversion_error| invalid(format!("{description} exceeds u32")))
}

pub(crate) fn checked_add(
    value: usize,
    additional: usize,
    description: &str,
) -> Result<usize, OleError> {
    value
        .checked_add(additional)
        .ok_or_else(|| invalid(format!("{description} overflow")))
}

pub(crate) fn checked_mul(
    value: usize,
    multiplier: usize,
    description: &str,
) -> Result<usize, OleError> {
    value
        .checked_mul(multiplier)
        .ok_or_else(|| invalid(format!("{description} overflow")))
}

pub(crate) fn align4_len(value: usize, description: &str) -> Result<usize, OleError> {
    checked_add(value, 3, description).map(|aligned| aligned & !3)
}

pub(crate) fn valid_property_identifier(identifier: u32) -> bool {
    matches!(
        identifier,
        PID_DICTIONARY | PID_CODEPAGE | PID_LOCALE | PID_BEHAVIOR
    ) || (2..=MAX_NAMED_PROPERTY_ID).contains(&identifier)
}

pub(crate) fn valid_named_property_identifier(identifier: u32) -> bool {
    (2..=MAX_NAMED_PROPERTY_ID).contains(&identifier)
}

pub(crate) fn validate_property_name(name: &str) -> Result<(), OleError> {
    if name.is_empty() || name.chars().any(|value| value == '\0') {
        Err(invalid("Property names must be nonempty and NUL-free"))
    } else {
        Ok(())
    }
}

fn indirect_property_identifier(name: &str) -> Result<u32, OleError> {
    let bytes = name.as_bytes();
    if bytes.len() < 4 || !bytes[..4].eq_ignore_ascii_case(b"prop") {
        return Err(invalid("Indirect property name must start with 'prop'"));
    }
    let digits = &name[4..];
    if digits.is_empty() || !digits.bytes().all(|byte| byte.is_ascii_digit()) {
        return Err(invalid(
            "Indirect property name must contain a decimal property identifier",
        ));
    }
    let identifier = digits
        .parse::<u32>()
        .map_err(|_parse_error| invalid("Indirect property identifier is too large"))?;
    if !valid_named_property_identifier(identifier) {
        return Err(invalid(
            "Indirect property name cannot reference a special property",
        ));
    }
    Ok(identifier)
}

fn make_indirect_property_name(identifier: u32) -> Result<String, OleError> {
    if !valid_named_property_identifier(identifier) {
        return Err(invalid(
            "Versioned stream property identifier must be a non-special property",
        ));
    }
    let mut name = String::new();
    name.try_reserve_exact(14)
        .map_err(|source| allocation("indirect property name", source))?;
    name.write_fmt(format_args!("prop{identifier}"))
        .map_err(|_format_error| invalid("Could not construct indirect property name"))?;
    Ok(name)
}

pub(crate) fn invalid(message: impl Into<String>) -> OleError {
    OleError::InvalidFormat(message.into())
}
