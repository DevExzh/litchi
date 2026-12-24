/// The package pseudo-partname, representing the package itself
pub const PACKAGE_URI: &str = "/";

/// The URI for the `[Content_Types].xml` part.
pub const CONTENT_TYPES_URI: &str = "/[Content_Types].xml";

/// Provides the `PackURI` value type and utilities for working with package URIs.
///
/// A `PackURI` represents a part name within an OPC package, following the URI format
/// defined by the Open Packaging Conventions specification.
/// Represents a package URI, which is a partname within an OPC package.
///
/// `PackURIs` always begin with a forward slash and use forward slashes as path separators,
/// following the OPC specification. They provide access to various components like
/// the base URI (directory), filename, extension, and index.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct PackURI {
    /// The full pack URI string (e.g., "/word/document.xml")
    uri: String,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum PartNameConflict {
    Duplicate,
    Equivalent,
    Derived,
}

impl PackURI {
    /// Create a new `PackURI` from a string.
    ///
    /// # Arguments
    /// * `uri` - The URI string, which must begin with a forward slash
    ///
    /// # Returns
    /// * `Ok(PackURI)` if the URI is valid
    /// * `Err` if the URI is not a canonical, fragment-free package path
    ///
    /// # Errors
    /// Returns a [`PackUriError`] if `uri` is not a canonical, fragment-free
    /// package path (for example a missing leading slash, dot segments,
    /// unencoded spaces, or invalid percent-encoding).
    #[inline(never)]
    pub fn new<S: Into<String>>(uri: S) -> Result<Self, PackUriError> {
        Self::from_candidate(uri.into())
    }

    // Outlined, like the conversion above, so that the checks are compiled
    // once and not again for each argument type and calling crate.
    #[inline(never)]
    fn from_candidate(candidate: String) -> Result<Self, PackUriError> {
        if candidate.strip_prefix('/').is_some_and(simple_segments) {
            return Ok(Self { uri: candidate });
        }
        if !candidate.starts_with('/') {
            return Err(PackUriError::new(
                PackUriErrorKind::MissingLeadingSlash,
                candidate,
            ));
        }
        if candidate == "/" {
            return Ok(PackURI { uri: candidate });
        }
        if candidate == CONTENT_TYPES_URI {
            return Ok(PackURI { uri: candidate });
        }
        if candidate.ends_with('/') {
            return Err(PackUriError::new(
                PackUriErrorKind::TrailingSlash,
                candidate,
            ));
        }
        if candidate.contains("//") {
            return Err(PackUriError::new(PackUriErrorKind::EmptySegment, candidate));
        }
        if candidate.contains('\\') {
            return Err(PackUriError::new(PackUriErrorKind::Backslash, candidate));
        }
        if candidate.contains(['?', '#']) {
            return Err(PackUriError::new(
                PackUriErrorKind::QueryOrFragment,
                candidate,
            ));
        }
        if candidate
            .chars()
            .any(|character| character.is_control() || character == ' ')
        {
            return Err(PackUriError::new(
                PackUriErrorKind::UnencodedSpaceOrControl,
                candidate,
            ));
        }
        if candidate
            .split('/')
            .skip(1)
            .any(|part| matches!(part, "." | ".."))
        {
            return Err(PackUriError::new(PackUriErrorKind::DotSegment, candidate));
        }
        Self::validate_percent_encoding(&candidate)?;
        for segment in candidate.split('/').skip(1) {
            if segment.ends_with('.') {
                return Err(PackUriError::new(
                    PackUriErrorKind::SegmentEndsWithDot,
                    candidate,
                ));
            }
            if !segment.as_bytes().iter().any(|byte| *byte != b'.') {
                return Err(PackUriError::new(
                    PackUriErrorKind::DotOnlySegment,
                    candidate,
                ));
            }
        }
        Ok(PackURI { uri: candidate })
    }

    /// Create a `PackURI` from a relative reference and a base URI.
    ///
    /// This translates a relative reference (like "../styles.xml") onto a base URI
    /// (like "/word") to produce an absolute `PackURI` (like "/styles.xml").
    ///
    /// # Arguments
    /// * `base_uri` - The base URI to resolve from
    /// * `relative_ref` - The relative reference to resolve
    ///
    /// # Errors
    /// Returns a [`PackUriError`] if `relative_ref` is empty, absolute, uses
    /// backslashes, contains a query or fragment, escapes the package root,
    /// or does not otherwise resolve to a canonical package path.
    pub fn from_rel_ref(base_uri: &str, relative_ref: &str) -> Result<Self, PackUriError> {
        // An absolute target starts at the package root. For a directory
        // base, accept one existing separator before joining the target.
        let (base, target) = relative_ref
            .strip_prefix('/')
            .map_or((base_uri, relative_ref), |path| ("/", path));
        if simple_segments(target)
            && (base == "/"
                || base
                    .strip_prefix('/')
                    .is_some_and(|dir| simple_segments(dir.strip_suffix('/').unwrap_or(dir))))
        {
            return Ok(Self {
                uri: Self::join_paths(base, target),
            });
        }
        if relative_ref.is_empty() {
            return Err(PackUriError::new(
                PackUriErrorKind::EmptyTarget,
                relative_ref,
            ));
        }
        if relative_ref.contains('\\') {
            return Err(PackUriError::new(
                PackUriErrorKind::TargetBackslash,
                relative_ref,
            ));
        }
        if relative_ref.contains(['?', '#']) {
            return Err(PackUriError::new(
                PackUriErrorKind::TargetQueryOrFragment,
                relative_ref,
            ));
        }
        if relative_ref
            .split('/')
            .next()
            .is_some_and(|first| first.contains(':'))
        {
            return Err(PackUriError::new(
                PackUriErrorKind::TargetAbsoluteUri,
                relative_ref,
            ));
        }
        // Join the paths using POSIX-style path manipulation
        let joined = if relative_ref.starts_with('/') {
            relative_ref.to_string()
        } else {
            Self::join_paths(base_uri, relative_ref)
        };
        let normalized = Self::normalize_path(&joined)?;
        Self::new(normalized)
    }

    /// Get the base URI (directory portion) of this `PackURI`.
    ///
    /// For example, "/ppt/slides" for "/ppt/slides/slide1.xml".
    /// For the package pseudo-partname "/", returns "/".
    #[must_use]
    pub fn base_uri(&self) -> &str {
        if self.uri == "/" {
            return "/";
        }

        if let Some(pos) = self.uri.rfind('/') {
            if pos == 0 { "/" } else { &self.uri[..pos] }
        } else {
            "/"
        }
    }

    /// Get the filename portion of this `PackURI`.
    ///
    /// For example, "slide1.xml" for "/ppt/slides/slide1.xml".
    /// For the package pseudo-partname "/", returns an empty string.
    #[must_use]
    pub fn filename(&self) -> &str {
        if let Some(pos) = self.uri.rfind('/') {
            &self.uri[pos + 1..]
        } else {
            ""
        }
    }

    /// Get the extension portion of this `PackURI`.
    ///
    /// For example, "xml" for "/word/document.xml" (note: no leading period).
    #[must_use]
    pub fn ext(&self) -> &str {
        let filename = self.filename();
        if let Some(pos) = filename.rfind('.') {
            &filename[pos + 1..]
        } else {
            ""
        }
    }

    /// Get the partname index for tuple partnames, or None for singleton partnames.
    ///
    /// For example, returns 21 for "/ppt/slides/slide21.xml" and None for "/ppt/presentation.xml".
    #[must_use]
    pub fn idx(&self) -> Option<u32> {
        let filename = self.filename();
        if filename.is_empty() {
            return None;
        }

        // Remove extension to get the name part
        let name_part = if let Some(pos) = filename.rfind('.') {
            &filename[..pos]
        } else {
            filename
        };

        // Try to extract numeric suffix (e.g., "slide21" -> 21)
        let mut digit_start = None;
        for (i, c) in name_part.chars().enumerate() {
            if c.is_ascii_digit() {
                if digit_start.is_none() {
                    digit_start = Some(i);
                }
            } else if digit_start.is_some() {
                // Reset if we encounter a non-digit after digits
                digit_start = None;
            }
        }

        // Parse the numeric suffix if found
        if let Some(start) = digit_start
            && start > 0
            && start < name_part.len()
        {
            return name_part[start..].parse::<u32>().ok();
        }

        None
    }

    /// Get the membername (URI with leading slash stripped).
    ///
    /// This is the form used as the Zip file membername for the package item.
    /// Returns an empty string for the package pseudo-partname "/".
    #[must_use]
    pub fn membername(&self) -> &str {
        if self.uri == "/" { "" } else { &self.uri[1..] }
    }

    /// Get the relative reference from a base URI to this `PackURI`.
    ///
    /// For example, PackURI("/ppt/slideLayouts/slideLayout1.xml") would return
    /// "../slideLayouts/slideLayout1.xml" for `base_uri` "/ppt/slides".
    #[must_use]
    pub fn relative_ref(&self, base_uri: &str) -> String {
        // Special case for root base URI
        if base_uri == "/" {
            return self.membername().to_string();
        }

        // Calculate relative path
        let from_parts: Vec<&str> = base_uri.split('/').filter(|s| !s.is_empty()).collect();
        let to_parts: Vec<&str> = self.uri.split('/').filter(|s| !s.is_empty()).collect();

        // Find common prefix length
        let common = from_parts
            .iter()
            .zip(to_parts.iter())
            .take_while(|(a, b)| a == b)
            .count();

        // Build relative path
        let mut result = String::new();

        // Add "../" for each part in from_parts after common prefix
        for _ in common..from_parts.len() {
            result.push_str("../");
        }

        // Add parts from to_parts after common prefix
        for (i, part) in to_parts.iter().enumerate().skip(common) {
            if i > common {
                result.push('/');
            }
            result.push_str(part);
        }

        result
    }

    /// Return the byte length of [`Self::relative_ref`] without allocating it.
    ///
    /// Callers that admit a relationship target under a byte budget can use
    /// this before constructing the target string. The calculation follows
    /// [`Self::relative_ref`] exactly and only borrows the URI segments.
    #[must_use]
    pub fn relative_ref_len(&self, base_uri: &str) -> usize {
        if base_uri == "/" {
            return self.membername().len();
        }

        let from_parts = base_uri.split('/').filter(|part| !part.is_empty());
        let to_parts = self.uri.split('/').filter(|part| !part.is_empty());
        let common = from_parts
            .clone()
            .zip(to_parts.clone())
            .take_while(|(from, to)| from == to)
            .count();
        let parent_segments = from_parts.count().saturating_sub(common);
        let target_length = to_parts.clone().skip(common).map(str::len).sum::<usize>();
        parent_segments
            .saturating_mul(3)
            .saturating_add(target_length)
            .saturating_add(to_parts.skip(common).count().saturating_sub(1))
    }

    /// Get the `PackURI` of the .rels part corresponding to this `PackURI`.
    ///
    /// For example, "/word/_rels/document.xml.rels" for "/word/document.xml".
    ///
    /// # Errors
    /// Returns a [`PackUriError`] if the constructed `.rels` URI is not a valid
    /// `PackURI`.
    pub fn rels_uri(&self) -> Result<PackURI, PackUriError> {
        let split = self
            .uri
            .rfind('/')
            .expect("a part name starts with a slash")
            + 1;
        let mut uri = String::with_capacity(self.uri.len() + "_rels/.rels".len());
        uri.push_str(&self.uri[..split]);
        uri.push_str("_rels/");
        uri.push_str(&self.uri[split..]);
        uri.push_str(".rels");
        // All existing segments were validated at construction, apart from
        // the reserved content-types pseudo-part with its literal brackets.
        if self.as_str() == CONTENT_TYPES_URI {
            return Self::new(uri);
        }
        Ok(Self { uri })
    }

    /// Get the full URI string.
    #[must_use]
    pub fn as_str(&self) -> &str {
        &self.uri
    }

    /// Whether two part names are equivalent under OPC's ASCII case-insensitive rule.
    #[must_use]
    pub fn is_equivalent_to(&self, other: &Self) -> bool {
        self.uri.eq_ignore_ascii_case(&other.uri)
    }

    pub(crate) fn conflict_with(&self, other: &Self) -> Option<PartNameConflict> {
        if self.uri == other.uri {
            return Some(PartNameConflict::Duplicate);
        }
        if self.is_equivalent_to(other) {
            return Some(PartNameConflict::Equivalent);
        }
        if is_derived_name(&self.uri, &other.uri) || is_derived_name(&other.uri, &self.uri) {
            return Some(PartNameConflict::Derived);
        }
        None
    }

    /// Ordinary targets keep the joined string. Reserve its full byte length
    /// so appending the target never reallocates the directory prefix.
    fn join_paths(base: &str, rel: &str) -> String {
        let needs_slash = !base.ends_with('/');
        let mut joined = String::with_capacity(base.len() + usize::from(needs_slash) + rel.len());
        joined.push_str(base);
        if needs_slash {
            joined.push('/');
        }
        joined.push_str(rel);
        joined
    }

    /// Helper function to normalize a path (resolve ".." and ".")
    fn normalize_path(path: &str) -> Result<String, PackUriError> {
        let mut parts = Vec::new();

        for part in path.split('/') {
            match part {
                "" | "." => {
                    // Skip empty and current directory markers
                    if parts.is_empty() {
                        // Keep leading slash
                        parts.push("");
                    }
                },
                ".." => {
                    // Go up one directory
                    if parts.len() > 1 {
                        parts.pop();
                    } else {
                        return Err(PackUriError::new(PackUriErrorKind::TargetEscapesRoot, path));
                    }
                },
                _ => {
                    parts.push(part);
                },
            }
        }

        // Handle root case
        if parts.is_empty() || (parts.len() == 1 && parts[0].is_empty()) {
            return Ok("/".to_string());
        }

        Ok(parts.join("/"))
    }

    fn validate_percent_encoding(uri: &str) -> Result<(), PackUriError> {
        let bytes = uri.as_bytes();
        let mut index = 0usize;
        while index < bytes.len() {
            if bytes[index] == b'/' {
                index += 1;
                continue;
            }
            if bytes[index] != b'%' {
                if !is_pchar(bytes[index]) {
                    return Err(PackUriError::new(PackUriErrorKind::InvalidCharacter, uri));
                }
                index += 1;
                continue;
            }
            let encoded = bytes.get(index + 1..index + 3).ok_or_else(|| {
                PackUriError::new(PackUriErrorKind::IncompletePercentEncoding, uri)
            })?;
            if !encoded.iter().all(u8::is_ascii_hexdigit) {
                return Err(PackUriError::new(
                    PackUriErrorKind::InvalidPercentEncoding,
                    uri,
                ));
            }
            let decoded = (hex_value(encoded[0]) << 4) | hex_value(encoded[1]);
            if matches!(decoded, b'/' | b'\\') {
                return Err(PackUriError::new(PackUriErrorKind::EncodedSeparator, uri));
            }
            if is_unreserved(decoded) {
                return Err(PackUriError::new(PackUriErrorKind::EncodedUnreserved, uri));
            }
            index += 3;
        }
        Ok(())
    }
}

// Common archive member names need neither percent decoding nor dot-segment
// resolution. A single scan proves that every segment is an OPC part segment.
fn simple_segments(path: &str) -> bool {
    let mut previous = b'/';
    for byte in path.bytes() {
        if byte == b'/' {
            if matches!(previous, b'/' | b'.') {
                return false;
            }
        } else if !(byte.is_ascii_alphanumeric() || matches!(byte, b'_' | b'-' | b'.')) {
            return false;
        }
        previous = byte;
    }
    !matches!(previous, b'/' | b'.')
}

/// Why a candidate part name or relationship target is not a valid [`PackURI`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum PackUriErrorKind {
    /// The part name does not begin with `/`.
    MissingLeadingSlash,
    /// The part name ends with `/`.
    TrailingSlash,
    /// The part name contains an empty segment (`//`).
    EmptySegment,
    /// The part name uses a backslash separator.
    Backslash,
    /// The part name contains a query or fragment.
    QueryOrFragment,
    /// The part name contains an unencoded space or control character.
    UnencodedSpaceOrControl,
    /// The part name contains a `.` or `..` segment.
    DotSegment,
    /// The part name contains a character outside RFC 3986 `pchar`.
    InvalidCharacter,
    /// A `%` escape is truncated.
    IncompletePercentEncoding,
    /// A `%` escape is not followed by two hexadecimal digits.
    InvalidPercentEncoding,
    /// A `%` escape encodes `/` or `\`.
    EncodedSeparator,
    /// A `%` escape encodes an unreserved character.
    EncodedUnreserved,
    /// A segment ends with `.`.
    SegmentEndsWithDot,
    /// A segment consists only of dots.
    DotOnlySegment,
    /// A relationship target is empty.
    EmptyTarget,
    /// A relationship target uses a backslash separator.
    TargetBackslash,
    /// An internal relationship target contains a query or fragment.
    TargetQueryOrFragment,
    /// An internal relationship target is an absolute URI.
    TargetAbsoluteUri,
    /// A relationship target climbs above the package root.
    TargetEscapesRoot,
    /// The package root `/` was used where a Part name is required.
    PackageRoot,
    /// A generated-name prefix does not begin with `/`.
    GeneratedPrefixMissingSlash,
    /// A generated-name indexed prefix ends with `%`.
    GeneratedPrefixEndsWithPercent,
    /// A generated-name index range overflows.
    GeneratedIndexOverflow,
    /// A generated or derived name length overflows.
    NameLengthOverflow,
    /// A part-name template has no `%d` placeholder.
    TemplateMissingPlaceholder,
    /// A candidate part name is not valid UTF-8.
    InvalidUtf8,
    /// No free part name exists within the bounded search.
    NamesExhausted,
}

/// A rejected part name or relationship target.
///
/// The [`kind`](Self::kind) is the machine-readable cause; the
/// [`value`](Self::value) is the offending text when one exists.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PackUriError {
    kind: PackUriErrorKind,
    value: Box<str>,
}

impl PackUriError {
    /// Construct an error of `kind` for the offending `value`.
    #[must_use]
    pub fn new(kind: PackUriErrorKind, value: impl Into<String>) -> Self {
        Self {
            kind,
            value: value.into().into_boxed_str(),
        }
    }

    /// Return the cause.
    #[must_use]
    pub const fn kind(&self) -> PackUriErrorKind {
        self.kind
    }

    /// Return the offending text, empty when the cause has none.
    #[must_use]
    pub fn value(&self) -> &str {
        &self.value
    }
}

impl std::fmt::Display for PackUriError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        use PackUriErrorKind as K;
        let value = &self.value;
        match self.kind {
            K::MissingLeadingSlash => write!(f, "PackURI must begin with slash, got '{value}'"),
            K::TrailingSlash => write!(f, "PackURI must not end with slash, got '{value}'"),
            K::EmptySegment => write!(f, "PackURI must not contain empty segments, got '{value}'"),
            K::Backslash => write!(f, "PackURI must use forward slashes, got '{value}'"),
            K::QueryOrFragment => write!(
                f,
                "PackURI must not contain a query or fragment, got '{value}'"
            ),
            K::UnencodedSpaceOrControl => write!(
                f,
                "PackURI spaces and control characters must be percent-encoded, got '{value}'"
            ),
            K::DotSegment => write!(f, "PackURI must not contain dot segments, got '{value}'"),
            K::InvalidCharacter => write!(
                f,
                "PackURI contains a character outside RFC 3986 pchar, got '{value}'"
            ),
            K::IncompletePercentEncoding => write!(
                f,
                "PackURI contains incomplete percent encoding, got '{value}'"
            ),
            K::InvalidPercentEncoding => {
                write!(
                    f,
                    "PackURI contains invalid percent encoding, got '{value}'"
                )
            },
            K::EncodedSeparator => write!(
                f,
                "PackURI must not percent-encode path separators, got '{value}'"
            ),
            K::EncodedUnreserved => write!(
                f,
                "PackURI must not percent-encode unreserved characters, got '{value}'"
            ),
            K::SegmentEndsWithDot => {
                write!(f, "PackURI segments must not end with a dot, got '{value}'")
            },
            K::DotOnlySegment => write!(
                f,
                "PackURI segments must contain a non-dot character, got '{value}'"
            ),
            K::EmptyTarget => f.write_str("Relationship target must not be empty"),
            K::TargetBackslash => write!(
                f,
                "Relationship target must use forward slashes, got '{value}'"
            ),
            K::TargetQueryOrFragment => write!(
                f,
                "Internal relationship target must not contain a query or fragment, got '{value}'"
            ),
            K::TargetAbsoluteUri => write!(
                f,
                "Internal relationship target must not be an absolute URI, got '{value}'"
            ),
            K::TargetEscapesRoot => {
                write!(f, "Relationship target escapes the package root: '{value}'")
            },
            K::PackageRoot => f.write_str("the package root is not a Part URI"),
            K::GeneratedPrefixMissingSlash => write!(
                f,
                "generated OPC name prefix must begin with slash, got '{value}'"
            ),
            K::GeneratedPrefixEndsWithPercent => {
                f.write_str("generated OPC indexed prefixes cannot end with '%'")
            },
            K::GeneratedIndexOverflow => {
                f.write_str("generated OPC name index range overflows u64")
            },
            K::NameLengthOverflow => write!(f, "OPC part name length overflows: {value}"),
            K::TemplateMissingPlaceholder => f.write_str("Template must contain %d placeholder"),
            K::InvalidUtf8 => f.write_str("Invalid UTF-8 in partname"),
            K::NamesExhausted => f.write_str("Too many parts, cannot find next partname"),
        }
    }
}

impl std::error::Error for PackUriError {}

impl std::fmt::Display for PackURI {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "{}", self.uri)
    }
}

impl AsRef<str> for PackURI {
    fn as_ref(&self) -> &str {
        &self.uri
    }
}

fn is_unreserved(byte: u8) -> bool {
    byte.is_ascii_alphanumeric() || matches!(byte, b'-' | b'.' | b'_' | b'~')
}

fn is_pchar(byte: u8) -> bool {
    is_unreserved(byte)
        || matches!(
            byte,
            b'!' | b'$'
                | b'&'
                | b'\''
                | b'('
                | b')'
                | b'*'
                | b'+'
                | b','
                | b';'
                | b'='
                | b':'
                | b'@'
        )
}

fn is_derived_name(candidate: &str, base: &str) -> bool {
    candidate.len() > base.len()
        && candidate
            .get(..base.len())
            .is_some_and(|prefix| prefix.eq_ignore_ascii_case(base))
        && candidate.as_bytes().get(base.len()) == Some(&b'/')
}

fn hex_value(byte: u8) -> u8 {
    match byte {
        b'0'..=b'9' => byte - b'0',
        b'a'..=b'f' => byte - b'a' + 10,
        b'A'..=b'F' => byte - b'A' + 10,
        _ => 0,
    }
}

#[cfg(test)]
mod tests {
    #![allow(
        clippy::unwrap_used,
        clippy::expect_used,
        reason = "test assertions panic on failure by design"
    )]
    use super::*;

    #[test]
    fn test_packuri_new() {
        assert!(PackURI::new("/word/document.xml").is_ok());
        assert!(PackURI::new("word/document.xml").is_err());
    }

    #[test]
    fn rejects_ambiguous_or_noncanonical_part_names() {
        for invalid in [
            "/word/",
            "/word//document.xml",
            "/word/./document.xml",
            "/word/../document.xml",
            "/word\\document.xml",
            "/word/document.xml?query",
            "/word/document.xml#fragment",
            "/word/my document.xml",
            "/word/%document.xml",
            "/word/%2Fdocument.xml",
            "/word/%5cdocument.xml",
            "/word/%64ocument.xml",
            "/word/document.",
            "/word/.../document.xml",
            "/word/doc[1].xml",
            "/word/doc^1.xml",
            "/word/café.xml",
        ] {
            assert!(PackURI::new(invalid).is_err(), "accepted {invalid}");
        }
        assert!(PackURI::new("/word/my%20document.xml").is_ok());
        assert!(PackURI::new("/word/a!$&'()*+,;=:@.xml").is_ok());
        assert!(PackURI::new("/").is_ok());
    }

    #[test]
    fn detects_equivalent_and_derived_part_names() {
        let document = PackURI::new("/word/document.xml").unwrap();
        let equivalent = PackURI::new("/WORD/DOCUMENT.XML").unwrap();
        let derived = PackURI::new("/word/document.xml/image.gif").unwrap();
        assert!(document.is_equivalent_to(&equivalent));
        assert_eq!(
            document.conflict_with(&equivalent),
            Some(PartNameConflict::Equivalent)
        );
        assert_eq!(
            document.conflict_with(&derived),
            Some(PartNameConflict::Derived)
        );
    }

    #[test]
    fn resolves_internal_targets_without_allowing_root_escape() {
        assert_eq!(
            PackURI::from_rel_ref("/word", "styles/styles.xml")
                .unwrap()
                .as_str(),
            "/word/styles/styles.xml"
        );
        assert_eq!(
            PackURI::from_rel_ref("/word/charts", "../embeddings/data.bin")
                .unwrap()
                .as_str(),
            "/word/embeddings/data.bin"
        );
        assert!(PackURI::from_rel_ref("/", "../escape.xml").is_err());
        assert!(PackURI::from_rel_ref("/word", "https://example.com/a.xml").is_err());
        assert!(PackURI::from_rel_ref("/word", "document.xml#bookmark").is_err());
    }

    #[test]
    fn joins_relationship_targets_with_or_without_a_directory_separator() {
        for base in ["/xl", "/xl/"] {
            for (target, expected) in [
                ("worksheets/sheet1.xml", "/xl/worksheets/sheet1.xml"),
                ("./media/image%201.png", "/xl/media/image%201.png"),
                ("../docProps/core.xml", "/docProps/core.xml"),
            ] {
                assert_eq!(
                    PackURI::from_rel_ref(base, target).unwrap().as_str(),
                    expected
                );
            }
        }
        assert_eq!(
            PackURI::from_rel_ref("/", "xl/workbook.xml")
                .unwrap()
                .as_str(),
            "/xl/workbook.xml"
        );
    }

    #[test]
    fn test_base_uri() {
        let uri = PackURI::new("/ppt/slides/slide1.xml").unwrap();
        assert_eq!(uri.base_uri(), "/ppt/slides");

        let root = PackURI::new("/").unwrap();
        assert_eq!(root.base_uri(), "/");
    }

    #[test]
    fn test_filename() {
        let uri = PackURI::new("/ppt/slides/slide1.xml").unwrap();
        assert_eq!(uri.filename(), "slide1.xml");

        let root = PackURI::new("/").unwrap();
        assert_eq!(root.filename(), "");
    }

    #[test]
    fn test_ext() {
        let uri = PackURI::new("/word/document.xml").unwrap();
        assert_eq!(uri.ext(), "xml");
    }

    #[test]
    fn test_idx() {
        let uri = PackURI::new("/ppt/slides/slide21.xml").unwrap();
        assert_eq!(uri.idx(), Some(21));

        let presentation = PackURI::new("/ppt/presentation.xml").unwrap();
        assert_eq!(presentation.idx(), None);
    }

    #[test]
    fn test_membername() {
        let uri = PackURI::new("/word/document.xml").unwrap();
        assert_eq!(uri.membername(), "word/document.xml");

        let root = PackURI::new("/").unwrap();
        assert_eq!(root.membername(), "");
    }

    #[test]
    fn relative_ref_len_matches_the_allocating_writer() {
        for (uri, base) in [
            ("/word/document.xml", "/word"),
            ("/word/styles/styles.xml", "/word"),
            ("/word/embeddings/data.bin", "/word/charts"),
            ("/xl/workbook.xml", "/"),
        ] {
            let uri = PackURI::new(uri).unwrap();
            assert_eq!(uri.relative_ref_len(base), uri.relative_ref(base).len());
        }
    }
}
