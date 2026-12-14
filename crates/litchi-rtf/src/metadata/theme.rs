//! Inert RTF document-theme payloads.

use std::borrow::Cow;

pub(crate) const MAX_THEME_DATA_BYTES: usize = 16 * 1_048_576;
pub(crate) const MAX_COLOR_SCHEME_MAPPING_BYTES: usize = 1_048_576;

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DocumentTheme<'a> {
    pub data: Cow<'a, [u8]>,
    pub color_scheme_mapping: Option<Cow<'a, [u8]>>,
}

impl<'a> DocumentTheme<'a> {
    ///
    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn new(
        data: Cow<'a, [u8]>,
        color_scheme_mapping: Option<Cow<'a, [u8]>>,
    ) -> crate::Result<Self> {
        let theme = Self {
            data,
            color_scheme_mapping,
        };
        theme.validate()?;
        Ok(theme)
    }

    pub(crate) fn validate(&self) -> crate::Result<()> {
        if self.data.is_empty() {
            return Err(crate::Error::MalformedDocument(
                "RTF theme data cannot be empty".to_string(),
            ));
        }
        crate::error::Ceiling::new("RTF theme data bytes", MAX_THEME_DATA_BYTES)
            .check(self.data.len())?;

        if self
            .color_scheme_mapping
            .as_ref()
            .is_some_and(|mapping| mapping.is_empty())
        {
            return Err(crate::Error::MalformedDocument(
                "RTF color-scheme mapping cannot be empty".to_string(),
            ));
        }
        if let Some(v) = self.color_scheme_mapping.as_ref() {
            crate::error::Ceiling::new(
                "RTF color scheme mapping bytes",
                MAX_COLOR_SCHEME_MAPPING_BYTES,
            )
            .check(v.len())?;
        }
        Ok(())
    }

    pub(crate) fn into_owned(self) -> DocumentTheme<'static> {
        DocumentTheme {
            data: Cow::Owned(self.data.into_owned()),
            color_scheme_mapping: self
                .color_scheme_mapping
                .map(|mapping| Cow::Owned(mapping.into_owned())),
        }
    }
}
