//! Placeholder roles in presentation page layouts.

use super::{Result, invalid};

/// Standard placeholder role from the ODF `presentation-classes` vocabulary.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Role {
    Title,
    Outline,
    Subtitle,
    Text,
    Graphic,
    Object,
    Chart,
    Table,
    OrganizationChart,
    Page,
    Notes,
    Handout,
    Header,
    Footer,
    DateTime,
    PageNumber,
}

impl Role {
    pub(super) fn parse(value: &str) -> Result<Self> {
        Ok(match value {
            "title" => Self::Title,
            "outline" => Self::Outline,
            "subtitle" => Self::Subtitle,
            "text" => Self::Text,
            "graphic" => Self::Graphic,
            "object" => Self::Object,
            "chart" => Self::Chart,
            "table" => Self::Table,
            "orgchart" => Self::OrganizationChart,
            "page" => Self::Page,
            "notes" => Self::Notes,
            "handout" => Self::Handout,
            "header" => Self::Header,
            "footer" => Self::Footer,
            "date-time" => Self::DateTime,
            "page-number" => Self::PageNumber,
            _ => {
                return invalid(format!(
                    "unsupported presentation placeholder class '{value}'"
                ));
            },
        })
    }

    #[must_use]
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Title => "title",
            Self::Outline => "outline",
            Self::Subtitle => "subtitle",
            Self::Text => "text",
            Self::Graphic => "graphic",
            Self::Object => "object",
            Self::Chart => "chart",
            Self::Table => "table",
            Self::OrganizationChart => "orgchart",
            Self::Page => "page",
            Self::Notes => "notes",
            Self::Handout => "handout",
            Self::Header => "header",
            Self::Footer => "footer",
            Self::DateTime => "date-time",
            Self::PageNumber => "page-number",
        }
    }
}
