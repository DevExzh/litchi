//! Direct SDT properties. Keep the outer control independent of any it contains.

use crate::namespace::{is_wordprocessing_namespace, word_attribute_value};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::BytesStart;
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;

/// Selection and display properties of a block content control.
#[derive(Clone, Debug, Default)]
#[non_exhaustive]
pub struct ControlDetails {
    /// Whether the control is displaying its placeholder.
    pub showing_placeholder: bool,
    /// Glossary document part name.
    pub placeholder: Option<String>,
    /// Whether a custom XML data binding is present.
    pub bound: bool,
    /// Checkbox state for a checkbox control.
    pub checked: Option<bool>,
    /// Display text and stored values in list order.
    pub items: Vec<(String, String)>,
    /// Last stored selection of a combo box or drop-down list.
    pub last_value: Option<String>,
    /// Selected date and time.
    pub date: Option<String>,
    /// Date display format.
    pub format: Option<String>,
    /// Calendar used to display the date.
    pub calendar: Option<String>,
    /// Language identifier used to display the date.
    pub language: Option<String>,
    /// Date mapping representation in custom XML.
    pub mapping: Option<String>,
}

#[derive(Default)]
pub(super) enum Group {
    #[default]
    Other,
    Date,
    List,
    Checkbox,
    Placeholder,
}

impl ControlDetails {
    pub(super) fn read(
        &mut self,
        group: &mut Group,
        direct: bool,
        tag: &BytesStart<'_>,
        reader: &NsReader<&[u8]>,
        ns: &ResolveResult<'_>,
    ) {
        let attr = |name: &[u8]| {
            word_attribute_value(tag, name, reader.decoder(), reader.resolver())
                .ok()
                .flatten()
        };
        let name = tag.local_name();
        let word = is_wordprocessing_namespace(ns);
        let checkbox = matches!(
            ns,
            ResolveResult::Bound(Namespace(
                b"http://schemas.microsoft.com/office/word/2010/wordml"
            ))
        );
        if direct {
            *group = Group::Other;
            if name.as_ref() == b"dataBinding"
                && (word
                    || matches!(
                        ns,
                        ResolveResult::Bound(Namespace(
                            b"http://schemas.microsoft.com/office/word/2012/wordml"
                        ))
                    ))
            {
                self.bound = true;
            }
            if checkbox && name.as_ref() == b"checkbox" {
                self.checked = Some(false);
                *group = Group::Checkbox;
            }
            if !word {
                return;
            }
            match name.as_ref() {
                b"showingPlcHdr" => {
                    self.showing_placeholder =
                        !matches!(attr(b"val").as_deref(), Some("false" | "0" | "off"))
                },
                b"placeholder" => *group = Group::Placeholder,
                b"date" => {
                    self.date = attr(b"fullDate");
                    *group = Group::Date;
                },
                b"comboBox" | b"dropDownList" => {
                    self.last_value = attr(b"lastValue");
                    *group = Group::List;
                },
                _ => {},
            }
        } else if word {
            match (group, name.as_ref()) {
                (Group::Date, b"dateFormat") => self.format = attr(b"val"),
                (Group::Date, b"calendar") => self.calendar = attr(b"val"),
                (Group::Date, b"lid") => self.language = attr(b"val"),
                (Group::Date, b"storeMappedDataAs") => self.mapping = attr(b"val"),
                (Group::Placeholder, b"docPart") => self.placeholder = attr(b"val"),
                (Group::List, b"listItem") => {
                    let value = attr(b"value").unwrap_or_default();
                    let display = attr(b"displayText").unwrap_or_else(|| value.clone());
                    self.items.push((display, value));
                },
                _ => {},
            }
        } else if checkbox && matches!(group, Group::Checkbox) && name.as_ref() == b"checked" {
            self.checked = Some(!tag.checked_attributes().flatten().any(|a| {
                let (namespace, local) = reader.resolver().resolve_attribute(a.key);
                local.as_ref() == b"val"
                    && &namespace == ns
                    && matches!(a.value.as_ref(), b"0" | b"false" | b"off")
            }));
        }
    }
}
