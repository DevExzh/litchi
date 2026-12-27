//! Attribute preflight for the same markup that will be written to the part.

use std::fmt;

use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{Reader, events::Event};

use crate::{Error, LimitKind, Result};

use super::AxisField;

pub(super) fn xml_index(field: &AxisField) -> Result<i32> {
    if field.x == AxisField::DATA_LAYOUT.x {
        Ok(-2)
    } else {
        i32::try_from(field.x).map_err(|_| {
            crate::error::invalid("PivotTable axis field exceeds the signed field index range")
        })
    }
}

pub(super) struct PivotXml {
    buffer: String,
    count: Option<Result<usize>>,
}

impl PivotXml {
    pub(super) fn render(
        capacity: usize,
        maximum: Option<usize>,
        emit: impl Fn(&mut Self) -> Result<()>,
    ) -> Result<String> {
        let mut xml = Self {
            buffer: String::with_capacity(capacity),
            count: maximum.map(|_| Ok(0)),
        };
        if let Some(maximum) = maximum {
            emit(&mut xml)?;
            xml.count_chunk();
            if let Some(required) = xml.count.take().transpose()?
                && required > maximum
            {
                return Err(Error::limit(LimitKind::XmlAttributes, required, maximum));
            }
        }
        emit(&mut xml)?;
        Ok(xml.buffer)
    }

    pub(super) fn push_str(&mut self, value: &str) {
        // The writer escapes every attribute value. A new tag after a closing
        // angle bracket therefore starts at a complete XML token boundary.
        if self.count.is_some()
            && self.buffer.len() >= 16 * 1024
            && value.starts_with('<')
            && self.buffer.ends_with('>')
        {
            self.count_chunk();
        }
        self.buffer.push_str(value);
    }

    pub(super) fn push(&mut self, ch: char) {
        self.buffer.push(ch);
    }

    fn count_chunk(&mut self) {
        if let Some(Ok(total)) = &mut self.count {
            let mut reader = Reader::from_str(&self.buffer);
            // A start and its matching end may occur in different chunks.
            reader.config_mut().allow_unmatched_ends = true;
            reader.config_mut().check_end_names = false;
            loop {
                match reader.read_event() {
                    Ok(Event::Start(tag) | Event::Empty(tag)) => {
                        *total += tag.unchecked_attributes().count();
                    },
                    Ok(Event::Eof) => break,
                    Ok(_) => {},
                    Err(error) => {
                        self.count = Some(Err(crate::error::malformed(error)));
                        break;
                    },
                }
            }
        }
        self.buffer.clear();
    }
}

impl fmt::Write for PivotXml {
    fn write_str(&mut self, value: &str) -> fmt::Result {
        self.push_str(value);
        Ok(())
    }
}
