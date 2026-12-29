//! Resolve the font that Excel uses to measure columns.

use litchi_ooxml_common::xml::unqualified_attribute_value;
use litchi_xlsx::raw::namespace::is_spreadsheetml_name;
use litchi_xlsx::style::stylesheet::{Font, Styles};
use quick_xml::events::Event;
use quick_xml::reader::NsReader;

/// Normal is identified by its built-in ID, even when renamed or localized.
/// Its xfId indexes cellStyleXfs, independently of the formats of cells.
fn normal_index(xml: &[u8]) -> Option<usize> {
    let mut reader = NsReader::from_reader(xml);
    reader.config_mut().expand_empty_elements = true;
    let mut depth = 0;
    let mut styles = false;
    let mut normal = None;
    loop {
        let decoder = reader.decoder();
        match reader.read_resolved_event().ok()? {
            (ns, Event::Start(tag)) => {
                if depth == 1 {
                    styles = is_spreadsheetml_name(&ns, tag.name(), b"cellStyles");
                } else if depth == 2
                    && styles
                    && is_spreadsheetml_name(&ns, tag.name(), b"cellStyle")
                {
                    let attr = |key: &[u8]| unqualified_attribute_value(&tag, key, decoder).ok();
                    if let Some(builtin) = attr(b"builtinId")?
                        && builtin.trim().parse::<u32>().ok()? == 0
                    {
                        if normal.is_some() {
                            return None;
                        }
                        normal = Some(attr(b"xfId")??.trim().parse().ok()?);
                    }
                }
                depth += 1;
            },
            (_, Event::End(_)) => depth -= 1,
            (_, Event::Eof) => return normal,
            _ => {},
        }
    }
}

pub(super) fn font(xml: &[u8]) -> Option<Font> {
    let xml = litchi_ooxml_common::mce::process_ooxml(xml).ok()?;
    let mut styles = Styles::parse(std::str::from_utf8(&xml).ok()?).ok()?;
    let index = normal_index(&xml)?;
    let font_id = styles.cell_styles.get(index)?.font_id?;
    Some(std::mem::take(styles.fonts.get_mut(font_id as usize)?))
}
