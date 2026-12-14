//! Vary one attribute at a time so an earlier parse failure never masks
//! the behavior of another spelling in the same document.
use litchi_opc::{OpcPackage, PackURI};
use quick_xml::events::Event;
use std::io::Cursor;

pub(super) fn variants(
    input: &[u8],
    part: &str,
    local: &str,
    key: &str,
    value: &str,
) -> [String; 3] {
    let mut package = OpcPackage::from_bytes(input, Default::default()).unwrap();
    let name = PackURI::new(format!("/{part}")).unwrap();
    let xml = package.get_part(&name).unwrap().blob_arc();
    let origin = litchi_core::xml::ReaderOrigin::of(xml.as_slice());
    let mut reader = quick_xml::Reader::from_reader(xml.as_slice());
    let start = loop {
        let at = origin.offset(reader.buffer_position()).unwrap();
        match reader.read_event().unwrap() {
            Event::Start(tag) | Event::Empty(tag)
                if tag.local_name().as_ref() == local.as_bytes() =>
            {
                if !tag
                    .try_get_attribute(key)
                    .unwrap()
                    .is_some_and(|a| a.value.as_ref() == value.as_bytes())
                {
                    continue;
                }
                let end = origin.offset(reader.buffer_position()).unwrap();
                let text = std::str::from_utf8(&xml[at..end]).unwrap();
                if let Some(pos) = ['"', '\''].into_iter().find_map(|quote| {
                    text.find(&format!(" {key}={quote}{value}{quote}"))
                        .map(|i| i + key.len() + 3)
                }) {
                    break at + pos;
                }
            },
            Event::Eof => panic!("missing {part} {local}@{key}={value}"),
            _ => {},
        }
    };
    let first = value.as_bytes()[0];
    let escaped = format!("&#{first};{}", &value[1..]);
    [
        format!(" &#9;{value} &#10;"),
        escaped.clone(),
        format!("&#160;{escaped}&#x2003;"),
    ]
    .map(|spelling| {
        let mut data = xml.to_vec();
        data.splice(start..start + value.len(), spelling.bytes());
        package.get_part_mut(&name).unwrap().set_blob(data);
        let mut output = Vec::new();
        package.write_to(Cursor::new(&mut output)).unwrap();
        super::projection(&output)
    })
}
