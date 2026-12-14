//! A reader of both legacy Office and OPC data can use the two public XML
//! APIs independently.

use litchi_ole_common::xml_attributes as ole;
use litchi_opc::xml_attributes as opc;
use quick_xml::events::BytesStart;
use quick_xml::events::attributes::{AttrError, Attributes};

trait AttributeSource {
    const SOURCE: &'static str;
}

impl AttributeSource for ole::CheckedAttributes<'_> {
    const SOURCE: &'static str = "ole";
}

impl AttributeSource for opc::CheckedAttributes<'_> {
    const SOURCE: &'static str = "opc";
}

#[test]
fn iterators_accept_distinct_downstream_implementations() {
    assert_eq!(ole::CheckedAttributes::SOURCE, "ole");
    assert_eq!(opc::CheckedAttributes::SOURCE, "opc");
}

struct Tag<'a>(BytesStart<'a>);

macro_rules! implement_reader {
    ($reader:ident) => {
        impl $reader::BytesStartExt for Tag<'_> {
            fn checked_attributes(&self) -> $reader::CheckedAttributes<'_> {
                $reader::BytesStartExt::checked_attributes(&self.0)
            }

            fn unchecked_attributes(&self) -> Attributes<'_> {
                $reader::BytesStartExt::unchecked_attributes(&self.0)
            }
        }
    };
}

implement_reader!(ole);
implement_reader!(opc);

#[test]
fn one_wrapper_can_implement_both_extension_traits() {
    let tag = Tag(BytesStart::from_content("e a='1' a='2' b='3'", 1));
    let mut legacy = ole::BytesStartExt::checked_attributes(&tag);
    let mut package = opc::BytesStartExt::checked_attributes(&tag);
    assert_eq!(legacy.next(), package.next());
    let duplicate = Some(Err(AttrError::Duplicated(8, 2)));
    assert_eq!(legacy.clone().next(), duplicate);
    assert_eq!(legacy.next(), duplicate);
    assert_eq!(package.next(), duplicate);
    assert!(legacy.next().is_none());
    assert!(package.next().is_none());
    assert_eq!(ole::BytesStartExt::unchecked_attributes(&tag).count(), 3);
    assert_eq!(opc::BytesStartExt::unchecked_attributes(&tag).count(), 3);
}
