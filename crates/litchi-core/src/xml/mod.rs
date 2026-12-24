mod attribute;
pub mod compact;
pub mod escape;
mod lexical;
pub mod origin;

pub use attribute::AttributeEscapes;
pub use compact::CompactnessKind;
pub use escape::*;
pub use lexical::{
    is_alphanumeric_name, is_alphanumeric_name_with_marks, is_ncname, is_ncname_char,
    is_ncname_start, is_xml_char, is_xml_name, is_xml_text,
};
pub use origin::ReaderOrigin;
