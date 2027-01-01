//! Explain drawing and text properties with no native binary representation.

use super::{Code, Error, FileFormat};

pub(super) fn property_error(key: &str, fallback: Error) -> Error {
    // [MS-PPT] 2.9.14–18 and [MS-ODRAW] 2.4.13.
    let error = if ["spacing", "kern", "cap", "strike", "highlight"]
        .iter()
        .any(|name| key.eq_ignore_ascii_case(name))
    {
        Error::new(
            Code::UnsupportedProperty,
            "PPT 97–2003 character records cannot store this property",
        )
    } else if key.eq_ignore_ascii_case("lineGradient") {
        Error::new(
            Code::UnsupportedProperty,
            "PPT 97–2003 lines support solid, pattern and texture fills only",
        )
    } else {
        fallback
    };
    error
        .with_format(FileFormat::Ppt)
        .with_property_wire(key.to_owned())
}

pub(super) fn lost_effect() -> Error {
    Error::new(
        Code::UnsupportedProperty,
        "the text edit would lose an animation target",
    )
    .with_property_wire("text")
    .with_format(FileFormat::Ppt)
}

pub(super) fn native_edit_error(error: litchi_ppt::package::edit::Error) -> Error {
    use litchi_ppt::package::edit::Error::Native;
    use litchi_ppt::slide_order::{Error::Refused, Refusal};
    let (key, reason, code) = match error {
        Native(litchi_ppt::slide_order::Error::Package(litchi_ppt::Error::DualFormat))
        | litchi_ppt::package::edit::Error::Package(litchi_ppt::Error::DualFormat) => {
            return Error::from(Native(Refused(Refusal::DualFormatSource)));
        },
        Native(litchi_ppt::slide_order::Error::Text(ref cause))
            if matches!(
                cause.as_ref(),
                litchi_ppt::text_edit::Error::Refused(
                    litchi_ppt::text_edit::Refusal::TextRangeDependency {
                        record: "VisualShapeAtom"
                    }
                )
            ) =>
        {
            return lost_effect();
        },
        Native(Refused(Refusal::MissingMasterDependency { .. })) => (
            "masterId",
            "choose a masterId from this presentation's slide masters",
            Code::UnsupportedProperty,
        ),
        Native(Refused(Refusal::UnsupportedSlideTransitionVisual { .. })) => (
            "transitionSpeed",
            "repair the missing, ambiguous or unrecognized slide transition in PowerPoint",
            Code::UnsupportedProperty,
        ),
        Native(Refused(Refusal::UnsupportedElement {
            element: "media playback",
            reason,
        })) => return super::unsupported_target(reason),
        Native(Refused(Refusal::UnsupportedElement {
            element: "shape order",
            reason,
        })) => ("zorder", reason, Code::UnsupportedProperty),
        Native(Refused(Refusal::InvalidElementValue {
            element: "shape order",
            reason,
        })) => ("zorder", reason, Code::InvalidValue),
        Native(Refused(Refusal::UnsupportedElement {
            element:
                key @ ("title" | "text" | "layout" | "src" | "gradient" | "opacity" | "fill" | "image"
                | "pattern" | "flipH" | "flipV" | "rotation" | "volume"),
            reason,
        })) => (key, reason, Code::UnsupportedProperty),
        Native(Refused(Refusal::InvalidElementValue {
            element: key @ ("src" | "title" | "text"),
            reason,
        })) => (key, reason, Code::InvalidValue),
        _ => return Error::from(error).with_format(FileFormat::Ppt),
    };
    Error::new(code, reason)
        .with_property_wire(key)
        .with_format(FileFormat::Ppt)
}

// Warning mode retries the command without the caller's original key.
pub(super) fn authored_key(error: Error, props: &crate::Props<'_>) -> Error {
    if let Some(name) = error.property_wire()
        && let Some((key, _)) = props.iter().find(|(k, _)| {
            k.eq_ignore_ascii_case(name)
                || (name == "masterId" && k.eq_ignore_ascii_case("master"))
                || (name == "layout" && k.eq_ignore_ascii_case("layoutType"))
                || (name == "transitionSpeed" && k.eq_ignore_ascii_case("transition"))
                || (name == "direction" && k.eq_ignore_ascii_case("dir"))
                || (name == "src" && k.eq_ignore_ascii_case("path"))
                || (name == "autoPlay" && k.eq_ignore_ascii_case("autoStart"))
        })
        && key.as_str() != name
    {
        return error.with_property_wire(key.as_str());
    }
    error
}
