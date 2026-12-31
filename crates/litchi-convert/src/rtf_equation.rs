//! Encode the Office Math emitted by the equation converter as Word RTF.
//! Only the converter's typed output can supply destination names.
use litchi_core::RGBColor;
use litchi_equation::{Limits, OmmlHost, latex_to_omml};
use roxmltree::Node;
use std::io::Write;

fn val<'a>(node: Node<'a, '_>) -> Option<&'a str> {
    node.attributes()
        .find(|a| a.name() == "val")
        .map(|a| a.value())
}

/// Convert a formula, resolving colours against the destination palette.
/// Returns the native group and whether the equation converter approximated it.
pub fn encode(
    latex: &str,
    display: bool,
    limits: &Limits,
    color: &mut dyn FnMut(RGBColor) -> Option<u16>,
) -> Option<(Vec<u8>, bool)> {
    let math = latex_to_omml(latex, OmmlHost::WordprocessingMl, limits).ok()?;
    let doc = roxmltree::Document::parse(math.xml()).ok()?;
    // An Office Math tree may exceed the shallower RTF limits, or
    // contain a property unknown to the RTF codec. Validate this one
    // group before committing any bytes to the shared output.
    let prefix = br"{\rtf1";
    let mut bytes = prefix.to_vec();
    bytes.extend_from_slice(br"{\mmath");
    if display {
        bytes.extend_from_slice(br"{\*\moMathPara ");
    }
    bytes.extend_from_slice(br"{\*\moMath ");
    for node in doc.root_element().children().filter(Node::is_element) {
        element(node, &mut bytes, color, 0)?;
    }
    if display {
        bytes.push(b'}');
    }
    bytes.extend_from_slice(b"}}}");
    let check = litchi_rtf::Package::from_bytes(&bytes).ok()?;
    check.equation(0)?;
    bytes.pop();
    bytes.drain(..prefix.len());
    Some((bytes, !math.losses().is_empty()))
}

fn element(
    node: Node<'_, '_>,
    out: &mut Vec<u8>,
    color: &mut dyn FnMut(RGBColor) -> Option<u16>,
    depth: usize,
) -> Option<()> {
    if depth >= 60 {
        return None;
    }
    let name = node.tag_name().name();
    if name == "r" {
        return run(node, out, color);
    }
    // OMML names correspond directly to RTF control words with an m prefix.
    write!(out, "{{\\m{name}").ok()?;
    if let Some(value) = val(node) {
        out.push(b' ');
        litchi_rtf::math::write_text(out, value)?;
    } else {
        for child in node.children().filter(Node::is_element) {
            element(child, out, color, depth + 1)?;
        }
    }
    out.push(b'}');
    Some(())
}

fn run(
    node: Node<'_, '_>,
    out: &mut Vec<u8>,
    color: &mut dyn FnMut(RGBColor) -> Option<u16>,
) -> Option<()> {
    // Word inherits omitted selectors from the preceding math run.
    static SCRIPT: [&str; 6] = [
        "roman",
        "script",
        "fraktur",
        "double-struck",
        "sans-serif",
        "monospace",
    ];
    static STYLE: [&str; 4] = ["p", "b", "i", "bi"];
    let mut script = 0;
    let mut style = 2;
    let mut normal = false;
    out.push(b'{');
    for item in node.children().filter(Node::is_element) {
        if item.has_tag_name("t") {
            write!(out, "{{\\mr\\mscr{script}\\msty{style}").ok()?;
            if normal {
                out.extend_from_slice(br"\mnor");
            }
            out.push(b' ');
            litchi_rtf::math::write_text(out, item.text().unwrap_or_default())?;
            out.push(b'}');
        } else {
            for prop in item.children().filter(Node::is_element) {
                match prop.tag_name().name() {
                    "nor" => normal = true,
                    "scr" => script = SCRIPT.iter().position(|&s| Some(s) == val(prop))?,
                    "sty" => style = STYLE.iter().position(|&s| Some(s) == val(prop))?,
                    "color" => {
                        let slot = color(RGBColor::from_hex(val(prop)?).ok()?)?;
                        write!(out, "\\cf{slot}").ok()?;
                    },
                    "sz" => write!(out, "\\fs{}", val(prop)?.parse::<u16>().ok()?).ok()?,
                    _ => return None,
                }
            }
        }
    }
    out.push(b'}');
    Some(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn too_many_runs_for_rtf_fall_back_before_publication() {
        let latex = "a+".repeat(802) + "x";
        assert!(encode(&latex, false, &Limits::DEFAULT, &mut |_| None).is_none());
        assert!(encode("x", false, &Limits::DEFAULT, &mut |_| None).is_some());
    }
}
