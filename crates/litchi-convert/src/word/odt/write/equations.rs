//! Presentation MathML for the structured equations exposed by litchi-equation.
//! A TeX annotation keeps the original notation alongside the presentation.

use super::*;
use litchi_docx::bibliography::{XmlNode as Element, parse_xml_tree};

pub(super) fn equation(latex: &str, loc: Location, rec: &mut Recorder<'_>) -> Result<String> {
    let limits = &rec.options().equation_limits;
    let omml = litchi_equation::latex_to_omml(latex, litchi_equation::OmmlHost::Bare, limits);
    let presentation = if let Ok(omml) = omml {
        if !omml.losses().is_empty() {
            rec.degraded(Category::Equations, loc, Reason::Approximated)?;
        }
        parse_xml_tree(omml.xml().as_bytes())
            .ok()
            .and_then(|root| math(&root))
    } else {
        None
    };
    let presentation = match presentation {
        Some(xml) => xml,
        None => {
            rec.degraded(Category::Equations, loc, Reason::FlattenedToText)?;
            element("math:mtext", "", &escaped(latex))
        },
    };
    let annotation = element(
        "math:annotation",
        " encoding=\"application/x-tex\"",
        &escaped(latex),
    );
    Ok(format!(
        r#"<math:math xmlns:math="http://www.w3.org/1998/Math/MathML"><math:semantics>{presentation}{annotation}</math:semantics></math:math>"#
    ))
}

fn val(node: &Element) -> Option<&str> {
    node.attributes
        .iter()
        .find(|a| a.local_name == "val")
        .map(|a| a.value.as_str())
}

fn child<'a>(e: &'a Element, name: &str) -> Option<&'a Element> {
    e.children.iter().find(|n| n.local_name.as_str() == name)
}

fn children(e: &Element) -> Option<String> {
    e.children.iter().map(math).collect()
}

fn arg(e: &Element, name: &str) -> Option<String> {
    math(child(e, name)?)
}

fn math(e: &Element) -> Option<String> {
    let tag = e.local_name.as_str();
    let row = |xml: &str| element("math:mrow", "", xml);
    Some(match tag {
        "oMath" | "num" | "den" | "e" | "sub" | "sup" | "deg" | "lim" | "fName" => {
            row(&children(e)?)
        },
        "r" => {
            let t = child(e, "t")?.text.as_str();
            let (mut tag, mut a) = ("math:mi", String::new());
            if t.chars().all(|c| c.is_ascii_digit() || c == '.') {
                tag = "math:mn";
            } else if let Some(properties) = child(e, "rPr") {
                for property in &properties.children {
                    match property.local_name.as_str() {
                        "nor" => tag = "math:mtext",
                        "sty" => {
                            let variant = match val(property)? {
                                "p" => "normal",
                                "b" => "bold",
                                "i" => "italic",
                                "bi" => "bold-italic",
                                _ => return None,
                            };
                            attr(&mut a, "mathvariant", variant);
                        },
                        _ => return None,
                    }
                }
            } else if t
                .chars()
                .all(|c| !c.is_alphanumeric() && !c.is_whitespace())
            {
                tag = "math:mo";
            }
            if t.chars().any(char::is_whitespace) {
                tag = "math:mtext";
            }
            let mut content = String::new();
            literal(&mut content, t);
            element(tag, &a, &content)
        },
        "f" => {
            let mut a = String::new();
            if let Some(pr) = child(e, "fPr") {
                match val(child(pr, "type")?)? {
                    "bar" => {},
                    "noBar" => attr(&mut a, "linethickness", "0"),
                    "skw" => attr(&mut a, "bevelled", "true"),
                    _ => return None,
                }
            }
            element("math:mfrac", &a, &(arg(e, "num")? + &arg(e, "den")?))
        },
        "m" => {
            let mut rows = String::new();
            for matrix_row in e.children.iter().filter(|n| n.local_name == "mr") {
                let mut cells = String::new();
                for cell in &matrix_row.children {
                    cells.push_str(&element("math:mtd", "", &math(cell)?));
                }
                rows.push_str(&element("math:mtr", "", &cells));
            }
            element("math:mtable", "", &rows)
        },
        "acc" => {
            let mark = child(e, "accPr")
                .and_then(|p| child(p, "chr"))
                .and_then(val)
                .unwrap_or("\u{302}");
            element(
                "math:mover",
                r#" accent="true""#,
                &(arg(e, "e")? + &element("math:mo", "", &escaped(mark))),
            )
        },
        "rad" => {
            let base = arg(e, "e")?;
            if child(e, "deg").is_none_or(|d| d.children.is_empty()) {
                element("math:msqrt", "", &base)
            } else {
                element("math:mroot", "", &(base + &arg(e, "deg")?))
            }
        },
        "sSub" => element("math:msub", "", &(arg(e, "e")? + &arg(e, "sub")?)),
        "sSup" => element("math:msup", "", &(arg(e, "e")? + &arg(e, "sup")?)),
        "sSubSup" => element(
            "math:msubsup",
            "",
            &(arg(e, "e")? + &arg(e, "sub")? + &arg(e, "sup")?),
        ),
        "limLow" | "limUpp" => element(
            if tag == "limLow" {
                "math:munder"
            } else {
                "math:mover"
            },
            "",
            &(arg(e, "e")? + &arg(e, "lim")?),
        ),
        "func" => row(&(arg(e, "fName")? + "<math:mo>&#x2061;</math:mo>" + &arg(e, "e")?)),
        "nary" => {
            let pr = child(e, "naryPr")?;
            let op = child(pr, "chr").and_then(|c| val(c)).unwrap_or("∫");
            let operator = element("math:mo", " largeop=\"true\"", &escaped(op));
            let sub = child(e, "sub").filter(|v| !v.children.is_empty());
            let sup = child(e, "sup").filter(|v| !v.children.is_empty());
            let under = child(pr, "limLoc").is_some_and(|v| val(v) == Some("undOvr"));
            let limits = match (sub, sup) {
                (Some(a), Some(b)) => element(
                    if under {
                        "math:munderover"
                    } else {
                        "math:msubsup"
                    },
                    "",
                    &(operator + &math(a)? + &math(b)?),
                ),
                (Some(a), None) => element(
                    if under { "math:munder" } else { "math:msub" },
                    "",
                    &(operator + &math(a)?),
                ),
                (None, Some(b)) => element(
                    if under { "math:mover" } else { "math:msup" },
                    "",
                    &(operator + &math(b)?),
                ),
                (None, None) => operator,
            };
            row(&(limits + &arg(e, "e")?))
        },
        "d" => {
            let pr = child(e, "dPr");
            let delimiter = |name, default| {
                pr.and_then(|p| child(p, name))
                    .and_then(|c| val(c))
                    .unwrap_or(default)
            };
            let mut xml = element(
                "math:mo",
                " fence=\"true\"",
                &escaped(delimiter("begChr", "(")),
            );
            for (i, entry) in e
                .children
                .iter()
                .filter(|n| n.local_name.as_str() == "e")
                .enumerate()
            {
                if i > 0 {
                    xml.push_str(&element(
                        "math:mo",
                        " separator=\"true\"",
                        &escaped(delimiter("sepChr", "|")),
                    ));
                }
                xml.push_str(&math(entry)?);
            }
            xml.push_str(&element(
                "math:mo",
                " fence=\"true\"",
                &escaped(delimiter("endChr", ")")),
            ));
            row(&xml)
        },
        _ => return None,
    })
}
