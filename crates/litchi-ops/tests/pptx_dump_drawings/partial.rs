//! One value that a replay cannot set does not take others with it.
use super::*;

fn warnings(file: &File) -> Vec<String> {
    let dump = file.dump().unwrap();
    let messages = dump.warnings().iter().map(|w| w.message().to_owned());
    messages.collect()
}

fn named(file: &File, what: &str) -> bool {
    warnings(file).iter().any(|warning| warning.contains(what))
}

/// A box with these paragraphs.
fn paragraphs(markup: &str) -> File {
    edit_xml(&shape(deck("Blank"), "First", "1in"), |xml| {
        xml.replace("<a:p><a:r><a:t>First</a:t></a:r></a:p>", markup)
    })
}

#[test]
fn a_connector_with_other_bends_is_named() {
    let file = add(deck("Blank"), "connector", &[("shape", "bentConnector3")]);
    let guide = |value: &str| {
        let guide = format!(r#"<a:avLst><a:gd name="adj1" fmla="val {value}"/></a:avLst>"#);
        edit_xml(&file, |xml| xml.replace("<a:avLst/>", &guide))
    };
    let single = edit_xml(&file, |xml| xml.replace("bentConnector3", "bentConnector2"));
    for (file, expected) in [
        (&file, false),
        (&guide("50000"), false),
        (&guide("17394"), true),
        (&single, true),
    ] {
        assert_eq!(named(file, "(path of the line)"), expected);
        assert!(replay(file).get("/slide[1]/connector[1]").is_ok());
    }
}

#[test]
fn a_theme_color_does_not_take_the_other_run_formatting_along() {
    for color in [
        r#"<a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr>"#,
        r#"<a:sysClr val="windowText" lastClr="000000"/>"#,
    ] {
        let file = paragraphs(&format!(
            r#"<a:p><a:r><a:t>Plain </a:t></a:r><a:r><a:rPr sz="3600" b="1" i="1" u="sng"><a:solidFill>{color}</a:solidFill><a:latin typeface="Georgia"/></a:rPr><a:t>bold</a:t></a:r></a:p>"#
        ));
        assert!(named(&file, "(theme or system text color)"), "{color}");
        assert!(!named(&file, "run formatting"));
        let output = replay(&file);
        let run = "/slide[1]/shape[1]/paragraph[1]/run[2]";
        for key in ["size", "bold", "italic", "underline", "font.latin"] {
            assert!(prop(&file, run, key).is_some());
            assert_eq!(prop(&output, run, key), prop(&file, run, key), "{key}");
        }
    }
}

#[test]
fn each_paragraph_keeps_its_own_formatting() {
    let bullet =
        r#"<a:pPr marL="342900" indent="-342900"><a:buAutoNum type="arabicPeriod"/></a:pPr>"#;
    let text = |props: &str, text: &str| format!("<a:p>{props}<a:r><a:t>{text}</a:t></a:r></a:p>");
    let center = r#"<a:pPr algn="ctr"/>"#;
    let level = r#"<a:pPr lvl="2" algn="r"/>"#;
    for markup in [
        text(bullet, "one") + &text(bullet, "two") + "<a:p/>",
        text(center, "one") + &text("", "two"),
        text("", "one") + &text(center, "two") + &text(level, "three"),
        text(level, "one"),
        text(center, "one") + "<a:p/>" + &text(bullet, "two"),
        format!(
            r#"<a:p>{center}<a:r><a:rPr b="1"/><a:t>one</a:t></a:r><a:r><a:t> more</a:t></a:r></a:p>"#
        ) + &text(bullet, "two"),
    ] {
        let file = paragraphs(&markup);
        assert_eq!(warnings(&file), Vec::<String>::new(), "{markup}");
        let output = replay(&file);
        for number in 1..=3 {
            let path = format!("/slide[1]/shape[1]/paragraph[{number}]");
            if file.get(path.as_str()).is_err() {
                continue;
            }
            for key in ["align", "list", "indent", "marginLeft", "level"] {
                let expected = prop(&file, &path, key);
                assert_eq!(
                    prop(&output, &path, key),
                    expected,
                    "{markup} {number} {key}"
                );
            }
        }
    }
}

/// These have no form for a single paragraph.
#[test]
fn space_around_the_first_paragraph_stays_and_is_named() {
    let file = paragraphs(
        r#"<a:p><a:pPr><a:spcBef><a:spcPts val="1200"/></a:spcBef></a:pPr><a:r><a:t>one</a:t></a:r></a:p><a:p><a:r><a:t>two</a:t></a:r></a:p>"#,
    );
    assert!(named(&file, "individual paragraph formatting"));
    let path = "/slide[1]/shape[1]/paragraph[1]";
    let space = prop(&replay(&file), path, "spaceBefore");
    assert_eq!(space.as_deref(), Some("12pt"));
}

#[test]
fn levels_of_a_placeholder_survive() {
    let file = deck("Title and Content")
        .set(
            "/slide[1]/shape[2]",
            props! {Key::wire("text") => "one\ntwo"},
        )
        .unwrap();
    let file = file
        .set(
            "/slide[1]/shape[2]/paragraph[2]",
            props! {Key::wire("level") => 1},
        )
        .unwrap();
    let path = "/slide[1]/shape[2]/paragraph[2]";
    assert_eq!(prop(&replay(&file), path, "level").as_deref(), Some("1"));
}
