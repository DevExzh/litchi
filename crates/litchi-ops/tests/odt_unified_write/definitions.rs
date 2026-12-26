use super::{File, open_bytes, prop, regressions::document};

const LEVEL: &str = "/numbering/abstractNum[1]/level[1]";
const AUTO: &str = "/numbering/abstractNum[2]/level[1]";

fn lists() -> File {
    let source = document(
        r#"<style:style style:name="Label" style:family="text"><style:text-properties fo:font-style="italic"/></style:style><text:list-style style:name="Common"><text:list-level-style-number text:level="1" text:style-name="Label" style:num-format="1" style:num-suffix="."><style:list-level-properties text:space-before="12pt" text:min-label-width="18pt"/></text:list-level-style-number></text:list-style>"#,
        r#"<text:list text:style-name="Auto"><text:list-item><text:p>one</text:p></text:list-item></text:list>"#,
    );
    let flat = String::from_utf8(source.to_bytes().unwrap()).unwrap();
    open_bytes(flat.replace("<office:automatic-styles/>", r#"<office:automatic-styles>
        <text:list-style style:name="Auto">
          <text:list-level-style-bullet text:level="1" text:bullet-char="•">
            <style:list-level-properties text:list-level-position-and-space-mode="label-alignment">
              <style:list-level-label-alignment fo:text-indent="-9pt" fo:margin-left="24pt" text:label-followed-by="space"/>
            </style:list-level-properties>
            <!--retain--><style:text-properties fo:font-weight="bold" fo:letter-spacing="1pt"/>
          </text:list-level-style-bullet>
          <text:list-level-style-image text:level="2" xlink:href="Pictures/dot.png"/>
        </text:list-style></office:automatic-styles>"#).into_bytes()).unwrap()
}

#[test]
fn common_and_automatic_levels() {
    let file = lists();
    assert_eq!(file.query("level").unwrap().count(), 3);
    assert_eq!(prop(&file, LEVEL, "format").as_deref(), Some("decimal"));
    assert_eq!(prop(&file, LEVEL, "italic").as_deref(), Some("true"));
    for (key, expected) in [
        ("lvlText", "•"),
        ("indent", "480"),
        ("hanging", "180"),
        ("suff", "space"),
    ] {
        assert_eq!(prop(&file, AUTO, key).as_deref(), Some(expected));
    }
    let image = "/numbering/abstractNum[2]/level[2]";
    assert_eq!(prop(&file, image, "format").as_deref(), Some("picture"));
    assert_eq!(prop(&file, image, "lvlText"), None);
}
