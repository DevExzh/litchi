//! Ownership and rendering of equation pictures in alternate content.

use super::*;

const SLIDE: &str = "/ppt/slides/slide2.xml";
const LOCKS: &str = r#"<a:spLocks noTextEdit="1" noMove="1" noResize="1"/>"#;

fn neighbor(locks: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="42" name="Label"/><p:cNvSpPr>{locks}</p:cNvSpPr><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="4200000" y="0"/><a:ext cx="1600000" cy="620000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>Keep me</a:t></a:r></a:p></p:txBody></p:sp>"#
    )
}

fn beside(xml: &str, label: &str, before: bool) -> String {
    let mut xml = xml.to_owned();
    for tag in if before {
        [r#"Requires="a14">"#, "<mc:Fallback>"]
    } else {
        ["</mc:Choice>", "</mc:Fallback>"]
    } {
        xml = xml.replace(
            tag,
            &if before {
                format!("{tag}{label}")
            } else {
                format!("{label}{tag}")
            },
        );
    }
    xml
}

#[test]
fn another_shapes_locks_cannot_authorize_replacing_a_background() -> Result<()> {
    let label = neighbor(LOCKS);
    let body = block(&format!("<a:p>{MATH}</a:p>"))
        .replace(LOCKS, "")
        .replace("<a:p/>", "<a:p><a:r><a:t>x</a:t></a:r></a:p>");
    for before in [true, false] {
        let pkg = with_slide(HANDOUT, SLIDE, &mixed_slide(&beside(&body, &label, before)));
        for remove in [false, true] {
            let mut edit = pkg.edit()?;
            if remove {
                edit.remove_equation(1usize, 0)?;
            } else {
                edit.set_equation(1usize, 0, EquationSource::Latex("yz"))?;
            }
            let after = edit.commit()?.into_package();
            let xml = slide2(&after);
            assert_eq!(xml.matches(&label).count(), 2);
            assert_eq!(image_targets(&after, SLIDE), image_targets(&pkg, SLIDE));
            assert!(fallback(&xml).contains(r#"r:embed="rId2""#));
            assert_eq!(fallback(&xml).contains(">yz<"), !remove);
            assert!(!fallback(&xml).contains(">x<"));
        }
    }
    Ok(())
}
