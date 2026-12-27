use super::*;

#[test]
fn caller_math_gets_only_missing_sizes_by_namespace() -> Result<()> {
    let math = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    let dml = "http://schemas.openxmlformats.org/drawingml/2006/main";
    let mixed = format!(
        r#"<q:oMath xmlns:q="{math}" xmlns:d="{dml}"><q:r><d:rPr sz="1200"/><q:t>y</q:t></q:r><q:r><q:rPr><q:nor/></q:rPr><q:t>x</q:t></q:r><q:r><d:rPr i="0"/><q:t>z</q:t></q:r></q:oMath>"#
    );
    let bare = format!(r#"<oMath xmlns="{math}"><r><!--a:rPr--><t>a:rPr</t></r></oMath>"#);
    for (source, count) in [(&mixed, 2), (&bare, 1)] {
        let mut edit = Package::from_bytes(HANDOUT)?.edit()?;
        edit.add_equation(0usize, EquationSource::Omml(source), (0, 0), Some(44.0))?;
        let pkg = edit.commit()?.into_package();
        let xml = blob(&pkg, "/ppt/slides/slide1.xml");
        let found = equations(&xml)?;
        let omml = found[0].omml();
        assert_eq!(omml.matches(r#"sz="4400""#).count(), count, "{omml}");
        if count == 2 {
            assert!(omml.contains(r#"<d:rPr sz="1200"/>"#));
            assert!(omml.contains(r#"i="0""#));
            assert!(omml.contains("<q:nor/>"));
            assert_eq!(omml.matches(":rPr ").count(), 3);
        }
        let mut edit = pkg.edit()?;
        let red = r#"<m:oMath><m:r><a:rPr sz="4400" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><m:t>x</m:t></m:r></m:oMath>"#;
        edit.set_equation(0usize, 0, EquationSource::Omml(red))?;
        edit.set_equation(
            0usize,
            0,
            EquationSource::Omml("<m:oMath><m:r><m:t>y</m:t></m:r></m:oMath>"),
        )?;
        let xml = blob(&edit.commit()?.into_package(), "/ppt/slides/slide1.xml");
        let found = equations(&xml)?;
        let output = found[0].omml();
        assert!(output.contains(r#"<a:rPr sz="4400"/>"#), "{output}");
        assert!(!output.contains("solidFill"));
    }
    Ok(())
}
