//! OpenFormula text, with the reasons that a conversion reports.

use litchi_sheet::formula::{ErrorValue, Expr, open};

use crate::Reason;

pub(super) use open::{sheet_name, valid_name};

pub(super) fn formula(expr: &Expr) -> Result<String, Reason> {
    let output =
        open::formula(expr, litchi_ods::codec::formula::is_valid_function).map_err(reason)?;
    // Printable ASCII, the usual case, needs no look at each character.
    let printable = output
        .bytes()
        .fold(true, |all, byte| all & (b' '..=b'~').contains(&byte));
    if !printable && !output.chars().all(crate::shared::odf::xml::is_xml_char) {
        return Err(Reason::FormulaNotTranslatable);
    }
    Ok(output)
}

pub(super) fn error_literal(value: ErrorValue) -> Result<&'static str, Reason> {
    open::error_literal(value).map_err(reason)
}

fn reason(error: open::Untranslatable) -> Reason {
    match error {
        open::Untranslatable::Reference => Reason::ReferenceNotTranslatable,
        open::Untranslatable::Function => Reason::FunctionNotAvailable,
        _ => Reason::FormulaNotTranslatable,
    }
}

#[cfg(test)]
mod tests {
    use litchi_sheet::formula::{BinaryOp, Expr, Function, text};

    use super::{formula, valid_name};
    use crate::Reason;

    #[test]
    fn statistical_aliases_preserve_computed_arguments() {
        for (source, expected) in [
            ("BETA.INV(A1+1,A1+2,A1+3,A1+4,A1+5)", "BETAINV"),
            ("BINOM.DIST(A1+1,A1+2,A1+3,A1>0)", "BINOMDIST"),
            ("BINOM.INV(A1+1,A1+2,A1+3)", "CRITBINOM"),
            ("CHISQ.DIST(A1+1,A1+2,A1>0)", "CHISQDIST"),
            ("CHISQ.DIST.RT(A1+1,A1+2)", "LEGACY.CHIDIST"),
            ("CHISQ.INV(A1+1,A1+2)", "CHISQINV"),
            ("CHISQ.INV.RT(A1+1,A1+2)", "LEGACY.CHIINV"),
            (
                "CHISQ.TEST(OFFSET(A1,0,0,6,1),OFFSET(A1,0,0,6,1))",
                "LEGACY.CHITEST",
            ),
            ("CONFIDENCE.NORM(A1+1,A1+2,A1+3)", "CONFIDENCE"),
            (
                "COVARIANCE.P(OFFSET(A1,0,0,6,1),OFFSET(A1,0,0,6,1))",
                "COVAR",
            ),
            ("ERFC.PRECISE(A1+1)", "ERFC"),
            ("EXPON.DIST(A1+1,A1+2,A1>0)", "EXPONDIST"),
            ("F.DIST(A1+1,A1+2,A1+3,A1>0)", "FDIST"),
            ("F.INV(A1+1,A1+2,A1+3)", "FINV"),
            ("F.DIST.RT(A1+1,A1+2,A1+3)", "LEGACY.FDIST"),
            ("F.INV.RT(A1+1,A1+2,A1+3)", "LEGACY.FINV"),
            (
                "FORECAST.LINEAR(A1+1,OFFSET(A1,0,0,6,1),OFFSET(A1,0,0,6,1))",
                "FORECAST",
            ),
            ("GAMMA.DIST(A1+1,A1+2,A1+3,A1>0)", "GAMMADIST"),
            ("GAMMA.INV(A1+1,A1+2,A1+3)", "GAMMAINV"),
            ("GAMMALN.PRECISE(A1+1)", "GAMMALN"),
            ("HYPGEOM.DIST(A1+1,A1+2,A1+3,A1+4,A1>0)", "HYPGEOMDIST"),
            ("LOGNORM.DIST(A1+1,A1+2,A1+3,A1>0)", "LOGNORMDIST"),
            ("LOGNORM.INV(A1+1,A1+2,A1+3)", "LOGINV"),
            ("MODE.SNGL(OFFSET(A1,0,0,6,1))", "MODE"),
            ("NORM.DIST(A1+1,A1+2,A1+3,A1>0)", "NORMDIST"),
            ("NORM.INV(A1+1,A1+2,A1+3)", "NORMINV"),
            ("NORM.S.INV(A1+1)", "LEGACY.NORMSINV"),
            ("PERCENTILE.INC(OFFSET(A1,0,0,6,1),A1+2)", "PERCENTILE"),
            (
                "PERCENTRANK.INC(OFFSET(A1,0,0,6,1),A1+2,A1+3)",
                "PERCENTRANK",
            ),
            ("POISSON.DIST(A1+1,A1+2,A1>0)", "POISSON"),
            ("QUARTILE.INC(OFFSET(A1,0,0,6,1),A1+2)", "QUARTILE"),
            ("RANK.EQ(A1+1,OFFSET(A1,0,0,6,1),A1+3)", "RANK"),
            ("STDEV.P(OFFSET(A1,0,0,6,1))", "STDEVP"),
            ("STDEV.S(OFFSET(A1,0,0,6,1))", "STDEV"),
            ("T.INV.2T(A1+1,A1+2)", "TINV"),
            ("VAR.P(OFFSET(A1,0,0,6,1))", "VARP"),
            ("VAR.S(OFFSET(A1,0,0,6,1))", "VAR"),
            ("WEIBULL.DIST(A1+1,A1+2,A1+3,A1>0)", "WEIBULL"),
            ("Z.TEST(OFFSET(A1,0,0,6,1),A1+2)", "ZTEST"),
        ] {
            let expr = text::parse(source).unwrap();
            let args = source
                .split_once('(')
                .unwrap()
                .1
                .replace("A1", "[.A1]")
                .replace(',', ";");
            assert_eq!(
                formula(&expr),
                Ok(format!("of:={expected}({args}")),
                "{source}"
            );
        }
    }

    #[test]
    fn nested_beta_distributions_fall_back_to_a_compact_formula() {
        let mut call = "0.5".to_owned();
        for depth in 1..=17 {
            call = format!("BETA.DIST({call},2,3,A1>0)");
            let stored = formula(&text::parse(&call).unwrap()).unwrap();
            assert!(
                stored.len() <= 8000,
                "depth {depth}, {} bytes",
                stored.len()
            );
            if depth >= 8 {
                assert_eq!(stored.matches("COM.MICROSOFT.BETA.DIST(").count(), depth);
                assert_eq!(stored.matches("[.A1]>0").count(), depth);
            }
        }
    }

    #[test]
    fn openformula_expressions() {
        let cases = [
            ("0", "0"),
            ("1.25", "1.25"),
            ("-42", "-42"),
            ("+1", "+1"),
            ("TRUE", "TRUE()"),
            ("FALSE", "FALSE()"),
            ("\"a\"\"b\"", "\"a\"\"b\""),
            ("#DIV/0!", "#DIV/0!"),
            ("#N/A", "#N/A"),
            ("#NUM!", "#NUM!"),
            ("#NAME?", "#NAME?"),
            ("#VALUE!", "#VALUE!"),
            ("#NULL!", "#NULL!"),
            ("A1", "[.A1]"),
            ("$A$1", "[.$A$1]"),
            ("A$2", "[.A$2]"),
            ("$B3", "[.$B3]"),
            ("Z1:AA2", "[.Z1:.AA2]"),
            ("$A:$C", "[.$A:.$C]"),
            ("2:$4", "[.2:.$4]"),
            ("Data!B2", "[$Data.B2]"),
            ("Data!$A1:B$2", "[$Data.$A1:.B$2]"),
            ("'Q.1'!A1", "[$'Q.1'.A1]"),
            ("'Bob''s sheet'!B2", "[$'Bob''s sheet'.B2]"),
            ("Jan:Mar!B2", "[$Jan.B2:$Mar.B2]"),
            ("Jan:Mar!A1:B2", "[$Jan.A1:$Mar.B2]"),
            ("Jan:Mar!A:C", "[$Jan.A:$Mar.C]"),
            ("XFD1048576", "[.XFD1048576]"),
            ("1+2*3", "1+2*3"),
            ("(1+2)*3", "(1+2)*3"),
            ("2^(3^2)", "2^(3^2)"),
            ("2^3^2", "2^3^2"),
            ("1-(2-3)", "1-(2-3)"),
            ("-(A1+1)", "-([.A1]+1)"),
            ("(A1+2)%", "([.A1]+2)%"),
            ("1/2", "1/2"),
            ("B1&\"!\"", "[.B1]&\"!\""),
            ("A1<=B2", "[.A1]<=[.B2]"),
            ("A1>=2", "[.A1]>=2"),
            ("A1<>0", "[.A1]<>0"),
            ("A1=0", "[.A1]=0"),
            ("A1<0", "[.A1]<0"),
            ("A1>0", "[.A1]>0"),
            ("A1 B2", "[.A1]![.B2]"),
            ("(A1,B2)", "([.A1]~[.B2])"),
            ("{1,2;3,4}", "{1;2|3;4}"),
            ("{\"hi\",TRUE;#N/A,2}", "{\"hi\";TRUE()|#N/A;2}"),
            ("SUM(A1:B2,3)", "SUM([.A1:.B2];3)"),
            ("ROUND(1.234,2)", "ROUND(1.234;2)"),
            ("IF(A1,,B1)", "IF([.A1];;[.B1])"),
            ("NOW()", "NOW()"),
            ("Named_Total", "Named_Total"),
            ("_xlfn.NORM.DIST(0,0,1,TRUE)", "NORMDIST(0;0;1;TRUE())"),
            (
                "_xlfn.PERCENTILE.INC(A1:A2,0.5)",
                "PERCENTILE([.A1:.A2];0.5)",
            ),
            ("_xlfn.RANK.EQ(3,A1:A2)", "RANK(3;[.A1:.A2])"),
            ("_xlfn.MODE.SNGL(A1:A3)", "MODE([.A1:.A3])"),
            ("Tax.Rate*2", "Tax.Rate*2"),
            ("_Total", "_Total"),
            ("MAX(A1,MIN(B1,4))", "MAX([.A1];MIN([.B1];4))"),
            ("CEILING(3,2)", "COM.MICROSOFT.CEILING(3;2)"),
            ("FLOOR(3,2)", "COM.MICROSOFT.FLOOR(3;2)"),
            (
                "_xlfn.CEILING.MATH(-3,2)",
                "COM.MICROSOFT.CEILING.PRECISE(-3;2)",
            ),
            ("_xlfn.FLOOR.PRECISE(1)", "COM.MICROSOFT.FLOOR.PRECISE(1)"),
            ("BETA.DIST(A1,2,3,TRUE)", "BETADIST([.A1];2;3;0;1;TRUE())"),
            (
                "_xlfn.BETA.DIST(0.5,1,2,FALSE,,3)",
                "BETADIST(0.5;1;2;0;3;FALSE())",
            ),
            (
                "BETA.DIST(2,1,2,A1>0,1,3)+1",
                "IF([.A1]>0;BETADIST(2;1;2;1;3;TRUE());BETADIST(2;1;2;1;3;FALSE()))+1",
            ),
            (
                "BETA.DIST(0.5,2,3,IF(A1>0,TRUE,FALSE))",
                "IF(IF([.A1]>0;TRUE();FALSE());BETADIST(0.5;2;3;0;1;TRUE());BETADIST(0.5;2;3;0;1;FALSE()))",
            ),
            ("BETADIST(2,1,2,1,3)", "BETADIST(2;1;2;1;3)"),
            ("FLOOR.MATH(-3,2,0)", "COM.MICROSOFT.FLOOR.PRECISE(-3;2)"),
            ("_xlfn.IFNA(A1,2)", "IFNA([.A1];2)"),
            ("_xlfn.FORMULATEXT(A1)", "FORMULA([.A1])"),
            ("NORMSDIST(0)", "LEGACY.NORMSDIST(0)"),
            ("CHITEST(A1,B2)", "LEGACY.CHITEST([.A1];[.B2])"),
            (
                "_xlfn.XLOOKUP(1,A:A,B:B)",
                "COM.MICROSOFT.XLOOKUP(1;[.A:.A];[.B:.B])",
            ),
        ];
        for (source, expected) in cases {
            let parsed = text::parse(source).unwrap_or_else(|e| panic!("{source}: {e:?}"));
            assert_eq!(formula(&parsed), Ok(format!("of:={expected}")), "{source}");
        }
        // BIFF readers can supply names without the text parser's normalization.
        for (name, expected) in [
            ("sUm", "SUM"),
            ("_XlFn._xLwS.nOrM.s.DiSt", "COM.MICROSOFT.NORM.S.DIST"),
            ("_XLFN.f.InV", "FINV"),
            ("_XLFN.logNoRm.InV", "LOGINV"),
            ("_xlfn.FORECAST.LINEAR", "FORECAST"),
        ] {
            let call = Expr::Call(Function::Named(name.into()), Vec::new());
            assert_eq!(formula(&call), Ok(format!("of:={expected}()")));
        }
        for name in ["_Total", "Tax.Rate", "RCC", "Réserve2"] {
            assert!(valid_name(name), "{name}");
        }
        for name in [
            "", ".rate", "2rate", r"\rate", "R1C1", "C", "R", "A1", "TRUE", "tax rate",
        ] {
            assert!(!valid_name(name), "{name}");
        }
        let binary = |op, l, r| Expr::Binary(op, Box::new(l), Box::new(r));
        let add = binary(BinaryOp::Add, Expr::Number(1.), Expr::Number(2.));
        assert_eq!(
            formula(&binary(BinaryOp::Mul, add, Expr::Number(3.))).unwrap(),
            "of:=(1+2)*3"
        );
        assert_eq!(
            formula(&Expr::Structured("T[col]".into())),
            Err(Reason::ReferenceNotTranslatable)
        );
        assert_eq!(
            formula(&text::parse("_xlfn.UNKNOWN(1)").unwrap()),
            Err(Reason::FunctionNotAvailable)
        );
    }
}
