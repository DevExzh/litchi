//! Repeated valid RTF elements exhaust resources rather than corrupting syntax.
use litchi_rtf::{Error, Package};

fn limit(body: String, maximum: usize) {
    let input = format!(r"{{\rtf1\ansi {body}}}");
    let err = Package::from_bytes(input.as_bytes()).expect_err("over limit");
    assert!(
        matches!(err,Error::LimitExceeded{observed,limit,..} if observed==limit+1 && limit==maximum),
        "{err}"
    );
}

#[test]
fn repeated_constructs_identify_the_exhausted_limit() {
    let n = 65_537;
    limit(r"\sectd X\sect ".repeat(4097) + "Z", 4096);
    limit(r"X\chatn{\*\annotation Crop}".repeat(n), n - 1);
    limit(
        String::from(r"{\*\revtbl {Lee;}}") + &r"X{\revised\revauth0 B}".repeat(n),
        n - 1,
    );
    limit(
        (0..n)
            .map(|i| format!(r"{{\*\bkmkstart B{i}}}X{{\*\bkmkend B{i}}}"))
            .collect(),
        n - 1,
    );
    limit(
        String::from(r"{\shp{\*\shpinst") + &r"{\sp{\sn fillColor}{\sv 255}}".repeat(n) + "}}",
        n - 1,
    );
    limit(r"X{\footnote Note}".repeat(n), n - 1);
}

#[test]
fn note_text_accumulates_across_story_boundaries() {
    let chunk = "N".repeat(16_383);
    let body = format!(r"X{{\footnote {chunk}}}").repeat(1024);
    let input = format!(r"{{\rtf1\ansi {body}X{{\footnote Z}}}}");
    let err = Package::from_bytes(input.as_bytes()).expect_err("over limit");
    assert!(
        matches!(err,Error::LimitExceeded{observed,limit,..} if observed==limit+2 && limit==16*1024*1024),
        "{err}"
    );
}

#[test]
fn valid_repeated_destinations_open_at_the_ceiling_and_fail_one_above() {
    use std::fmt::Write;
    // Run one destination at a time to bound the test's own retained input.
    for (name, maximum) in [
        ("variables", 65536),
        ("properties", 65536),
        ("xe", 65536),
        ("tc", 65536),
        ("children", 65536),
        ("groups", 16384),
        ("logical tables", 4096),
        ("cell definitions", 4096),
        ("list tabs", 64),
        ("variable text", 16 << 20),
        ("property text", 16 << 20),
        ("navigation text", 16 << 20),
        ("math text", 16 << 20),
    ] {
        for n in [maximum, maximum + 1] {
            let mut input = String::from(r"{\rtf1\ansi ");
            match name {
                "variables" => {
                    for i in 0..n {
                        write!(input, r"{{\*\docvar{{K{i}}}{{Y}}}}").unwrap();
                    }
                },
                "properties" => {
                    input.push_str(r"{\*\userprops");
                    for i in 0..n {
                        write!(input, r"{{\propname K{i}}}\proptype30{{\staticval Y}}").unwrap();
                    }
                    input.push('}');
                },
                "xe" | "tc" => input.push_str(&format!(r"{{\{name} Apple}}").repeat(n)),
                "children" | "groups" => {
                    input.push_str(r"{\shpgrp{\*\shpinst");
                    let child = if name == "children" {
                        r"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 1}}}}"
                    } else {
                        r"{\shpgrp{\*\shpinst{\sp{\sn wzName}{\sv Sub}}}}"
                    };
                    input.push_str(&child.repeat(n));
                    input.push_str("}}");
                },
                "logical tables" => {
                    input.push_str(&r"\trowd\cellx300\intbl A\cell\row\pard B\par ".repeat(n))
                },
                "cell definitions" => {
                    input.push_str(r"\trowd");
                    for i in 1..=n {
                        write!(input, r"\cellx{}", i * 4).unwrap();
                    }
                    input.push_str(r"\intbl ");
                    input.push_str(&r"A\cell ".repeat(n));
                    input.push_str(r"\row ");
                },
                "list tabs" => {
                    input.push_str(r"{\*\listtable{\list\listtemplateid1{\listlevel\levelnfc0");
                    for i in 1..=n {
                        write!(input, r"\tx{}", 120 * i).unwrap();
                    }
                    input.push_str(r"{\leveltext\'01.;}{\levelnumbers;}}\listid1}}");
                },
                _ => {
                    let properties = name == "property text";
                    if properties {
                        input.push_str(r"{\*\userprops");
                    }
                    for i in 0..1024 {
                        let key = format!("K{i:04}");
                        let width = 16384 + usize::from(i == 0 && n > maximum);
                        let content = "Y".repeat(
                            width
                                - if properties || name == "variable text" {
                                    key.len()
                                } else {
                                    0
                                },
                        );
                        match name {
                            "variable text" => {
                                write!(input, r"{{\*\docvar{{{key}}}{{{content}}}}}").unwrap()
                            },
                            "property text" => write!(
                                input,
                                r"{{\propname {key}}}\proptype30{{\staticval {content}}}"
                            )
                            .unwrap(),
                            "navigation text" => write!(input, r"{{\xe {content}}}").unwrap(),
                            "math text" => write!(input, r"{{\mmath{{\mr {content}}}}}").unwrap(),
                            _ => unreachable!(),
                        }
                    }
                    if properties {
                        input.push('}');
                    }
                },
            }
            input.push_str("Body}");
            let parsed = Package::from_bytes(input.as_bytes());
            if n == maximum {
                parsed.unwrap_or_else(|err| panic!("{name} at {n}: {err}"));
            } else {
                let err = parsed.expect_err("one over the resource bound");
                assert!(
                    matches!(err,Error::LimitExceeded{limit,observed,..} if limit==maximum && observed==n),
                    "{name}: {err}"
                );
            }
        }
    }
}
