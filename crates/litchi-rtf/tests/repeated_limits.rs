//! Repeated valid RTF elements exhaust resources rather than corrupting syntax.
use litchi_rtf::{Error, Package};

fn limit(body: String, maximum: usize) {
    let input = format!(r"{{\rtf1\ansi {body}}}");
    let err = Package::from_bytes(input.as_bytes())
        .err()
        .expect("over limit");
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
    let err = Package::from_bytes(input.as_bytes())
        .err()
        .expect("over limit");
    assert!(
        matches!(err,Error::LimitExceeded{observed,limit,..} if observed==limit+2 && limit==16*1024*1024),
        "{err}"
    );
}
