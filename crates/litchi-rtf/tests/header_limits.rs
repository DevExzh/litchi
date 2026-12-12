//! Exercise the wire parser around inclusive model validation bounds.
use litchi_rtf::{Error, Package};
use std::fmt::Write;

#[test]
fn name_limits_measure_decoded_bytes_without_terminators() {
    for extra in [0, 1] {
        let plain = "x".repeat(4096 + extra);
        let encoded = "A".repeat(extra) + &r"\'e9".repeat(2048);
        for body in [
            format!(r"{{\*\filetbl{{\file\fid1 {plain};}}}}"),
            format!(r"{{\fonttbl{{\f0\fnil {plain};}}}}"),
            format!(r"{{\fonttbl{{\f0\fnil {encoded};}}}}"),
            format!(
                r"{{\fonttbl{{\f0\fnil{{\*\fontemb\ftnil{{\*\fontfile\cpg1252 {encoded}}}}}Arial;}}}}"
            ),
        ] {
            boundary(&body, 4096, extra);
        }
    }
}

#[test]
fn aggregate_header_limits_include_the_exact_last_byte() {
    for extra in [0, 1] {
        for (kind, entries, width, limit) in [
            ("files", 4096 + extra, 1, 4096),
            ("files", 512, 2048, 1 << 20),
            ("fonts", 8192, 2048, 16 << 20),
            ("mail", 16, 16384, 1 << 18),
        ] {
            let mut body = String::from(match kind {
                "files" => r"{\*\filetbl",
                "fonts" => r"{\fonttbl",
                _ => r"{\*\mailmerge{\*\mmodso",
            });
            for i in 0..entries {
                let value = "x".repeat(width + if i == 0 && width > 1 { extra } else { 0 });
                match kind {
                    "files" => write!(body, r"{{\file\fid{} {value};}}", i + 1).unwrap(),
                    "fonts" => write!(body, r"{{\f{i}\fnil {value};}}").unwrap(),
                    _ => write!(body, r"{{\*\mmodsorecipdata {value}}}").unwrap(),
                }
            }
            if kind == "mail" {
                body.push('}');
            }
            body.push('}');
            boundary(&body, limit, extra);
        }
    }
}

fn boundary(body: &str, limit: usize, extra: usize) {
    let rtf = format!(r"{{\rtf1\ansi {body}Body}}");
    let result = Package::from_bytes(rtf.as_bytes());
    if extra == 0 {
        result.unwrap();
    } else {
        let err = result.expect_err("one over the header resource bound");
        assert!(
            matches!(err, Error::LimitExceeded{observed,limit:max,..} if max==limit && observed==limit+1),
            "{err}"
        );
    }
}
