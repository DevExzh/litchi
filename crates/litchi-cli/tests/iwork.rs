//! iWork views and validation through the command line.
use std::path::{Path, PathBuf};
use std::process::{Command, Output};

fn fixture(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork")
        .join(name)
}

fn cli(command: &str, path: &Path, args: &[&str], status: i32) -> Output {
    let output = Command::new(env!("CARGO_BIN_EXE_litchi"))
        .arg(command)
        .arg(path)
        .args(args)
        .output()
        .unwrap();
    assert_eq!(output.status.code(), Some(status), "{path:?} {output:?}");
    output
}

#[test]
fn chart_views_keep_siblings_and_warn_once() {
    let file = fixture("keynote/chart-data-native.key");
    for (command, args) in [
        ("get", &["/", "--depth", "6", "--json"][..]),
        ("query", &["*", "--json"]),
        ("query", &["*"]),
    ] {
        let output = cli(command, &file, args, 0);
        let warning = String::from_utf8(output.stderr).unwrap();
        assert_eq!(warning.matches("warning[").count(), 1, "{warning}");
        assert!(warning.contains("font.size"));
        if args.contains(&"--json") {
            let _: serde_json::Value = serde_json::from_slice(&output.stdout).unwrap();
        }
        let text = String::from_utf8(output.stdout).unwrap();
        assert!(text.contains("/slide[1]/chart[1]"));
        assert!(text.contains("/slide[1]/placeholder[1]"));
    }
    assert!(
        cli("get", &file, &["/", "--depth", "0", "--json"], 0)
            .stderr
            .is_empty()
    );
}
