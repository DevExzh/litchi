//! The build script checks native message routes in Pages and Numbers.
//! Run the checks here too because edits in those crates do not rerun this build script.

#[allow(dead_code)]
#[path = "../build.rs"]
mod build_script;

#[test]
fn sources_follow_the_build_script_rules() {
    build_script::provenance::enforce_source_rules().unwrap();
}
