//! The build script checks that handwritten sources still match the schemas,
//! also in the Pages and Numbers crates that consume these codecs. Cargo does
//! not run it again when only a consumer changes, so apply its rules here too.

#[allow(dead_code)]
#[path = "../build.rs"]
mod build_script;

#[test]
fn sources_follow_the_build_script_rules() {
    build_script::provenance::enforce_source_rules().unwrap();
}
