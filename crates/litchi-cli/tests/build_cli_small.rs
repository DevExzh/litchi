// Cargo does not run unit tests in build scripts.
include!("../build.rs");

#[test]
fn linux_elf_targets_use_the_discard_script() {
    for arch in ["x86_64", "aarch64"] {
        for abi in ["gnu", "musl"] {
            let target = format!("{arch}-unknown-linux-{abi}");
            assert_eq!(linker_script(&target), Some("no-unwind.ld"), "{target}");
        }
    }
}

#[test]
fn other_targets_keep_the_platform_defaults() {
    for target in [
        "aarch64-apple-darwin",
        "x86_64-apple-darwin",
        "x86_64-pc-windows-msvc",
        "x86_64-pc-windows-gnu",
        "i686-unknown-linux-gnu",
        "aarch64-linux-android",
        "wasm32-unknown-unknown",
    ] {
        assert_eq!(linker_script(target), None, "{target}");
    }
}
