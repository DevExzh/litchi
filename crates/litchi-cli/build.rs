use std::env;
use std::fs;
use std::path::PathBuf;
use std::process::Command;

// `cargo build-cli-small` sets LITCHI_CLI_SMALL=1 for a release build; any
// other build leaves the default link arguments untouched.
fn main() {
    println!("cargo::rerun-if-env-changed=LITCHI_CLI_SMALL");
    if env::var("LITCHI_CLI_SMALL").as_deref() != Ok("1")
        || env::var("PROFILE").as_deref() != Ok("release")
    {
        return;
    }

    let target = env::var("TARGET").expect("Cargo sets TARGET");
    // Without unwind tables a panic can only abort cleanly, so a build that
    // unwinds on panic keeps them.
    if env::var("CARGO_CFG_PANIC").as_deref() != Ok("abort") {
        println!(
            "cargo::warning=build-cli-small keeps the default unwind tables because this build unwinds on panic"
        );
        return;
    }
    let Some(script) = linker_script(&target) else {
        println!("cargo::warning=build-cli-small keeps the default unwind tables on {target}");
        return;
    };
    println!("cargo::rerun-if-changed={script}");
    let directory = env::var("CARGO_MANIFEST_DIR").expect("Cargo sets CARGO_MANIFEST_DIR");
    let arg = format!("-T{directory}/{script}");
    if can_link(&target, &arg) {
        println!("cargo::rustc-link-arg-bin=litchi={arg}");
    } else {
        println!(
            "cargo::warning=build-cli-small could not link without unwind tables on {target}, keeping the defaults"
        );
    }
}

fn linker_script(target: &str) -> Option<&'static str> {
    match target {
        "x86_64-unknown-linux-gnu"
        | "x86_64-unknown-linux-musl"
        | "aarch64-unknown-linux-gnu"
        | "aarch64-unknown-linux-musl" => Some("no-unwind.ld"),
        _ => None,
    }
}

// Gold lacks INSERT. Try the actual target linker and driver flags, which can
// select a different linker even when rustc invokes the same compiler driver.
fn can_link(target: &str, arg: &str) -> bool {
    let out = PathBuf::from(env::var_os("OUT_DIR").expect("Cargo sets OUT_DIR"));
    let source = out.join("unwind_probe.rs");
    if fs::write(&source, "#[cfg(panic = \"abort\")] fn main() {}").is_err() {
        return false;
    }

    let mut rustc = Command::new(env::var_os("RUSTC").expect("Cargo sets RUSTC"));
    rustc.args(["--target", target, "-Cpanic=abort", "-Cstrip=symbols"]);
    if let Ok(linker) = env::var("RUSTC_LINKER") {
        rustc.arg(format!("-Clinker={linker}"));
    }
    if let Ok(flags) = env::var("CARGO_ENCODED_RUSTFLAGS") {
        rustc.args(flags.split_terminator('\x1f'));
    }
    rustc
        .arg(format!("-Clink-arg={arg}"))
        .arg(source)
        .arg("-o")
        .arg(out.join("unwind_probe"))
        .output()
        .is_ok_and(|output| output.status.success())
}
