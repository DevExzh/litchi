#[path = "../benches/support/mod.rs"]
mod support;

use std::time::Instant;

fn t<R>(f: impl FnOnce() -> R) -> (R, f64) {
    let s = Instant::now();
    let r = f();
    (r, s.elapsed().as_secs_f64() * 1e3)
}

fn main() {
    let only: Vec<String> = std::env::args().skip(1).collect();
    let sizes: Vec<usize> = std::env::var("SIZES")
        .unwrap_or("100,1000".into())
        .split(',')
        .map(|s| s.parse().unwrap())
        .collect();
    let ops: usize = std::env::var("OPS")
        .ok()
        .map_or(1000, |v| v.parse().unwrap());
    for spec in support::specs() {
        if !only.is_empty() && !only.iter().any(|o| o == spec.name) {
            continue;
        }
        for &n in &sizes {
            let r = std::panic::catch_unwind(|| {
                let (built, build) = t(|| support::try_grow(&spec, &support::empty(&spec), 1, n));
                let built = match built {
                    Ok(f) => f,
                    Err(e) => {
                        println!("{} n={n} build error {e}", spec.name);
                        return;
                    },
                };
                let bytes = built.to_bytes().unwrap();
                let (file, open) = t(|| litchi::open_bytes(bytes.clone()).unwrap());
                let (tl, text) = t(|| file.text().map(|s| s.len()).unwrap_or(0));
                let path = (spec.set_path)(n / 2 + 1);
                let (one, set1) = t(|| {
                    file.set(
                        path.as_str(),
                        litchi::Props::new()
                            .with(spec.set_key, support::value(&spec, n / 2 + 1, 9)),
                    )
                });
                if let Err(e) = &one {
                    println!("{} n={n} set1 error {e}", spec.name);
                }
                let items = support::set_items(&spec, n, ops, 1);
                let (b, sets) = t(|| file.batch(items, litchi::BatchMode::Atomic));
                let commits = b.as_ref().map(|c| c.diagnostics().commits()).unwrap_or(0);
                if let Err(e) = &b {
                    println!("{} n={n} set batch error {e}", spec.name);
                }
                let items = support::add_items(&spec, n, ops);
                let (a, adds) = t(|| file.batch(items, litchi::BatchMode::Atomic));
                let acommits = a.as_ref().map(|c| c.diagnostics().commits()).unwrap_or(0);
                if let Err(e) = &a {
                    println!("{} n={n} add batch error {e}", spec.name);
                }
                let (_, save) = t(|| file.to_bytes().unwrap().len());
                println!(
                    "{:8} n={n:6} bytes={:8} build={build:9.1} open={open:7.2} text={text:7.2} set1={set1:8.2} sets{ops}={sets:9.1} (commits {commits}) adds{ops}={adds:9.1} (commits {acommits}) save={save:7.2} ms textlen={tl}",
                    spec.name,
                    bytes.len()
                );
            });
            if r.is_err() {
                println!("{} n={n} PANIC", spec.name);
            }
        }
    }
}
