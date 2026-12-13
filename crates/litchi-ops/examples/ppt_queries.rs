//! Time whole-deck legacy PowerPoint queries. Supply the PPT path, workload
//! (paragraph-list, paragraph-text, run-list, run-per-shape or run-text) and pass count.
//! Each pass visits the deck in native shape order on the same open handle.

#[cfg(not(feature = "ppt"))]
fn main() {
    eprintln!("ppt_queries needs the ppt feature");
}

#[cfg(feature = "ppt")]
fn main() -> Result<(), Box<dyn std::error::Error>> {
    use litchi_core::selector::{Path, Query, Scope};
    use std::hint::black_box;
    use std::time::Instant;

    let mut args = std::env::args().skip(1);
    let path = args.next().ok_or("missing PPT path")?;
    let workload = args.next().ok_or("missing workload")?;
    let passes: usize = args.next().ok_or("missing pass count")?.parse()?;
    let (kind, text) = match workload.as_str() {
        "paragraph-list" => ("paragraph", false),
        "paragraph-text" => ("paragraph", true),
        "run-list" => ("run", false),
        "run-per-shape" => ("shape", false),
        "run-text" => ("run", true),
        _ => return Err("unrecognized query workload".into()),
    };
    let file = litchi_ops::open_bytes(std::fs::read(path)?)?;
    let start = Instant::now();
    let mut result = None;
    for _ in 0..passes {
        let mut count = 0usize;
        let mut bytes = 0usize;
        for node in file.query(kind)? {
            let node = node?;
            if workload == "run-per-shape" {
                let path = node.path().to_string();
                let query =
                    Query::parse("run")?.with_scope(Scope::Path(Box::new(Path::parse(&path)?)));
                for run in file.query(query)? {
                    black_box(run?.path());
                    count += 1;
                }
                continue;
            }
            count += 1;
            if text {
                if let Some(value) = node.view().text()? {
                    bytes += value.len();
                }
            } else {
                black_box(node.path());
            }
        }
        if let Some(previous) = result.replace((count, bytes)) {
            assert_eq!(previous, (count, bytes));
        }
    }
    let (count, bytes) = result.ok_or("need at least one pass")?;
    println!(
        "{workload} {count} {bytes} {:.3}",
        start.elapsed().as_secs_f64() * 1e3 / passes as f64
    );
    Ok(())
}
