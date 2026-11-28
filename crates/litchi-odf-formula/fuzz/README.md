# litchi-odf-formula fuzzing

This cargo-fuzz package covers the OpenDocument Formula (MathML) reader,
writer and package round trip.

| Binary | Input |
| --- | --- |
| `formula` (libFuzzer target) | The low two bits of the first byte select a mode: `0` arbitrary UTF-8 MathML; `1` arbitrary Formula package bytes; `2` a byte-decoded, bounded MathML 2 grammar whose trees must parse, validate, serialize, package and reopen; `3` single-rule grammar breakers that must be rejected. |
| `replay` (plain binary) | Replays every file in the given paths (default `corpus/formula`) through the same checks, without `cargo-fuzz`. |

`corpus/formula/` is both the seed corpus and the regression corpus
(hand-written inputs and byte recipes).

Replay on stable, from the repository root:

```sh
cargo run --release --manifest-path crates/litchi-odf-formula/fuzz/Cargo.toml \
  --bin replay -- crates/litchi-odf-formula/fuzz/corpus/formula
```

Fuzz, minimize the corpus, or reproduce an artifact from this directory:

```sh
cargo +nightly fuzz run formula corpus/formula -- \
  -max_total_time=300 -timeout=10 -rss_limit_mb=2048 -artifact_prefix=artifacts/formula/
cargo +nightly fuzz cmin formula corpus/formula
cargo +nightly fuzz run formula artifacts/formula/<artifact>
```

Do not commit `artifacts/`; add only minimized inputs that reproduce a distinct
regression.
