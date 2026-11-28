# litchi-core fuzzing

This cargo-fuzz package covers format detection and the path/selector grammar.

| Target | Input | Seeds |
| --- | --- | --- |
| `detect_format` | Arbitrary bytes to the RTF signature detector. | `corpus/detect_format/`: one RTF prefix, one near-miss. |
| `selector_grammar` | Arbitrary UTF-8 to `selector::Path::parse`, `Path::parse_relative` and `selector::Query::parse`. Each input must fail with a typed error at a char-boundary offset, or parse to a value whose `Display` reparses to an equal value. | `corpus/selector_grammar/`: hand-written word, slide, sheet-range, story-axis, predicate, CSS-chain, quoting and malformed forms. |

Run from this directory, with artifacts and build output outside the checkout
(copy the seeds to a scratch directory first if you do not want libFuzzer to
add to them):

```sh
CARGO_TARGET_DIR="$scratch/target" cargo +nightly fuzz run detect_format corpus/detect_format -- \
  -artifact_prefix="$scratch/artifacts/" -max_len=65536 -timeout=10 -rss_limit_mb=2048
CARGO_TARGET_DIR="$scratch/target" cargo +nightly fuzz run selector_grammar corpus/selector_grammar -- \
  -artifact_prefix="$scratch/artifacts/" -max_len=16400 -timeout=10 -rss_limit_mb=2048
```
