# litchi-imgconv fuzzing

This cargo-fuzz package covers the metafile and bitmap conversion pipeline;
each target runs one entry point under small render, output and record budgets.

| Target | Input |
| --- | --- |
| `emf_svg`, `emf_png` | EMF bytes to `convert_metafile(Emf, Svg/Auto)` and `(Emf, Png)` |
| `wmf_svg`, `wmf_png` | WMF bytes to `convert_metafile(Wmf, Svg/Auto)` and `(Wmf, Png)` |
| `pict_svg` | PICT bytes to `convert_metafile(Pict, Svg/Auto)` |
| `pict_png` | PICT bytes (with or without the 512-byte header) to `PictParser` + `PictConverter::convert_to_png` |
| `pict_convert` | PICT bytes to `pict::convert_pict_with_options` |
| `blip_convert` | A complete OfficeArt BLIP record to `Blip::parse`, `decode_data`, `to_png`/`to_svg` and `File::extract` |
| `odraw_scan` | OfficeArt BLIP records to `image::scan`/`store`/`get`/`all`/`delay`/`record` |
| `emfplus_stream` | A bare EMF+ record stream to `EmfPlusRecordIter` and the comment-body helpers |
| `emfplus_render` | An EMF+ payload to `EmfPlusSvgRenderer`, and the same payload wrapped as one `EMR_COMMENT_EMFPLUS` in a synthetic EMF |
| `bitmap_op` | Eight selector/policy/color bytes, then an EMF or WMF bitmap record or a DIB brush |
| `dib_decode` | One color-usage selector byte, then a packed DIB |

The EMF, WMF and EMF+ targets use a record-aware custom mutator
(`fuzz_targets/common/mutate.rs`). There is no checked-in corpus.

Run from the repository root, seeding from small metafiles in `test-data/`,
with corpus, artifacts and build output outside the checkout:

```sh
mkdir -p "$scratch/corpus/emf_png" "$scratch/artifacts"
find test-data -type f -iname '*.emf' -size -64k -exec cp {} "$scratch/corpus/emf_png/" \;
cd crates/litchi-imgconv/fuzz
CARGO_TARGET_DIR="$scratch/target" cargo +nightly fuzz run emf_png "$scratch/corpus/emf_png" -- \
  -artifact_prefix="$scratch/artifacts/" -max_total_time=2400 -max_len=262144 \
  -timeout=10 -rss_limit_mb=2048
```

Use `*.wmf` files for the WMF targets. The release profile enables overflow
checks, so arithmetic overflow is reported as a crash.
