# Markdown test-data provenance

## CommonMark 0.31.2

- Upstream: CommonMark Spec 0.31.2, <https://spec.commonmark.org/0.31.2/spec.json>
  (John MacFarlane and contributors).
- Vendored file: `tests/corpus/commonmark-0.31.2/spec.json`, SHA-256
  `d431b29d97b6f73e69d547109cf5081578fac931e72afe95639ebe766c1b2a20`.
- License: CC BY-SA 4.0, reproduced as `LICENSE-CC-BY-SA-4.0.txt` beside the corpus.

## GitHub Flavored Markdown

- Upstream: <https://github.com/github/cmark-gfm>, tag `0.29.0.gfm.13`
  (commit `587a12bb54d95ac37241377e6ddc93ea0e45439b`), path `test/spec.txt`.
- Vendored file: `tests/corpus/gfm-0.29.0.gfm.13/spec.json`, SHA-256
  `89cfcb21173de246f141ef6832395b74d45a23595ddf65bf6ffb0334d3e7c651`.
  Generated locally with the upstream `test/spec_tests.py --spec test/spec.txt --dump-tests`.
- License: specification CC BY-SA 4.0 (reproduced beside the corpus);
  extractor and repository BSD-2-Clause (upstream `COPYING`, reproduced as
  `COPYING-BSD-2-Clause.txt`).

## Project fixtures

`roundtrip-*.md` are project-authored, Apache-2.0 (this repository).
