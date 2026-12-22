# Agent instructions

## Documentation and commit messages

- **`FEATURE_MATRIX.md` files are feature checklists only.** Keep feature names
  and support/read/write status. Never add implementation details, API inventories,
  test details, validation results, progress notes, or verification narratives.
- **Never commit verification-process documents.** Do not add test reports,
  command logs, validation receipts, evidence summaries, or procedural write-ups.
  Keep verification artifacts and working notes outside the repository.
- **Briefly describe changes in commit messages.** Do not create verification
  documents or append implementation/test narratives to feature matrices.

## Documentation placement

- **`README.md` files stay concise.** The root README and each crate's
  README say what the project or crate is, its status, the supported formats
  (root only), one install snippet, links to the documentation and the
  license. Never put implementation details (architecture, crate ownership,
  data structures, limit internals, performance internals), API usage (code
  examples, method lists, CLI invocations), progress or "current status"
  narratives, or unmeasured performance claims in a README.
- **User documentation lives under `docs/`.** Usage and API examples go in
  `docs/getting-started.md`, `docs/guide/`, `docs/cli.md` and
  `docs/python.md`; feature flags in `docs/features.md`. API details go in
  rustdoc. Every identifier and example in these documents must exist in the
  code. The Rust examples in `docs/getting-started.md` and `docs/guide/` are
  compiled, and where they open a fixture from `test-data/` run, by
  `cargo test --doc -p litchi --all-features`; a new guide page must be added
  to the `user_guide` module in `crates/litchi/src/lib.rs`.
- **Crate READMEs link with absolute repository URLs**
  (`https://github.com/DevExzh/litchi/blob/main/...`), because crates.io
  renders them outside the repository.
- **No design records, reviews or internal process documents.** Do not add
  architecture decision records, design consensus documents, review notes,
  scenario checklists, migration narratives or test-disposition notes.
- **`README.md` files exist only** at the repository root, in a crate's root,
  in a crate's `fuzz/` package and as indexes under `docs/`. A fuzz README
  lists the target names, each with a one-line plain-language purpose, and
  the single generic `cargo +nightly fuzz run <target>` command; it names no
  internal API or type and carries no narrative.
- **Fixture and asset notes are `PROVENANCE.md` files** carrying provenance
  only: what the file is (one line), source project, upstream path and
  license.
- `python3 tools/check_docs_policy.py` enforces the README, feature-matrix,
  link, record-number and guide-registration rules.

## Source file size and layout

- **Keep every source file under 1,000 lines**, tests and build scripts
  included. Exempt are generated code, large static tables or configuration
  data, and vendored code.
- **Divide by responsibility and cohesion, never by line count.** Each file
  holds one topic whose name tells a maintainer what is inside. Do not create
  `part2.rs`, `misc.rs` or `helpers2.rs` files, and do not cut a cohesive unit
  in half to reach the limit.
- **Group related files in directories** instead of listing many flat `*.rs`
  files with a shared prefix: `keynote/chart/title.rs`, not
  `keynote_chart_title_codec.rs`.
- **Migrate gradually.** Many existing files are over the limit. Put new code
  in a focused module instead of growing them, and move the part you are
  changing out when that is practical. Keep moves and behaviour changes in
  separate commits, so that a move can be reviewed as a move.

## No internal record numbers

Code, strings, comments and documents must make sense without any record
outside the repository.

- **Never write an internal record, change, milestone or wave number** in a
  comment, a doc comment, a string literal (error messages, suggestions, CLI
  help, lint and `allow` reasons, panic and assertion messages), a tool
  message or a Markdown file. This covers forms such as `record 0351`,
  `change-0416`, `0362ye`, `M1 R4a`, `wave 3` and `owner decision 2`.
- **Say the reason, not where it was decided.** A comment states the fact or
  the constraint itself; an error message tells the user what is wrong and
  what to do.
- **Do not name new identifiers, files or fixtures after a record number.**
- This includes architecture decision record and design-document citations
  (`ADR 0034`, `design §12`) and milestone or priority labels (`P0`,
  `Phase 2`). Design records are not kept in the repository.
- Still allowed: file-format record numbers (`BIFF record 0x0809`),
  specification citations (`[MS-XLS] 2.4.21`, `ECMA-376 §17.3`; a bare `§N`
  must name its specification nearby), upstream issue ids, and the OfficeCLI
  priority-tier data values (`P0`, `v1`, `P1`, `P2`, `deferred-P1`,
  `deferred-P2`) used in `tools/officecli_dispositions.json` and the tools
  that read it. Milestone wording such as `Phase 2 (P1)` or "the P0 set" is
  not allowed.

## Repository size restrictions

GitHub blocks any file larger than 100 MiB, warns above 50 MiB, and rejects
pushes larger than 2 GB. These rules apply to every branch, worktree and
agent.

### Never commit

- **Verification or evidence documents, anywhere.** This covers change
  records, progress logs, test reports, receipts, command logs, and analysis,
  qualification, comparison or report JSON.
- **Raw captures.** This covers `capture*/` directories, `perf.data`,
  heaptrack output, stack and unwind dumps, and source tarballs.
- **Benchmark or harness binaries, of any size.** Do not commit anything under
  a `binaries/` directory, or any other compiled executable.
- **Any other new file of 1 MiB or more** outside `test-data/`. Keep fixtures
  under `test-data/` small as well.

Keep verification artifacts and working notes outside the repository, for
example in the session scratchpad or another directory outside the checkout.
Briefly describe changes in commit messages.

### Check before every commit

Both commands must print nothing; otherwise unstage the files they list.

```sh
git diff --cached --name-only --diff-filter=AM | grep '/binaries/'
git diff --cached --no-renames --diff-filter=A --raw --no-abbrev -- . ':!test-data' |
  awk -F'\t' '{split($1, m, " "); print m[4], $2}' |
  git cat-file --batch-check='%(objectsize) %(rest)' |
  awk '$1 >= 1048576'
```
