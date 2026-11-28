# Contributing

This project has a [code of conduct](CODE_OF_CONDUCT.md). By interacting with
this repository and its community you agree to abide by its terms.

## Ways to contribute

- **Documentation.** Corrections, clearer explanations and new examples are
  welcome. User documentation lives under [`docs/`](../docs/README.md); see
  the documentation rules below.
- **Issues.** Help make existing issues reproducible, or share your
  experience with them.
- **Code.** For anything beyond a small fix, open an issue first so that the
  approach can be discussed before you write the code.

## Submitting an issue

- Use the issue tracker for bugs and feature requests, and discussions for
  questions.
- Search the tracker, including closed issues, before opening a new one.
- Check that you are using the latest version.
- Use a clear title, and include the steps to reproduce, the error message,
  the Litchi version and your operating system.
- A failing test, or a small file that reproduces the problem, is the best
  report. Only attach files you are allowed to share.

## Submitting a pull request

- Install the local guard once with `pre-commit install`.
- Before opening the pull request, run:
  - `cargo fmt --all`
  - `cargo lint` (the repository's lint alias: Clippy on every workspace
    library, warnings denied)
  - `cargo test --workspace --all-features`
- Add tests and documentation for new behavior. Rust examples in the guide
  under `docs/` are compiled by `cargo test --doc -p litchi --all-features`.
- Keep unrelated changes out of the pull request, and explain in its
  description why the change should land.
- The repository rules in [`AGENTS.md`](../AGENTS.md) apply to every change:
  no verification or evidence documents, no internal record numbers, no files
  of 1 MiB or more outside `test-data/`, and fixtures copied into `test-data/`
  with their provenance.

## Documentation rules

- `README.md` files stay short: what the project or crate is, its status,
  how to install it, and links to the documentation. Usage, API examples and
  implementation details belong in `docs/` or in the API documentation.
- `FEATURE_MATRIX.md` files are checklists: a feature name and its status.
- `python3 tools/check_docs_policy.py` checks these rules, relative links and
  internal record numbers.

## Releasing (maintainers)

1. Update `version` under `[workspace.package]` in the root `Cargo.toml`, and
   in the manifests that set their own version (`crates/litchi`,
   `crates/pyo3-litchi` and its `pyproject.toml`, `crates/soapberry-zip`,
   `crates/xml-minifier`, `crates/xml-minifier-macros`).
2. Move the `Unreleased` entries in `CHANGELOG.md` under the new version.
3. Commit, tag the commit with the version, and push the tag.
4. Publishing a GitHub release runs the crates.io publish workflow.

## Resources

- [How to contribute to open source](https://opensource.guide/how-to-contribute/)
- [About pull requests](https://docs.github.com/en/pull-requests/collaborating-with-pull-requests/proposing-changes-to-your-work-with-pull-requests/about-pull-requests)
