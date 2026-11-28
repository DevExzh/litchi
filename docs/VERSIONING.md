# Versioning and deprecation policy

## Versions

- All workspace crates share the workspace version and are released together,
  in dependency order, by `tools/publish_crates.py`. The Python package
  `litchi-py` carries the same version.
- Versions follow [Semantic Versioning]. While the major version is `0`, a
  breaking change raises the minor version (`0.1.x` to `0.2.0`) and every
  other change raises the patch version.
- Every release has a section in [`CHANGELOG.md`](../CHANGELOG.md); breaking
  changes are marked **Breaking**.

## Minimum supported Rust version

- The MSRV is the `rust-version` in the workspace `Cargo.toml`, and CI checks
  the facade with every feature on exactly that version.
- Raising the MSRV is not a breaking change while the major version is `0`,
  but it needs at least a minor release and a **Changed** entry in the
  changelog.

## Deprecation

- A public Rust item is deprecated with `#[deprecated(since = "...", note =
  "...")]`, and the note names its replacement. The changelog lists it under
  **Deprecated**.
- A deprecated item stays for at least one minor release after the one that
  deprecates it, and is then removed in a release that lists it under
  **Removed**.
- Cargo features, CLI commands and options, and Python names follow the same
  rule: they are deprecated with a warning or note first, and removed no
  earlier than the next minor release.
- Security fixes may remove or change behavior without a deprecation period;
  the changelog says so under **Security**.

[Semantic Versioning]: https://semver.org/spec/v2.0.0.html
