# Developing Litchi

This page is for people who build and test this repository. To use the
library, start with [Getting started](getting-started.md).

## Reusing compiled crates with sccache

[sccache](https://github.com/mozilla/sccache) keeps compiled crates in one
cache, so that a new target directory or a new git worktree does not compile
them again. It is off unless you turn it on, and nothing in the repository
needs it.

Install sccache 0.22 or later, for example with
`cargo install sccache --locked`, then turn it on for one command or for the
current shell:

```sh
python3 tools/sccache_env.py run -- cargo build -p litchi-cli
eval "$(python3 tools/sccache_env.py env)"
```

Both start a server in the background when none runs. The settings belong to
one checkout and one target directory: run the tool from the checkout you
build, and run `env` again after you change `CARGO_TARGET_DIR`. A checkout or
target directory added later needs no server restart.

```sh
python3 tools/sccache_env.py stats
python3 tools/sccache_env.py stop
```

| Variable | Meaning | Default |
|---|---|---|
| `SCCACHE_PATH` | The sccache binary | `sccache` on `PATH` |
| `SCCACHE_DIR` | The cache directory | `litchi-sccache/<version>` in your cache directory |
| `SCCACHE_CACHE_SIZE` | The size limit | `20G` |
| `SCCACHE_SERVER_PORT` | The server's port | One for each user and sccache version |

What to expect:

- **Always compiled:** executables, test binaries, build scripts and
  `cargo clippy` on workspace crates. The cache helps most with a clean build.
- **Incremental compilation is off**, because sccache does not cache
  incremental crates. While you edit one large crate over and over, plain
  `cargo` in a warm target directory is faster.
- **Compilers run in the server**, not in your shell. A memory or CPU limit on
  the shell does not cover them; start the server under a limit of its own if
  you need one.
- **Keep `CARGO_*` variables the same.** Most of them are part of the cache key,
  so a build with another value compiles again.
- **Older versions share less.** Before 0.21, sccache reuses generated code,
  and the crates that depend on it, only for the same checkout and target
  directory paths. Before 0.22, it does not cache procedural macros. The tool
  says so and goes on.
- **Line tables may name another checkout.** A backtrace through a reused
  crate can show the directory of the checkout that compiled it first; the
  file name and the line are right. Crates that keep `CARGO_MANIFEST_DIR` in
  their code are not shared between checkouts.
- **No sccache, no problem.** When sccache is missing, its server cannot
  start, or the port belongs to another version or another program, the tool
  says so and the command runs without a cache.

## Build profiles

| Profile | Use it for |
|---|---|
| `dev`, `test` | Everyday work. Backtraces name files and lines in the workspace's crates. |
| `release-fast` | An optimized build while you iterate: it builds about four times faster than `release`, and the CLI is about 16% larger. |
| `release` | Final size and performance. |
| `profiling` | Like `release`, with symbols and line tables for a profiler. |

```sh
cargo build --profile release-fast -p litchi-cli
```

The debug profiles leave out variable and type information, which a debugger
needs. Environment variables override them:

```sh
CARGO_PROFILE_DEV_DEBUG=full cargo build     # full information for the workspace
CARGO_PROFILE_DEV_DEBUG=0 cargo build        # none, for the smallest target directory
```

Add `--config 'profile.dev.package."*".debug="full"'` for the dependencies too.

A plain `cargo build` or `cargo test` leaves out the benchmarks and the Python
extension. Use `--workspace`, or `-p litchi-bench` and `-p litchi-py`, to
include them.

## The local release gate

`bash tools/gate/run_gate.sh` keeps the test executables of its test rows
while its target directory is under 100 GiB and the disk has 150 GiB free, so
that a second run links only what changed. `GATE_KEEP_TESTS_GB` sets another
size; `0` deletes them after every batch.

## Generated iWork sources

The build script of `litchi-iwa-protos` generates Rust sources from the iWork
schemas. In a checkout of this repository it keeps them in
`litchi/iwa-protos` in your cache directory, and reuses them when the schemas,
the build script and `protoc` are the same. `LITCHI_IWA_PROTOS_CACHE` names
another directory by absolute path; `off` turns the cache off. You can delete
the directory at any time.

The build script also checks that the handwritten Pages and Numbers code that
uses these sources still matches the schemas. Cargo does not run it again after
an edit in those crates; `cargo test -p litchi-iwa-protos --test source_rules`
runs the same checks.

After editing a handwritten codec in `litchi-iwa-codecs`, run
`cargo test -p litchi-iwa-codecs --test source_rules`. These checks run
independently of the schema build.
