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
