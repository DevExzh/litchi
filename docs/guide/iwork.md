# Apple iWork

With the `pages`, `keynote` and `numbers` features (or `iwork` for all
three), Pages, Keynote and Numbers files open through `litchi::open` as
`File::Pages`, `File::Keynote` and `File::Numbers`. Building these features
needs the `protoc` compiler; see [Cargo features](../features.md#system-requirements).

Both forms of an iWork file open the same way: the single-file package and
the package directory that the apps write. A package opened from a directory
is held in its single-file form, and `save()` writes it back as a directory.

```rust
use litchi::props;
use litchi::view::Mode;

fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/iwork/numbers/basic.numbers")?;
    println!("{}", file.view(Mode::Outline)?);

    let file = file.set("/sheet[1]/table[1]/B2", props! { litchi::keys::VALUE => 42 })?;
    file.save_as(std::env::temp_dir().join("budget.numbers"))?;
    Ok(())
}
```

iWork files support `text()`, `metadata()`, paths, queries, views and the
write verbs like every other format; `capabilities()` lists the elements and
properties each of the three formats can edit.

The unified API exposes no native object identifiers or Protocol Buffer
values. `OpenOptions::pages_options`, `keynote_options` and `numbers_options`
pass each format's source and semantic limits.

The `litchi::pages`, `litchi::keynote` and `litchi::numbers` modules are the
format crates, for format-specific reading and writing.
