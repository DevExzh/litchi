# Presentations

PPT, PPTX and ODP files read through the presentation view. Keynote files
are covered in [Apple iWork](iwork.md).

## The presentation view

```rust no_run
fn main() -> litchi::Result<()> {
    let file = litchi::open("deck.pptx")?;
    let presentation = file.presentation()?;
    println!("{} slides", presentation.slide_count()?);
    for slide in presentation.slides()? {
        println!("{:?}: {:?}", slide.number(), slide.title()?);
        println!("{}", slide.text()?);
    }
    if let Some(first) = presentation.slide(0)? {
        println!("first slide: {}", first.text()?);
    }
    Ok(())
}
```

`slide(position)` takes a zero-based position and returns `None` past the
end.

## Slides and shapes by path

A slide is `/slide[N]` and a shape on it is `/slide[N]/shape[M]`, both
one-based.

```rust
use litchi::{FileFormat, NewNode};

fn main() -> litchi::Result<()> {
    let deck = litchi::create(FileFormat::Pptx)?;
    let deck = deck.add("/", NewNode::new("slide").prop("layout", "Blank"))?.file;
    let text_box = NewNode::new("shape")
        .prop("text", "Welcome")
        .prop("x", "1cm")
        .prop("y", "1cm")
        .prop("w", "10cm")
        .prop("h", "2cm");
    let deck = deck.add("/slide[1]", text_box)?.file;
    assert_eq!(deck.presentation()?.slide_count()?, 1);
    assert!(deck.text()?.contains("Welcome"));
    Ok(())
}
```

Coverage of slide and shape edits differs by format; `capabilities()` lists
what each supports. For example, legacy PPT files support setting the text
and geometry of top-level shapes, hiding slides, and moving and removing
slides:

```rust no_run
use litchi::{Placement, props};

fn main() -> litchi::Result<()> {
    let source = litchi::open("slides.ppt")?;
    let commit = source.edit(|edit| {
        edit.set("/slide[1]/shape[1]", props! { "text" => "Updated title" })?;
        edit.move_to("/slide[1]", Placement::End)?;
        edit.remove("/slide[1]")
    })?;
    commit.file().save_as("revised.ppt")?;
    Ok(())
}
```

## PPTX specifics

The PPTX handle reports the slide size in EMU (914,400 per inch) and the
slide catalog:

```rust no_run
use litchi::File;

fn main() -> litchi::Result<()> {
    if let File::Pptx(pptx) = litchi::open("deck.pptx")? {
        let (width, height) = pptx.slide_size()?;
        println!("{width} x {height} EMU, {} slides", pptx.slide_catalog()?.len());
    }
    Ok(())
}
```

The `litchi::pptx` module is the PowerPoint format crate. It has its own
builder for authoring decks with masters, layouts, charts, SmartArt and
animations, and reports its own error type:

```rust no_run
use litchi::pptx::builder::Builder;

fn main() -> Result<(), Box<dyn std::error::Error + Send + Sync>> {
    let mut builder = Builder::new()?;
    builder
        .presentation()?
        .add_slide()?
        .add_text_box("My Presentation", 0, 0, 914_400, 914_400);
    builder.build()?.save("output.pptx")?;
    Ok(())
}
```
