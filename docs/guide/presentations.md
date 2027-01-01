# Presentations

PPT, PPTX and ODP files read through the presentation view. Keynote files
are covered in [Apple iWork](iwork.md).

PPT covers PowerPoint 97 and later, and PowerPoint 95 and PowerPoint 4.0
(Windows and Macintosh) read-only: their slide and notes text, metadata,
Markdown and text view are read, their edits return
`unsupported_capability`, a save writes the original bytes unchanged, and
`File::export` converts them to PPTX.

## The presentation view

```rust
fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/pptx/SmartArt.pptx")?;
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
end. `Slide::notes()` returns a Keynote slide's speaker notes and
`Slide::hidden()` whether a Keynote slide is skipped in a show; the other
formats read notes and the hidden flag through paths, at `/slide[N]/notes`
and the slide's `hidden` property.

## Slides and shapes by path

A slide is `/slide[N]` and a shape on it is `/slide[N]/shape[M]`, both
one-based.

PPT and PPTX report `geometry` as a DrawingML preset name such as `rect`.
Freeform geometry is `custom`. A PPT shape without a matching preset uses
`officeArt:<id>`, where `<id>` is its decimal OfficeArt shape type. A PPT
paragraph with explicit first-line and left-margin positions reports their
difference as `indent`. Negative values indicate a hanging indent.

```rust
use litchi::value::Length;
use litchi::{FileFormat, NewNode};

fn main() -> litchi::Result<()> {
    let deck = litchi::create(FileFormat::Pptx)?;
    let deck = deck.add("/", NewNode::new(litchi::ElementKind::Slide).prop(litchi::keys::slide::LAYOUT, "Blank"))?.file;
    let text_box = NewNode::new(litchi::ElementKind::Shape)
        .prop(litchi::keys::TEXT, "Welcome")
        .prop(litchi::keys::shape::X, Length::from_emu(360_000))
        .prop(litchi::keys::shape::Y, Length::from_emu(360_000))
        .prop(litchi::keys::shape::WIDTH, Length::from_emu(3_600_000))
        .prop(litchi::keys::shape::HEIGHT, Length::from_emu(720_000));
    let deck = deck.add("/slide[1]", text_box)?.file;
    assert_eq!(deck.presentation()?.slide_count()?, 1);
    assert!(deck.text()?.contains("Welcome"));
    let copy = deck.add("/", NewNode::copy_from("/slide[1]"))?;
    assert_eq!(copy.path.to_string(), "/slide[2]");
    Ok(())
}
```

In PPTX, `NewNode::copy_from` takes a path in the same presentation.
Add a slide under `/` or a top-level drawing under the destination slide.
Properties passed with `prop` apply to the copy. See
[copying slides and drawings](../cli.md#copy-slides-and-drawings-in-a-pptx-presentation).

For PPTX, `layout` takes a layout's name, a layout type such as `blank`,
`title` or `titleOnly`, or a position counted from 1. An exact name wins, then
a name in other letter case, a type and a position. Without `layout` the slide
uses the deck's first layout. `title` and `text` fill its title and body
placeholders. An unknown or ambiguous value is refused with the available
names.

Coverage of slide and shape edits differs by format; `capabilities()` lists
what each supports. A transaction over a legacy PPT file:

```rust
use litchi::{Placement, props};

fn main() -> litchi::Result<()> {
    let source = litchi::open("../../test-data/ole/ppt/SampleShow.ppt")?;
    let commit = source.edit(|edit| {
        edit.set("/slide[1]/shape[1]", props! { litchi::keys::TEXT => "Updated title" })?;
        edit.move_to("/slide[1]", Placement::End)?;
        edit.remove("/slide[1]")
    })?;
    commit.file().save_as(std::env::temp_dir().join("revised.ppt"))?;
    Ok(())
}
```

In PowerPoint 97 and later binary files, add a `slide` under `/` with
`title` and `text` for the title and body. A newline starts a paragraph.
With either property, the default layout is Title and Content. Otherwise,
the default is Blank. The `layout` property accepts
a name, type or binary layout number. For example, `Title Slide`,
`titleSlide` and `0` select a centered title and subtitle. Set `title`
on its own to change an existing slide's title. Litchi restores a missing
title placeholder from the slide master when the title slot is unambiguous.
Outer spaces are preserved. In a title edit, a newline becomes a PowerPoint
manual line break (a vertical tab).

Add `notes` under `/slide[1]` with `text` set to one nonempty line without
surrounding whitespace. Litchi creates the notes master if the presentation
has none. New pages include a slide number in the master's number box.
Use `set` on `/slide[1]/notes` to edit an existing page.
If two slides reference the same page, removing it from one slide
leaves the page and its text attached to the other. Removing the slide
that owns the page transfers it to the first remaining slide that refers
to it. When a move puts another reference ahead of the owner, PPT
removes that extra reference so PowerPoint still shows the notes on the
original slide. To give a slide separate notes, detach the page and add
new notes. A PPT dump restores
single-line speaker notes as plain text.

Use `duplicateFrom=1` to copy the first slide. You can also supply
`layout`, `title` and `text` to change the copy’s layout, title
and first body or subtitle. On a Blank or Title Only copy without a body
slot, `text` adds a separate placeholder below existing text when space
allows. Set the name, timing, visibility or background separately on the copy.

Copies keep notes, transitions, sounds, animations, links, pictures,
tables and groups, including in PPT files saved by newer PowerPoint versions.
The copy has its own notes page, comments, embedded charts and OLE objects.
When slides share a notes page, only a copy of the first slide that
refers to it gets the notes.
Copied comments keep their authors, dates and positions. The dump leaves
comments out and warns about them.
Use PowerPoint when comparison history depends on slide order or a slide
has linked OLE objects or unresolved animation targets. If a copy fails, `--unsupported warn` adds no slide.

Changing the layout keeps existing shapes and text at their current positions.
Placeholders without a matching slot become unpositioned. Changing the
layout alone replaces the saved PowerPoint layout binding.

Query `slideMaster` to find the presentation’s native master IDs. Set
`masterId` (also accepted as `master`) on a slide to switch designs.
For a title master, set `layout=Title Slide` in the same command unless
the slide already has that layout. The slide keeps its local overrides.
When you switch back from a custom layout, Litchi restores the original
layout reference. If PowerPoint saved the slide on the custom layout
without a previous reference, select a layout on the destination master.
The default in that case is Title and Content.

Removing a slide also removes its entries from custom shows. A jump to a
deleted slide goes to the next surviving slide. If there is no next slide,
the jump becomes inactive. Warnings identify the show or hyperlink and
the affected slides.

PPT dumps restore the slide size, slide names, layouts and backgrounds, and the first
title and body with their positions, names, visibility, hyperlinks and
uniform text formatting. Shapes, text boxes and connectors that stand
directly on a slide keep their place in the stacking order, and connectors
stay attached to the shapes a replay has. A plain line becomes a straight
connector. A typeface that a new presentation does not have falls back to
the default one. The dump's warnings name the kinds of content that a replay
leaves out, such as charts and groups.

To add a `picture` to a binary PPT slide, give `src` a local file path or
a base64 data URI. PNG, JPEG, BMP, TIFF, EMF and WMF are supported. The CLI and Rust builds
with the `images` feature render QuickDraw PICT pictures as PNG for Windows.
Set `x`, `y`, `width` and `height` with units, such as `width=2in`. Each
side defaults to one inch and the default position is the top left.
Use `alt` for a description and `cropLeft=12.5` to crop 12.5 percent from
the left. The other sides use `cropRight`, `cropTop` and `cropBottom`.
Identical pictures share the image data. A dump emits the data once
and can reuse it with `src=ppt:/slide[1]/picture[1]`. Replay preserves
rotation, horizontal and vertical flips, brightness, contrast and simple
offset shadows. Picture commands follow the other drawings and use
`zorder` to put pictures behind them when needed. A warning gives the
slide and picture number of each frame that cannot be restored or would
exceed the replay budget.

To group drawings directly on a PPT slide, give `shapes` at least two
distinct paths or numbers. Numbers start at one at the back of the slide
and skip placeholders. Keep tables, animated drawings and media with
playback outside groups. PowerPoint can lose member animations and
playback when grouping. The group takes the place of the frontmost member.

Set `ungroup=true` on the group alone to return its members to the slide
with their scale, rotation and reflections applied. If the group has a
link or action, remove it in PowerPoint first. The command identifies
a drawing if stretching the group would distort its adjustment handles
or the outline of a newer preset. Ungroup it in PowerPoint in that case.

Address one member by its path, including through nested groups. You can
change its text, formatting, size, position and stacking order. Positions
are measured on the slide, including when the group is rotated or mirrored.
The enclosing groups resize around their members. A connector in the
group stays where it is, so move it as well when you move the drawing it
is attached to. Use the group as the parent to add a shape, connector or
picture. Removing one of the last two members dissolves the group and puts
the remaining drawing in its place.
Ungroup first to edit paragraphs, runs or links in a shape. For table cells,
use the run path below. For newer
presets stored with a fallback outline, you can move, resize and restack
the member. Use PowerPoint to rename it or change its appearance or text.
These edits in the binary file would replace the preset with its outline.

Dumps can recreate flat groups of shapes and connectors, including
rotated members. They warn when they skip a nested, rotated or mirrored
group or one containing a picture. Near the replay limit, dumps give
tables and pictures priority and report how many groups they leave out.

```sh
litchi add deck.ppt '/slide[1]' --type group --prop 'shapes=1,/slide[1]/picture[1]' --prop name=Logo
litchi set deck.ppt '/slide[1]/group[1]/shape[1]' --prop text=Updated --prop x=1in
litchi add deck.ppt '/slide[1]/group[1]' --type shape --prop width=2in --prop height=1in
litchi set deck.ppt '/slide[1]/group[1]' --prop ungroup=true
```

Remove a whole picture, table or group by its slide path, such as
`/slide[2]/picture[1]` or `/slide[5]/group[1]`. Removing a group removes
all its members. Other frames that share an image keep their copy.
If an animation still targets a member, remove the animation in
PowerPoint before removing the drawing.

Within a paragraph of a top-level PPT shape, add a `linebreak` (also
`br`) for a soft line break. Place it at the start or end, or before or
after a run or another break in the same paragraph. Runs and breaks
have separate positions. For example, removing
`/slide[1]/shape[1]/paragraph[1]/run[2]` keeps the first break, which
you can remove separately at `/slide[1]/shape[1]/paragraph[1]/linebreak[1]`.

In a binary PPT file, set `zorder` with other properties of one drawing.
Position 1 is at the back (the bottom of PowerPoint’s Selection Pane).
All drawing types count together. A group counts once on the slide, and
its members have their own order. For example, to send a text box to the
back of its group and rename it, use

```sh
litchi set deck.ppt '/slide[1]/group[1]/shape[2]' --prop zorder=1 --prop name=Backdrop
```

At `/`, one `set` can change document properties and presentation settings
together. For example, use `title=Briefing` and `print.what=notes`.
When print settings are absent, PowerPoint defaults to color slides,
includes hidden slides, fits the paper and leaves frames off. Supply
any subset of `print.what`, `print.colorMode`, `print.hiddenSlides`,
`print.scaleToFitPaper` and `print.frameSlides` to override those defaults.
PPT dumps preserve these print settings.

To add a table to a binary PPT slide, use `table` under `/slide[1]`.
For example, `data=Item,Total;Tea,12` creates two rows and two columns.
Separate cells with commas and rows with semicolons. Use `rows` and
`columns` (also `cols`) to leave room for more cells. With no data or
dimensions the grid is three by three. Each axis supports up to
1,000 entries within the slide anchor range. Cell text is trimmed.

PPT starts the table at the slide’s top left with 100 pt columns and
40 pt rows. PPTX starts it 1.27 cm from the left and 126 pt from the top,
with a total width of 22.86 cm and 29.2 pt rows. If you give two rows
of data and specify `rows=1`, PPT rejects the edit and PPTX expands the
grid. The same rule applies to columns. PPTX accepts `name`, `zorder` and
`border.*` when adding a table. In PPT, you can set `name` and `zorder` together
after insertion. New PPT cells are transparent and have no borders.
In PPT, `border.*` can restyle existing divider lines only.
A cell with a picture fill reports `fill=image`. In a table directly on
the slide, use `fill=none` to remove the picture. Inserting or removing
rows or columns keeps the pictures in surviving cells.

Position the table with `x` and `y`. Set `colWidths=2in,1in` and
`rowHeights=40pt,48pt` for individual sizes, or `rowHeight=40pt` for
equal rows. An overall `width` or `height` divides that dimension evenly.
Choose one sizing method per axis. PPT dumps restore plain tables before
pictures and merged tables afterward. This can change the order of
overlapping tables. A warning identifies omissions, including tables
with literal commas or semicolons in their cells. A connector attached
to a drawing prevents merge replay on that slide. A free connector
leaves merges intact.

In a native PPT table, inserting a row or column inside a merged cell
extends it. A new row takes the following row’s height and
a new column shares the existing table width unless you give a size.
A new row copies horizontal merges from the following row, or the last
row when appending. A new column copies vertical merges in the same
way. New cells inherit the formatting of the neighboring cell’s final
paragraph mark. Only visible cells can take seed text. With `--unsupported warn`, a
covered `c2` leaves the other seeds intact. If any cell in a new column
is covered, the whole `text` assignment is skipped.

Removing a row or column shortens a merge. Deleting the row or column
that holds its first cell clears its text and resets the exposed cell’s
formatting. These edits also work on tables saved by PowerPoint with a
second copy of the grid. Remove rotations and flips from the table
and its cells before editing the grid.

To edit a table in a group, include the group in the path, for example
`/slide[1]/group[1]/table[1]/col[2]`. Row and column sizes are measured
on the slide. You can insert and remove rows and columns, merge and split
cells, and resize the table while it is grouped. PowerPoint can turn a
grouped table into a picture when saving as PPT.

To edit one run in a cell, append `/paragraph[1]/run[1]` to the cell path.
For example, this changes the text and size of the first run without
changing the next run.

```sh
litchi set deck.ppt '/slide[1]/group[1]/table[1]/tr[1]/tc[1]/paragraph[1]/run[1]' --prop text=Tea --prop size=19pt
```

Omit `/group[1]` for a table directly on the slide. Choose the first cell
of a merge. In a group, PowerPoint keeps the old table size and may shrink
all of its text when a row needs more lines. If a grouped table holds two
copies with different run boundaries, edit the text in PowerPoint. Ungroup
before editing a whole cell. Dumps preserve plain table text and omit
individual run formatting. To select runs in cells, name the table, row or
cell, as in `table run`. A plain `run` selects only the runs in shapes.

To merge cells in a PPT table, set `rowspan` and `colspan` on the
top-left cell, for example `/slide[1]/table[1]/tr[1]/tc[1]`. Nonempty
cells become successive paragraphs in row order. Set either span back
to `1` to split along the existing grid lines on that axis. The first
cell keeps the text. Set spans separately from text and formatting.
If merges hide a whole row or column boundary, split them before
formatting cells. You can still edit text and sizes without splitting.
While a boundary is hidden, PowerPoint may shrink text throughout the
table if an edited cell needs more room.

Setting `height` on the whole table scales the row heights proportionally.
PowerPoint keeps each row tall enough for its text.
To resize one row, set `height` on `/slide[1]/table[1]/tr[2]`. To resize
one column, set `width` on `/slide[1]/table[1]/col[2]`. Other rows and
columns keep their sizes.

On a PowerPoint 97 or later binary slide, `transition=cut` selects a
plain Cut, including on a slide that used Cut Through Black.
Set `transitionSpeed` to `slow`,
`medium` or `fast` even without a visual effect. Set `advanceTime` in
milliseconds and use `advanceClick` to control manual advance. These
settings can share one edit. For example, `transition=none`,
`transitionSpeed=fast` and `advanceTime=3250` remove the effect and
advance after 3.25 seconds. A PPT dump restores this timing on the slide
addition when there is no effect.

Text shapes and
paragraphs accept `bold`, `italic`, `underline`, `color` and whole-point
`size`. Top-level drawing frames with a native anchor accept `x`, `y`,
`width` and `height`.

PowerPoint 95 and 4.0 presentations expose their slides, text-bearing shapes
and notes through these paths. Shape ordinals follow the stored text objects.
These versions support read-only navigation.

LibreOffice Impress does not display ODP cell diagonals (`border.tl2br` and `border.tr2bl`) and removes them when saving.

## Embedded files in binary PPT

Add an `ole` directly to a slide. Supply a local file or base64 data URI
in `src` (also `path`). Word, Excel and PowerPoint files use the program
detected from the file, even if the name or `progId` suggests another type. For other
compound objects with a registered class, supply the server's `progId`
with `src`. Ordinary files use Windows Package.

```sh
litchi add deck.ppt "/slide[1]" --type ole --prop src=sales.xlsx --prop name=Sales --prop preview=sales.png --prop width=10cm --prop height=6cm
litchi get deck.ppt "/slide[1]/ole[1]" --save copy.xlsx
litchi set deck.ppt "/slide[1]/ole[1]" --prop src=summary.docx --prop preview=summary.png
litchi remove deck.ppt "/slide[1]/ole[1]"
```

A new object defaults to a one-inch square with a page icon. Use `x`,
`y`, `width`, `height`, `name` and `alt` for the frame. A `preview` can
be a PNG, JPEG, BMP, TIFF, EMF or WMF. Replacing only the file keeps the old preview.
Use `query` with `ole` to find frames and see their programs. A dump can
refer to an earlier object with `ppt:/slide[1]/ole[1]` to reuse its file
or preview. It warns about objects and previews it cannot restore.

Removing or replacing the last reference to an attachment clears its file
data from earlier saves. A preview can still show the old contents.
Supply a new `preview` when you change the file.

## Embedded files in PPTX

Add an `ole` to a slide with a local file path or a base64 `data:` URI in
`src` (also `path`). Word, Excel and PowerPoint files keep their native
format, including older binary files, macro-enabled files and templates.
For a renamed Office Open XML file, the main part identifies the program
and file type. The frame keeps the original file name unless you set `name`.
Other files, including ZIP archives and OpenDocument files, go inside an
OLE Package with their file name. Supply a `preview` image for the slide
or keep the neutral page icon. The file, preview and other properties
share the default 16 MiB staging limit. A Package also needs space for its
compound-file wrapper.

```sh
litchi add deck.pptx "/slide[1]" --type ole --prop src=sales.xlsx --prop name=Sales --prop preview=sales.png --prop x=2cm --prop y=3cm --prop width=10cm --prop height=6cm
litchi get deck.pptx "/slide[1]/ole[1]"
litchi set deck.pptx "/slide[1]/ole[1]" --prop src=summary.docx
```

Changing the file updates the program and replaces the old preview. Use
`progId` to specify a program explicitly. For a data URI without a useful
media type, `embedExt`, `contentType` and `oleKind` (`package` or `object`)
describe the part on insertion. For a ZIP archive, `oleKind=package`
stores the archive directly. PowerPoint uses a `package` relationship for
an Office ZIP package and `oleObject` for a compound file, including a
password-protected workbook with an `.xlsx` extension. The stored bytes
determine the relationship even when `oleKind` suggests another type.
Reads show `objectType`, `progId`,
`relId`, `contentType` and `fileSize` in bytes. Pass `relId` to the PPTX
slide's `embedded_part` method to read or export the embedded part.
Litchi never activates the program or follows external object links.
Removing the frame keeps parts still used by other drawings.

## 3D models in PPTX

Add a `model3d` to a slide with a local binary glTF 2.0 file or a base64
data URI in `src` (alias `path`). Use a self-contained GLB with an embedded
binary buffer. External buffers and images must be packed into the GLB
before adding it. Supply a `preview` image for viewers
without 3D support. A new model defaults to a plain placeholder image
and a centered 10 cm square. Adding a model or replacing its source fits
the default scene to the frame using the bounds of its mesh positions
and node transforms. If the bounds are missing, export the GLB again
with minimum and maximum values for each position accessor.

Use triangle surfaces. PowerPoint can leave points, lines and surfaces
seen edge-on invisible. Rotate a flat model to face the camera. If the
origin is far from the mesh, recenter the mesh before export. Export
without Draco, meshopt compression or mesh quantisation to avoid problems
when PowerPoint saves a PDF. Positions, normals and tangents need floating-point
values. Texture coordinates can also use unsigned bytes or unsigned shorts.
For WebP or KTX2 textures, include a PNG or JPEG fallback in each texture's
`source` field. This also applies to diffuse and specular glossiness maps.
Litchi checks image signatures for the textures PowerPoint uses. It does
not decode the entire image.

For skinned models, the frame encloses the mesh bounds transformed by each
joint. Strong bends or distant unused joints can leave extra space around
the model. Export inverse bind matrices as dense arrays.

```sh
litchi add deck.pptx "/slide[1]" --type model3d --prop src=triangle.glb --prop preview=triangle.png --prop name=Triangle --prop width=8cm --prop height=6cm
litchi set deck.pptx "/slide[1]/model3d[1]" --prop x=2cm --prop y=1cm --prop rotation=30,45,0
litchi query deck.pptx model3d
litchi remove deck.pptx "/slide[1]/model3d[1]"
```

`rotation` sets the X, Y and Z angles in degrees. Omitted trailing angles
become zero. Use `rotx`, `roty` or `rotz` to change individual axes.
When changing the model or its orientation, supply a matching `preview`
to update the picture. Litchi keeps the existing image if you omit it.

Changing `width` or `height` scales the view with the shorter side of the
frame, keeping the model's zoom. `get` shows the viewport size as
`viewportSz`. A dump uses this property on `add` to restore a custom zoom.

Set `alt` to describe the model and its preview for screen readers.
`get` and `query` show the frame, rotation and alternative text. Ungroup
models in PowerPoint to address them individually. The fallback occupies
a `picture` position. Edit the model through its `model3d` path to keep
both representations together. A dump includes the embedded media for
replay and warns when a model cannot be restored. Replay rebuilds the
camera, lighting, scale and offset. A warning identifies slides whose
scene settings may change.

## Slide zooms in PPTX

A slide zoom links a frame on one slide to another slide. Add a `zoom`
(also `slidezoom` or `slide-zoom`) under a slide. Set `target` (alias
`slide`) to the destination's one-based slide number. The target follows
the slide when the deck is reordered.

```rust
fn main() -> litchi::Result<()> {
    use litchi::{ElementKind, FileFormat, NewNode, keys};
    let mut deck = litchi::create(FileFormat::Pptx)?;
    for _ in 0..2 {
        let slide = NewNode::new(ElementKind::Slide).prop(keys::slide::LAYOUT, "Blank");
        deck = deck.add("/", slide)?.file;
    }
    let zoom = NewNode::new(ElementKind::Zoom)
        .prop(keys::zoom::TARGET, 2)
        .prop(keys::zoom::RETURN_TO_PARENT, true);
    let deck = deck.add("/slide[1]", zoom)?.file;
    let frame = deck.get("/slide[1]/zoom[1]")?;
    println!("{}", frame.view().path());
    Ok(())
}
```

The default frame measures 8 cm × 4.5 cm and is centered on the slide.
Set `name`, `x`, `y`, `width` and `height` to customize it.
`returnToParent` controls the return to the source slide. `transitionDur`
sets the transition time in milliseconds and defaults to 1000.
New frames use a plain light-gray preview and a linked picture for older
viewers. Changing the destination replaces the old slide preview with the
same neutral picture. An image marked as a custom cover stays in place.

PowerPoint stores each zoom and its fallback together in one block. You can
edit zooms, change the stacking order, and add, change, move and remove other
drawings beside them.

Query `zoom` to list frames. The read-only `type` identifies `slide`,
`section` and `summary` zooms. Only slide zooms can be edited, removed
or recreated by a dump. A replay creates a new preview.

Moving or swapping slides keeps numbered show and print ranges at the
same positions. Custom shows keep their slide identities and order.
Moving a slide across sections updates its membership.

Slide removal resolves both absolute and relative package paths.
When you remove a slide, jumps to it on other slides, layouts, masters
and notes pages follow the slide that takes its place. If you remove the last slide, those jumps become inactive. A slide
zoom targeting the deleted slide leaves with its fallback picture.
Section and summary zooms keep their section, and their fallback links
follow its new first slide. Empty sections and custom shows keep their
names. The command reports affected links, zooms, sections and shows.

## Equations in PPTX

With the `equation` feature, add Office Math to a slide to create a text
box, or to an ordinary shape to append it to existing text. On a slide,
`x`, `y`, `width` and `height` place the box and `size` sets the font size.
An equation appended to an existing shape uses that shape's settings.
Changing the position or dimensions of an equation moves or resizes its
entire drawing. The drawing's `id` is read-only. A placeholder that gets
its position from the layout refuses a new one.

```rust
fn main() -> litchi::Result<()> {
    use litchi::{ElementKind, NewNode, keys};
    let file = litchi::open("../../test-data/microsoft-office/powerpoint/powerpoint-fonts-math-handout.pptx")?;
    let added = file.add(
        "/slide[1]",
        NewNode::new(ElementKind::Equation).prop(keys::equation::LATEX, r"\frac{a}{b}"),
    )?;
    let equation = added.file.get(&added.path)?;
    println!("{}", equation.view().path());
    Ok(())
}
```

Use `query("equation")` to find equations, including those in shape text.
A slide path such as `/slide[1]/equation[1]` counts Office Math first,
then OLE objects. A shape path counts only its own Office Math equations.
Replacing the content accepts `latex`, `formula` or `omml`. Removing an
equation leaves other text in the shape intact.

## Drawing order and connections in PPTX

When adding a text box, shape, picture, table, chart or connector to a
slide, group, slide master or slide layout, use `--index`, `--before` or `--after` to choose its place. The index starts
at zero at the back and counts all drawings together. A group counts once.
The anchor must have the same parent as the new drawing. Omit placement
to append at the front. Use only one placement option and leave out `zorder`
when you supply one.

```sh
litchi add deck.pptx '/slide[1]' --type textbox --prop text=Caption --prop width=4cm --prop height=1cm --after '/slide[1]/picture[1]'
```

Use `zorder=1` or `back` to put a drawing behind its siblings. Use `front`
to bring it above them, or `forward` and `backward` to move one position.
The count includes shapes, text boxes, pictures, connectors, tables, charts
and groups. The named extremes also pass ink, which has no numbered
position. Group members move within their own group. Set `keepAspect=true`
with a group's width or height to scale the other dimension proportionally.
Supplying both dimensions sets the exact size. Child font sizes stay the
same, so text can wrap when the group shrinks.

Paths follow document order. Moving `/slide[1]/shape[2]` to the back makes
it `/slide[1]/shape[1]`. Each batch item uses the order left by the previous
item. The drawing's read-only `id` stays the same. A dump emits the shapes
it can recreate in drawing order.

PPTX dumps match layouts by name and then by type. A table can keep separate
row heights, merges, cell margins, fills, borders and formatted text. Cell
text may include commas, semicolons, outer spaces and line breaks. Nested
groups of shapes and connectors can be rebuilt. A connector uses the paths
of the restored drawings to reconnect its ends. Text boxes can keep different
formatting, links and tooltips on individual runs, including inside a group,
and each paragraph its own alignment, level, list, indents and line spacing.

The dump leaves out hidden drawings and reports them. It also warns when
replay loses a picture mask or outline, the exact bends or the click action
of a connector, a theme color of text or an accessibility title.

A very large dump can exceed what a batch may hold. The text boxes,
placeholders and tables of all slides then come first. Slides with no room
for their other content lose it, and the warnings name what is missing.

In PPTX, use an SVG file or a base64 SVG data URI for a picture's `src`,
a shape or table cell's `image`, or a slide's `background` with the `image:`
prefix. A new SVG includes a transparent PNG for readers without SVG
support. Setting the same SVG again keeps its existing preview. Changing a
picture's `src` to a raster image removes its SVG and keeps the picture's
position, size, crop, alt text and link. When the images would exceed the
replay limit, a PPTX dump keeps the PNG preview and warns that it omitted
the SVG.

A PPTX dump embeds a shared picture once. Later pictures can use a source
such as `src=cid:/slide[1]/picture[1]` to refer to an earlier picture while
keeping their own placement, crop, effects, description and link. The dump
warns when images exceed the shared replay budget. Charts are skipped. The
warning names the first chart and counts the others.

On a connector, set `from` and `to` to drawing paths on the same slide.
Use `fromSide` or `toSide` to choose `top`, `bottom`, `left`, `right` or
`center`. For a specific zero-based connection site, use `fromIdx` or
`toIdx` in place of that side. Use `none` to detach an end. Read the
connections through `startShape`, `startIdx`, `endShape` and `endIdx`.

Changing one end leaves the other end in place, even on a rotated line
or when the other end is free. Without a new index or side, retargeting
keeps the site index if the new drawing has that site. Otherwise it uses
the site facing the other end, or index 0 if the drawing's sites are
unknown. Tables, charts and rectangular pictures use sites 0 to 3 for
top, left, bottom and right. Presets can differ, also for a picture
cropped to a shape. For example, an ellipse uses 0, 2, 4 and 6. The `center` option places the drawn end
at the centre and stores index 0, so an editor can reroute it on a drag.

Litchi resolves sites on common presets and on custom shapes with a
connection list and supported coordinate guides. An unavailable side
returns `unsupported_property`. An unresolved numeric site still updates
the connection but leaves that end of an existing line in place.
On creation, an unresolved numeric site uses a facing edge for missing
bounds. Explicit frame dimensions and flips take precedence.

Removing a drawing leaves attached connectors in place and detaches only
the ends bound to that drawing. Its animations and the effects triggered
by clicking it are removed too. The command reports these changes as
warnings, including the slide and the affected connectors or animations.

PowerPoint shows no text on a connector, so `text` is refused there. Put a
text box beside the line for a label.

## Masters and layouts in PPTX

Remove an unused layout with `litchi remove deck.pptx '/slideMaster[1]/slideLayout[2]'`.
The shorter path `/slideLayout[2]` counts layouts across all masters in order.
Removing `/slideMaster[2]` also removes its layouts. Shared resources stay in
the presentation. If slides still use the master or layout, the error lists
their numbers. Assign those slides another layout first. PowerPoint requires
at least one master.

Use `/slideMaster[1]` as the parent to add a drawing to the first master.
Use `/slideMaster[1]/slideLayout[2]` for its second layout. Remove a drawing
by the path returned from the add. If a placeholder supplies a slide's
title or other content, the error lists the slides that use it. Change
their layout or remove the corresponding slide placeholders first.
Dump replay uses the destination presentation’s masters and layouts. A
warning identifies omitted text frames and drawings on masters and layouts.
For slide placeholders, the dump reports any margins or vertical anchors
that replay would leave out.

```sh
litchi add deck.pptx '/slideMaster[1]' --type textbox --prop text=Draft --prop width=3cm --prop height=1cm --index 0
```

## Groups in PPTX

To group drawings, add a `group` to the slide and name its members in
`shapes`, as paths or as numbers that count the drawings of the slide from
the back, without placeholders:

```sh
litchi add deck.pptx "/slide[1]" --type group --prop "shapes=1,/slide[1]/picture[1]" --prop name=Logo
```

The group needs at least two drawings with the same parent. It takes the
place of the topmost one in the drawing order, its frame is the box around
them, and nothing moves on the slide. Animations and connectors of the
members keep working. Grouping existing drawings excludes placeholders,
tables and drawings with comments. `add` also takes the properties that `set` knows, such as
`rotation`, `zorder` and `link`. Drawings that are now in the group have paths
below it, and the numbers of the drawings after them change.

To add a new drawing directly to a group, use the group as the parent.
Supply coordinates in the group's child coordinate system. The group and
its ancestors resize around the children while the other members keep
their positions. A new connector can attach to siblings in the same group.
PowerPoint draws a table inside a scaled group at the table's own width
and height, so set those dimensions to the size you want on the slide.

```sh
litchi add deck.pptx '/slide[1]/group[1]' --type shape --prop x=1cm --prop y=1cm --prop width=3cm --prop height=2cm --index 0
```

Set `ungroup=true` on a group, and nothing else, to put its members back in
its place. They keep the position, size, rotation and mirroring they had in a
scaled or turned group, and shapes that used the fill of the group get that
fill as their own.

## Connectors in binary PPT

On a PowerPoint 97–2003 slide, add a `connector` with
`from=/slide[1]/shape[1]` and `to=/slide[1]/shape[2]` to join two shapes.
Choose `shape=straight`, `elbow` or `curve`. Use `color`, `lineWidth`,
`lineDash`, `headEnd` and `tailEnd` to style the line.

The default sites face each other. Use `fromSide` and `toSide` for named
edges or `fromIdx` and `toIdx` for zero-based site numbers. Read the stored
IDs and indices through `startShape`, `endShape`, `startIdx` and `endIdx`.
Rectangles, ellipses, diamonds, triangles, donuts and right brackets number
their sites as in PPTX. All other presets, such as stars and trapezoids, take
the four edges of their frame: 0 is the top, 1 the left, 2 the bottom and 3 the right.
A higher number is stored as given: a new connector then ends at the facing edge,
and an existing end stays in place.
Moving or resizing a target updates the attached end. Set `from=none` or
`to=none` to free an end. When adding a line with only one target, supply
`x`, `y`, `width` and `height`. Removing a joined shape drops the connection
rule and leaves the line in place.

## Editing text and tables in ODP and FODP

Use `add`, `move`, `swap` and `remove` on paragraphs and runs. To copy a
paragraph with its formatting, fields and links, use its path as the source
and the shape as the parent. For example, this inserts a copy at the start.

```sh
litchi add deck.odp '/slide[1]/shape[1]' --from '/slide[1]/shape[1]/paragraph[2]' --index 0
```

For a run, use its paragraph as the parent. Use `--before` or `--after` with
a sibling path for relative placement. Moving, swapping or copying a
paragraph keeps its list level, bullet style and numbering restart.
The surrounding paragraphs keep their own levels. ID references stay
with the original when copying. If moved text changes slides, the
command removes its effects from the old slide and reports the change.

When you set a shape’s `text`, separate paragraphs with newlines. In a
list, each line keeps the corresponding paragraph’s level and bullet or
numbering style. Extra lines use the last paragraph’s level and continue
its numbering. An existing manual line break stays within its paragraph
when the line count stays the same.

Setting paragraph or shape text preserves fields, links, tabs, line breaks
and notes outside the changed text. A search can span a field or link.
For example, on a slide showing “Page 1” with an automatic page number,
the first command keeps the number automatic. The second replaces it
with ordinary text and reports the removed field.

```sh
litchi set deck.odp '/slide[1]/shape[1]/paragraph[1]' --find Page --replace Slide
litchi set deck.odp '/slide[1]/shape[1]/paragraph[1]' --find 'Slide 1' --replace Introduction
```

Setting the text of a page number or date run also replaces the field
with ordinary text. To change a hyperlink's label and keep its destination,
set the link run's text. Edit the surrounding runs separately when a text
box contains an embedded drawing or an unrecognized element.

Setting `bold`, `italic` or `color` on a shape, paragraph or run applies
to nested spans too. Other formatting stays with each span. In an empty
text box, setting character formatting creates an empty paragraph.

In an existing table such as `/slide[1]/table[1]`, add a blank `tr` or
`col`, then set the cells. Add a `tc` with optional `text` under a row
such as `/slide[1]/table[1]/tr[1]`. Cell insertion shifts the following
cells right and adds a blank cell at the end of every other row. Removing
a cell shifts its neighbours left and pads the row with a blank cell.
Move or swap rows and columns within the table and cells within a row.

Inserting a row or column through a merge extends it. Removing a line
shrinks the merge and keeps its content when the next covered cell can
take it. Choose another position if a move would split a merge. Expand
repeated rows and cells before editing the grid.

Internal links and custom shows follow renamed slides. When you remove
a target, the command reports links it clears, connector ends it detaches,
animations it removes and changes to the slide show. Check the result in
your presentation program. Dumps still omit tables and other unsupported
slide content.

## Replaying ODP and FODP slides

`File::dump` keeps the slide layout name, supported transition preset,
speaker notes and slide comments. It restores text placeholder roles on
the original drawings. For example, set `placeholderType` to `title`,
`subtitle` or `outline` on `/slide[1]/shape[1]`. The alias `body` selects
`outline`. Setting `layout` on a slide changes its layout reference without
moving the frames. Use `blank` to clear the reference. Replay creates an
empty named layout when the destination lacks it. A dump does not copy
master pages or the original layout definitions. Replay keeps the
destination’s slide size. A frame from a larger slide can fall outside
the visible page.

Speaker notes are at `/slide[1]/notes`. Replay keeps paragraph breaks and
writable paragraph and run formatting. A comment needs an author. Replay
keeps its text, author, initials, valid date and position. PowerPoint 2024
ignores ODP comments and drops them on save. Check the dump warnings for
omitted formatting, unsupported roles and content beyond replay limits.

## Reading ODP charts

Use `get` on a path such as `/slide[1]/chart[1]` or `query` for `chart`.
For an embedded chart, `chartType` uses the same names as in ODT, including
`column` for vertical bars, `bar` for horizontal bars, `pie` and `doughnut`.
Each series keeps its own ODF class in `chartType`.

## Accessible text in ODP and FODP

Set `title` and `description` on a shape, group, connector, chart or embedded
object. For example, a button at `/slide[1]/shape[1]` can display “Next” and
have the description “Go to the sales forecast”. PowerPoint may store a
chart as an embedded object at a path such as `/slide[2]/ole[1]`. The
labels belong to the frame, so changing them leaves the chart data intact.

A shape’s read-only `alt` shows its title and falls back to its description.
On pictures, set `title` and use `alt` for the description. Replay restores
labels on shapes, connectors, pictures and groups, including members of
nested groups it can recreate.

Replacing a shape’s visible `text` uses the first run’s character style for
each new line. Set a property such as `size` in the same command to override
it. To keep several different styles, edit individual runs instead.

## Shape fills in ODP and FODP

Choose one paint for a shape such as `/slide[1]/shape[2]`. Use `fill=none`
to remove the paint or `fill=#4472C4` for a solid color. Set `opacity` to a
fraction or a percentage. The alpha in `fill=#FF000080` or `fill=80FF0000`
also sets the opacity.

- `gradient=linear;FF0000;0000FF;45` uses two opaque colors and a clockwise
  angle in degrees. The short form `fill=red-blue-45` also works.
  The other geometries are `axial`, `radial`, `ellipsoid`, `square` and
  `rectangular`. Append `;border=10` for a ten percent border.
  For centered gradients, use `;cx=25;cy=75` to move the center.
  For example, `gradient=radial;FFFFFF;4472C4;0;cx=25;cy=75` places it a
  quarter of the way across the shape. Radial gradients have no rotation.
  For `radial`, `ellipsoid`, `square` and `rectangular`, the semicolon form
  gives the edge color first and the center color second. The short forms
  `radial:FF0000-0000FF` and `path:FF0000-0000FF` start at the focus instead,
  with red at the center and blue at the edge. Add `-tl`, `-tr`, `-bl` or `-br`
  to place the focus at a corner.
  New ODP and FODP files use degrees. PowerPoint interprets the number as
  tenths of a degree, so it can draw the gradient at a different angle.
  Litchi reads unitless angles and writes new angles in tenths of a degree
  for PowerPoint files and for files with no ODF version or one before 1.2.
  For ODF 1.2, the same rule applies when the generator identifies an
  OpenOffice or StarOffice build or a LibreOffice version before 7.0.
  Otherwise, unitless angles mean degrees. Explicit units take precedence.
  Impress displays the gradient border and opacity. PowerPoint can discard
  both, display ellipsoids as circles and squares as rectangles.
- `pattern=diagCross:4472C4:FFFFFF` draws a hatch over a white background.
  Use `none` for a transparent background. Supported patterns are `horz`,
  `vert`, `cross`, `upDiag`, `dnDiag`, `diagCross`, `narHorz`, `narVert`,
  `wdUpDiag` and `wdDnDiag`. Impress displays these hatches. PowerPoint
  can drop them when saving. A dump warns about custom hatches.
- In a packaged ODP file, `image` accepts a PNG, JPEG or GIF path or data URI.
  Reading an image fill returns `true`. Setting `image=true` keeps that image.
  `fillRect=10000,0,10000,30000` insets the left and right edges by ten
  percent and the bottom by thirty percent. Impress accepts whole percentage
  sizes with either equal insets or one zero inset on each axis.
  `fillRect=0,0,0,0` stretches the image across the shape. PowerPoint
  can tile the image instead of preserving insets.

Named paints need an `office:styles` section. A dump includes solid
colors, two-color gradients and hatches. It warns about omitted picture fills.

## Outlines and connectors in ODP and FODP

Use `line` (also accepted as `lineColor`) for an RGB color or `none`.
For example, add a shape with `width=6cm`, `height=2cm`, `line=#2468AC`,
`lineWidth=2pt` and `lineDash=dashDot`. The same properties work on
existing shapes and pictures. Set `lineOpacity` from 0 to 1,
`lineCap` to `flat`, `round` or `square`, and `lineJoin` to `round`,
`bevel` or `miter`.

`lineDash` accepts `solid`, `dot`, `dash`, `lgDash`, `dashDot`,
`lgDashDot`, `lgDashDotDot`, `sysDash`, `sysDot`, `sysDashDot`
and `sysDashDotDot`. Use `headEnd` and `tailEnd` for `triangle`,
`stealth`, `diamond`, `oval`, `arrow` or `none`. Impress displays markers
on open paths. It stores the settings on closed shapes and picture
frames without drawing arrowheads.

A new shape or picture line color is opaque unless you also set
`lineOpacity` or give the color an alpha. Connectors use `color` for the
stroke and retain its opacity when recolored. Shapes and connectors accept
a combined color, width and dash, for example `color=#2468AC:2pt:dash`
on a connector.

On a shape or connector, set `headEndWidth` and `tailEndWidth` to lengths
such as `8pt` to size the markers. The default width is three times the
line width. For a custom dash use `lineDashPattern=600%,150%,100%,150%`.
Each pair specifies a dash and a gap as whole percentages of the line
width. To keep the lengths fixed as the line gets wider, specify all
lengths in inches, as in `lineDashPattern=0.25in,0.1in`.
Use up to 32 pairs with a common gap and up to two consecutive
runs of equal dashes. Set `lineDash=solid` to clear the pattern.

To join shapes, set `from` and `to` to their paths on the same slide.
Use `shape=straight`, `elbow` or `curve`. Choose an edge with `fromSide`
or `toSide` using `top`, `left`, `bottom` or `right`, or supply its index
with `fromIdx` or `toIdx` (0 through 3 in that order).

PowerPoint can replace different marker shapes with the same arrowhead
and drop the marker widths when saving as ODP. It converts relative dashes
to fixed lengths.

Named dashes and markers need an `office:styles` section. A document
without it can still use `lineDash=solid` or clear a marker with `none`.

## Grouping and stacking in ODP and FODP

When adding a shape, picture, connector or group, use `--index`, `--before`
or `--after` to choose its drawing order. Index zero is the back of the
slide. Count all top-level drawings together, including tables. For example,
`--before '/slide[1]/picture[2]'` places the new drawing immediately behind
the second picture. The anchor must be a top-level drawing on the same
slide. If you also give a shape or connector a `zorder` value, it must
select the same position.

A drawing added beside a linked drawing stays outside its hyperlink. When
several drawings share one hyperlink, insert before the first or after the
last. A position between them would split the link.

Add a `group` under a slide with `shapes=1,3` to group the first and third
drawings. You can also give a comma-separated list of drawing paths.
By default the group replaces the last member in drawing order. An explicit
index counts the drawings left after removing the members. A relative
position marks a gap in the original order, even if its anchor joins the
group. Members keep their relative order. Address a member
with a path such as `/slide[1]/group[1]/shape[1]`. Set `ungroup=true`
on its own to dissolve a plain group. Grouping refuses drawings wrapped
in hyperlinks because PowerPoint drops those members. A group with its
own title, description, listener or glue point cannot be dissolved safely.
A dump can recreate groups of text boxes, connectors and pictures. It warns
when the group has extra content it cannot restore. A transform on the
group itself can prevent replay of the group.

To reorder existing drawings, set `zorder` on shapes and connectors or
move a drawing before or after another drawing on the slide.

Removing a drawing or slide from an ODP file also removes its embedded
documents, preview images, pictures and media when the last reference goes
away. A preview and its document can be shared independently. Resources
stay in the file when their ownership is uncertain.

## Rotation and mirroring in ODP and FODP

Set `rotation` in degrees clockwise on a shape or picture. `x`, `y`,
`width` and `height` describe the box before the turn, which keeps its center,
as in PowerPoint. A turned object can be moved and resized with the same four
properties. `rotation=0` removes the turn.

`flipH=true` and `flipV=true` mirror pictures and custom shapes. ODF has no
mirror for text boxes, rectangles and other basic shapes, so `true` is refused
as unsupported there. An object that is skewed or has no fixed size keeps
its transform, and a new rotation is refused.

## Pictures in ODP and FODP

Add a `picture` to a slide with `src` set to a PNG, JPEG or GIF file path or
base64 data URI. Without a size, the picture uses its pixel dimensions and
resolution (96 dpi if unspecified). Supplying only `width` or `height` keeps
its aspect ratio.

A dump embeds supported pictures with their crop within the replay limits. Repeated uses
share the first copy. For example, `src=odf:Pictures/image1.png` refers to
an image already embedded in the destination ODP. Keep the picture commands
in order when replaying the dump. Linked files are never fetched. A dump
warns about omitted pictures, charts, audio and video.

Use source-image lengths for `crop`, for example `1cm,2mm,0cm,2mm` for the
left, top, right and bottom edges. A single length applies to every edge.
Two lengths specify vertical and horizontal cropping. You can also set
`cropLeft`, `cropTop`, `cropRight` and `cropBottom` separately.

## PPTX shape fills and effects

Use these properties when adding a shape or editing one at a path such as
`/slide[1]/shape[2]`. Colors in gradients, patterns, shadows and glows can
be RGB hex values such as `4472C4`, color names or theme slots such as
`accent1`. A leading `#` is optional on six-digit hex values.

Eight digits are `RRGGBBAA` after a `#` and `AARRGGBB` without one:
`fill=#FF000080` and `fill=80FF0000` are both red at 50 percent opacity.
Fills, outlines, text, highlights, cell borders, shadows and glows keep this
opacity. When such a color comes with a different `opacity` or `lineOpacity`,
that property is refused as unsupported. Gradient stops and pattern colors
must be opaque.

A gradient such as `FF0000-0000FF-45` also works as the `fill` of a shape.
A cell `fill`, and `headerFill` and `bodyFill` when adding a table, take two
colors and an angle.

| Property | Example | Meaning and defaults |
| --- | --- | --- |
| `opacity`, `lineOpacity` | `fill=4472C4` with `opacity=0.6` | A fraction from 0 (transparent) to 1 (opaque). The shape or outline needs a direct color, supplied in the same edit or already present. Applies to all stops or both pattern colors. |
| `gradient`, `lineGradient` | `linear;FF0000;0000FF;135` | Linear gradients only. Use 2 to 256 evenly spaced colors and a clockwise angle in whole degrees. The short form `red-blue` defaults to 0 degrees. In `red-blue-45` the last number is the angle. Three bare hex digits are a color, so use the explicit form for a three-digit angle. |
| `pattern` | `diagBrick:4472C4:FFFFFF` | DrawingML preset, foreground and background. The default foreground is black and background is white. |
| `shadow`, `innerShadow` | `000000-4-45-3-40` | Color, blur in points, clockwise angle in degrees, distance in points and opacity in percent. A color alone uses the numbers shown. `true` uses black. |
| `glow` | `4472C4-8-75` | Color, radius in points and opacity in percent. A color alone uses 8 points and 75 percent. `true` uses the example color. |
| `softEdge` | `2pt` | A nonnegative radius. Bare numbers are points. |
| `reflection` | `half` | `tight` (also `true`), `half` and `full` end the fade at 50, 75 and 100 percent. |
| `bevel`, `bevelBottom` | `softRound-6-4` | Preset, width and height in points. A preset alone uses 6 points, and a width alone also sets the height. Some presets are `circle`, `relaxedInset`, `slope`, `angle`, `softRound` and `convex`. |
| `depth` | `12` | Extrusion in points. `0` or `none` removes it. |
| `material` | `metal` | A preset such as `plastic`, `matte`, `metal`, `clear` or `darkEdge`. |
| `lighting` | `threePt` | A light rig such as `threePt`, `balanced`, `soft`, `harsh` or `sunset`. PowerPoint draws bevels, depth and materials only with a light rig, which Litchi does not add for you. |
| `image` | `photo.png` | A path or base64 data URI. The picture replaces the fill and stretches to the shape. Equal pictures share one stored image. Reads return `true`, which keeps the current picture when set. |
| `fillRect`, `srcRect` | `10000,0,10000,0` | Left, top, right and bottom in thousandths of a percent: where the picture lies in the shape, and which part of the picture is used. |

For explicit gradient positions, give each stop a percentage as in
`FF0000@0,00FF00@30,0000FF@100,angle=90deg`. Each fill replaces the previous
fill on the same shape or outline. Use `none` to clear a particular gradient,
pattern or effect. A null assignment removes the direct property, including
an explicit opacity.

Reads describe direct formatting only. Setting an effect creates or updates
the local effect list, which takes precedence over the entire theme effect
list. Clearing a local shadow leaves other local effects alone.
`shadow=none` does not turn off an inherited shadow. By contrast, `fill=none`
explicitly suppresses the fill. When a direct paint or effect cannot be
represented by these properties, `dump` warns once for the affected slide.
A picture fill is one of them.

A `picture` also takes `shadow` and `glow`. A table cell takes `opacity` for
the color or gradient it is filled with, `bevel`, and `image`.

## PPTX text fills, outlines and warps

Set these on a shape or run. A paragraph or table cell takes the outline and
the position. On all but a run they apply to every run inside.

| Property | Example | Meaning |
| --- | --- | --- |
| `textFill` | `FF0000-0000FF-45` | A color, a linear gradient in either form of a shape gradient, or `none` for hollow text. |
| `textOutline` | `0.5pt:FF0000` | Width and color, or one of them. Set `textOutline.width` and `textOutline.color` to change one alone. |
| `superscript`, `subscript` | `true` | Raise or lower the text. `baseline` takes an exact percentage. |
| `textWarp` | `wave1` | A WordArt preset for the text of a shape, with or without the `text` prefix. |

Speaker notes at `/slide[1]/notes` take `text`, `direction` (`ltr` or `rtl`)
and `lang`, which apply to all of the notes. Read them back on the paragraphs
and runs of the notes, such as `/slide[1]/notes/paragraph[1]`.

## Audio and video in PPT

Use `add` on a slide with `audio`, `video` or `media`. The last takes its kind
from the file. Supply `src` (also `path`), an optional `poster` image and the
usual `name`, `alt`, `x`, `y`, `width` and `height`. The poster defaults to
4 by 3 inches, 1 inch from the top and left. Omit `name` for a name such as
`Audio 1` or `Video 2`. Pass `--prop name=` to keep the new clip unnamed.
A dump preserves unnamed clips. PowerPoint can display the file name of a
linked movie even when the frame has a different name. Use `set` on the
same frame to change its source or poster. Keep the same kind of media when
replacing a clip.

A local WAV file or a base64 `data:audio/wav` URI embeds the samples.
PPT stores movies and other sounds such as MP3 and MIDI as links. To link
a WAV too, prefix its path with `link:`. Use a path that PowerPoint can
open on the playback computer. Keep the linked files with the presentation.
Litchi stores the path without opening it. A dump also keeps these links.
Read `mediaType`, `linked` and, for a link, `target` on the media frame.

```sh
litchi add talk.ppt '/slide[1]' --type audio --prop src=intro.wav --prop autoPlay=true
litchi add talk.ppt '/slide[1]' --type video --prop 'src=C:\Movies\tour.mp4' --prop poster=tour.png
litchi set talk.ppt '/slide[1]/audio[1]' --prop volume=60 --prop loop=true --prop stopAfterSlides=3
litchi remove talk.ppt '/slide[1]/video[1]'
```

Set `autoPlay` (also `autoStart`) to start on slide entry or leave it false
to play on click. `loop` repeats the clip, `rewind` returns it to the start
and `hide` requests that the frame be hidden while stopped. With click
playback, PowerPoint keeps the hide setting in the file and reports
the poster as visible through automation. `volume` uses the PPTX scale below.
If PowerPoint is using the slide’s legacy animations, resave the slide in
PowerPoint before setting its volume.
Use `playAcrossSlides=true` to continue across slides, or `stopAfterSlides`
for an explicit count up to 999. Zero stops playback on slide advance.
Use `/slide[1]/media[1]` for the first clip of either kind. Replacing the
`src` of its `picture` instead converts the frame to an ordinary picture.

When the last use of an embedded sound goes away, Litchi clears its
samples from the saved presentation. Adding or replacing clips also
reclaims space used by samples in earlier saves. Poster images can remain
in the picture store. Removing a link leaves the external file alone.

## Audio and video in PPTX

Add a `video` or `audio` to a slide with `src` and a `poster` image. Set its
playback then or later, at a path such as `/slide[1]/video[1]`.

| Property | Example | Meaning |
| --- | --- | --- |
| `volume` | `80` | Percent from 0 to 100. When a clip is added, a value above 0 and up to 1 is a fraction as in OfficeCLI: `0.8` and `1` give 80 and 100 percent. A later `set` reads the same numbers as percent. |
| `autoPlay` | `true` | Start with the slide, along with its first automatic animation or before its first click. |
| `loop` | `true` | Repeat until stopped. |
| `trimStart`, `trimEnd` | `1.5s` | The time to skip at each end. A plain number is milliseconds, and `00:00:01.500` also works. `0` removes the trim. |

Turning `autoPlay` off leaves the clip to be started by clicking it. The other
animations of the slide keep their order. Removing the clip removes its
playback as well.

## Chart text and fills

On a PPTX chart such as `/slide[1]/chart[1]`, set `title.font`, `title.size`
(for example `18pt`), `title.color`, `title.bold` and `title.overlay` to format
an existing title. Use `legendFont=11:333333:Arial` for the legend and
`labelfont=10:333333:true:Arial` for data labels. To change one label setting,
use `labelFont.size`, `labelFont.color`, `labelFont.bold` or `labelFont.name`.
Setting a font leaves the labels' visibility unchanged. The chart reports
`title.bold` and `labelFont.bold` only when true. In `legendFont`, RGB colors
use six hexadecimal digits without a leading `#`.

Use `chartFill` (also `chartareafill`) and `plotFill` for the backgrounds.
Both accept a color, a gradient such as `4472C4-A5C8FF:90`, or `none`.
The angle is in degrees. For outlines, `chartborder` and `plotborder` take
`none` or a color with optional width in points and dash, such as
`333333:0.5:dash`. Set `roundedCorners` for the outer frame and `style`
to a built-in style from 1 to 48 or `none`.

Use `areafill` for a common series fill, `gradient` for a common series
gradient, or `gradients` for a semicolon-separated list in series order.
Only paired entries change. On 3D charts, `view3d.rotateX` and
`view3d.rotateY` are degrees and `view3d.perspective` is in half degrees.

These settings also work on classic charts in DOCX, XLSX and XLSB.
DOCX, XLSX and PPTX accept them when adding charts as well.

## Chart series

A PowerPoint chart at `/slide[1]/chart[1]` uses the same series properties as
a Word chart at `/body/p[1]/chart[1]` or an Excel chart at `/Sheet1/chart[1]`.
Set `series2=Sales:4,6,5` on the chart to replace a name and values, or set
`marker=circle:8:4472C4` and `lineWidth=1.5` on its `series[2]` child.
Marker size and line width use points. Set `transparency=30` on the chart
for 30 percent transparency. The series reports `alpha` as 70000.

Append a `series` with `values` to an authored chart. For bubbles, supply
one `bubbleSize` per value on the new series. Use `categories` on the
series to override its category labels.
Excel reads a single row or column of worksheet cells for a bubble size
reference. Word and PowerPoint generate a workbook on `Sheet1` and accept
an explicit size reference only with matching literal sizes in the generated
column, such as `Sheet1!$F$2:$F$4` for three points of the second series.

The properties `nameRef`, `valuesRef`, `categoriesRef` and `bubbleSizeRef`
report worksheet formulas. Direct changes to those formulas are refused.
To override a single series' categories independently of its siblings,
set a comma-separated list on the series. This replaces its reference with
literal labels. In DOCX and PPTX the embedded workbook keeps the original
column. Opening **Edit Data** can therefore show different labels.

Pie and doughnut charts can have a separate fill or outline for each slice.
Those point styles override series transparency and outline settings.

Appending a series or assigning `secondaryAxis` requires a chart that can be
rebuilt without losing formatting. Set `secondaryAxis=2,4` to move the
second and fourth series to the secondary scale. Use `series2` for just the
second series, `true` for the last series or `none` to move every series
back to the primary scale.

## Page sizes and shapes in binary PowerPoint files

Before sharing an edited PPT, see
[Confidential content in DOC, PPT and XLS files](editing.md#confidential-content-in-doc-ppt-and-xls-files).

For PowerPoint 97–2003 files, set `slideSize` on `/` to `standard`, `widescreen`,
`16:10`, `letter`, `a4`, `35mm`, `overhead`, `banner` or `custom`. A resize
leaves shape positions and sizes unchanged. Use `slideWidth` and `slideHeight`
instead of a preset for custom dimensions. Setting `slideSize=custom` alone
keeps the current dimensions. Notes and handouts share `notesWidth` and
`notesHeight`. Each slide or notes dimension must be between 1 and 56 inches.

```rust
use litchi::{keys::presentation as deck, props, tokens::SlideSize, value::Length};

fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ole/ppt/text_shapes.ppt")?;
    let resized = file.set("/", props! {
        deck::SLIDE_SIZE => SlideSize::Widescreen,
        deck::NOTES_WIDTH => Length::from_points(612),
        deck::NOTES_HEIGHT => Length::from_points(792),
    })?;
    assert_eq!(resized.presentation()?.slide_count()?, 1);
    Ok(())
}
```

On an existing text shape, `autoFit=shape` resizes the shape to fit the text
and `autoFit=none` turns that off. These are the two supported modes.
Set an offset shadow on a shape, line or picture with
`shadow=#336699-0-30-5-40` for zero blur, a 30-degree angle, a distance of
5 points and 40 percent opacity. Only zero blur is supported. Use `shadow=none`
to remove it. A color alone can be `RRGGBB`, `#RRGGBBAA`, `AARRGGBB` or a slide
scheme name such as `accent1`. An explicit opacity percentage overrides the alpha byte.

### Shape fills in PPT

Set one fill at a time on a shape such as `/slide[1]/shape[3]`.

- `pattern=diagBrick:FF0000:FFFFFF` uses a preset with opaque foreground
  and background colors. The defaults are black and white. For a custom
  8 by 8 tile, use `pattern=mask=8040201008040201:FF0000:FFFFFF`. The first
  byte is the top row. Its high bit selects the foreground at the left edge.
- `image=photo.png` stretches a picture to the shape. Use `image=tile:photo.png`
  to repeat it. PNG, JPEG, BMP and TIFF sources can be local paths or base64
  data URIs. Reading a picture or texture fill returns `fill=image`. Reapplying
  that value keeps the current picture. Supply `image` to change the source.
- `gradient=FF0000@0,00FF00@25,0000FF@100,angle=45deg` sets a linear
  gradient. Positions must increase from 0 to 100 percent. For even spacing,
  use `gradient=linear;FF0000;00FF00;0000FF;45`. Some applications show
  only the endpoint colors of a binary PowerPoint gradient.

Use `pattern=none`, `image=none` or `gradient=none` to clear that kind of fill.
Earlier image data can remain recoverable after replacement or removal.

## Backgrounds and text in binary PowerPoint files

Set `background` on `/slide[1]` or `/slideMaster[1]` to an RGB color,
`FF0000-0000FF-45`, `pattern:diagCross:336699:FFEECC`, or
`image:photo.png`. An eight-digit color is `#RRGGBBAA` or `AARRGGBB`, as in
PPTX, so `#FF000080` is red at 50 percent opacity. For the other fills and for
six-digit colors, use `background.alpha` with an opacity from 0 to 100.
Set `background.mode` to `stretch` or `tile`. Reading a picture returns
`image`. A slide following its master reports only the local solid
color or `none`, when present. Picture placement and opacity edits use
the visible fill. New tiles use a top-left origin, and changing only the
opacity keeps the origin of the current tiles. LibreOffice may
center tiles when opening a PPT file. Use `none` to follow the master
again on a slide or disable the fill on a master. Setting a local fill
creates a missing slide background rectangle. A master needs an existing
background rectangle.
Earlier content remains recoverable in the incremental save.

Use `name` to rename main or title masters. Without an embedded theme,
`/theme` reports the heading and body fonts shared by the main masters.
For a paragraph alone in its text box, set `tabs=720:center,1in:right`.
Bare numbers are twips. Tab stops share one ruler across the text box.

In a PPT text edit, an animation follows the span between the first and
last surviving characters of its target. A whole-paragraph effect stays
with its paired paragraph, even when all its words change. Emptying the
paragraph removes its effect.

For a few changes, Litchi matches characters in order. Moving a block
can therefore count as deleting it and inserting new text. For larger
edits, Litchi matches identical paragraphs first, then compares the words
of the other paragraphs. Use `find` and `replace` when you know which
occurrences to replace. If an effect loses its target, the edit reports a
warning with the slide number, the shape ID and a short excerpt of the
old text.

## Photo albums in binary PowerPoint files

Set photo album preferences on `/` in a PowerPoint 97–2003 file. This
changes the display settings and leaves the pictures and slide content
intact. A new album defaults to fitting pictures to slides with rectangular
frames, grayscale off and captions off. Omitted fields in an existing album
keep their values. Set `photoAlbum.enabled` to `false` to clear the settings.

```rust
use litchi::{keys::presentation as deck, props, tokens::{FrameShape, PhotoAlbumLayout}};

fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ole/ppt/photo-album.ppt")?;
    let album = file.set("/", props! {
        deck::LAYOUT => PhotoAlbumLayout::TwoPictures,
        deck::FRAME_SHAPE => FrameShape::Oval,
        deck::USE_GRAYSCALE => false,
        deck::HAS_CAPTIONS => true,
    })?;
    let _cleared = album.set("/", props! { deck::ENABLED => false })?;
    Ok(())
}
```

For both PPT and PPTX, `print.colorMode` accepts `clr`, `gray` and `bw`, or
`color`, `grayscale` and `blackAndWhite`. PPT returns the long names and
PPTX returns the short ones.

## PPTX specifics

Set `slideSize` on `/` to `widescreen`, `standard`, `16:10`, `a4`, `a3`,
`letter`, `b4`, `b5`, `35mm`, `overhead`, `banner` or `ledger`. Resizing
changes the canvas and leaves shapes at their original positions and sizes.
For a custom canvas, set `slideWidth` or `slideHeight` or both, using lengths
from 1 to 56 inches or the equivalent in EMUs. An omitted dimension stays
unchanged. A named preset and explicit dimensions conflict. Setting
`slideSize=custom` alone keeps both dimensions.

The root reports `defaultFont` from the first slide master's body font.
Set `rtl=true` to get `direction=rtl`. The direction is absent for
left-to-right decks. Set `firstSlideNum` from 0 through 9999. The root
omits the default value of 1.
`removePersonalInfo=true` asks the host application to remove personal
information on save. The edit itself leaves existing metadata intact.

Use `print.what=handouts4` for four slides per page or `print.what=notes`
for notes pages.
Slideshow settings include `show.loop`, `show.narration`, `show.animation`
and `show.useTimings`.

Use `advanceTime=5000` on `/slide[1]` to advance after five seconds.
The delay is an integer from 0 through 2147483647 milliseconds.
Set `advanceTime=none` to clear it and `advanceClick=false` to disable
advancing by click. The transition and its timing share the slide path.
Set a new effect and its timing together if you want to change both.
A timing change updates the transition's compatibility fallback too.
Litchi refuses timing changes when a transition contains a sound or
extension data it cannot preserve. With `--unsupported warn`, a skipped
timing or background setting still allows other edits such as a rename.

Read `transitionSpeed` on the slide for the stored speed token (`fast`,
`med` or `slow`) and `transitionDuration` for a duration in whole
milliseconds. A Morph transition also reports `morphMode` as `byObject`,
`byWord` or `byChar`. These keys are read-only. Set them through
`transition`, for example `transition=morph-byword-slow-1250`.

Set `background` on a slide, `/slidelayout[1]` or `/slidemaster[1]`.
Use a color such as `#4466AA`, `#4466AA80` or `accent1`, a linear gradient
such as `FF0000-0000FF-45`, or `image:` followed by a local file path
or a base64 data URI. Use `none` to remove the local background and
inherit again. Reads report the local paint. An explicit empty fill reads
as `noFill`, and an embedded picture reads as `image`. A slide dump skips
either with a warning.

Solid backgrounds read `#FF000080` and `80FF0000` as red at 50 percent
opacity. Background gradient stops must be opaque.
For linear backgrounds, the suffix `;scaled=0` keeps the angle independent
of the slide's aspect ratio. The placeholder color `phClr` cannot supply a
slide background.

Set `background.alpha` from 0 to 100 percent on a solid or image fill.
Use either an eight-digit color or a separate alpha setting. For an image,
use `background.mode=stretch` or `background.mode=tile`. On tiled images,
`background.scale` applies the same percentage from 1 to 500 to both axes.

On `/slide[1]/table[1]`, `border.top`, `border.bottom`, `border.left` and
`border.right` set the outside edges. Use `border.all` to include
the inner dividers. A side named next to it keeps its own value. Seams inside merged cells stay untouched. The values
are the same as for cells, including `1pt solid 004488`, `single;8;004488`
and `none`.

Set `rotation` in clockwise degrees and `flipH` or `flipV` with a boolean.
A picture's `crop` takes percentages in left, top, right, bottom order.
A single value crops all four sides. Two values give the vertical and
horizontal crop. Opposing edges must leave some of the image visible.

On a shape, use `spaceBefore=6pt` for paragraph spacing and
`lineSpacing=1.25x` for a multiple of the line height. A negative
`indent` sets a hanging indent. Shape character settings apply to the
shape's text. Use a run path for script-specific fonts such as
`font.latin` and `font.ea`. Use `font` for a single paragraph's typeface.

Set text, click actions and extended formatting in separate requests on
existing objects. Replacing a paragraph rebuilds its runs, and replacing
a click action can discard custom content nested inside the action.
Set a picture's `name` when adding it.

On a PPTX slide, `mediaType` identifies a `picture`, `audio` or `video`.
Read `contentType` for the MIME type and `fileSize` for the uncompressed
byte count. For a video, `/slide[1]/picture[1]` describes the poster
image and `/slide[1]/video[1]` describes the clip. The `audio` and `media`
paths also describe the clip. Only embedded files have a type and size.

On a slide, slide master or layout, setting text or formatting on a shape
creates its text body if needed. For a line, put a text box beside it.
Set `margin`, `wrap`, `autoFit`, `valign` or `columns` on a placeholder such
as `/slideMaster[1]/shape[1]` or `/slideLayout[1]/placeholder[1]`.
PowerPoint inherits each setting through the layout unless the slide
overrides it. The writable properties show local settings.

Setting character or paragraph formatting on a title or body placeholder
of a slide master also changes the defaults for slides that inherit that
style. Set the formatting on a layout placeholder to limit it to that layout.
A new body setting applies across outline levels. Reapplying the displayed
value preserves level-specific differences such as deeper indentation,
unless the first level explicitly specifies a conflicting value.
Formatting an empty text box sets the paragraph mark for future text.

For a text frame, `margin` takes
one length or four comma-separated lengths in left, top, right, bottom order.
`autoFit=normal` can be combined with `fontScale=80%`.

Edit theme colors and typefaces on `/theme` or use root properties such as
`theme.color.accent1` and `theme.font.major.latin`. Set a table's `style`
to a built-in name such as `medium2` or `medium2-accent1`.

On a table, `colWidths=1in,2in` sets one width per grid column and
`rowHeight=0.6in` gives every row the same height. To preserve the
proportions of the columns or rows, set `width` or `height` on the table.
Choose one sizing method per axis in a single edit. Changing a dimension
updates the frame extent. PowerPoint can expand a row to fit its contents. Use `alt` for the table's alternative
text. A table cell accepts
`textDirection=vertical270` and `baseline=30%` for its text, and a color,
`none` or a linear gradient of two colors such as `FF0000-0000FF-90` as `fill`.
Address a cell as `/slide[1]/table[1]/tr[2]/tc[1]` or, for short,
`/slide[1]/table[1]/cell[2,1]`.

To merge a rectangle, set `colspan` (also `gridSpan`) and `rowspan` on its
top-left cell. For example, `colspan=3` and `rowspan=2` cover six cells.
The same rectangle can be set with `merge.right=2` and `merge.down=2`.
The first counts neighbors to the right and the second counts rows including
the first. Setting one span preserves the other. Set both spans to 1 on any
cell in the rectangle to split it. PowerPoint displays the top-left cell.
Formatting a covered cell changes that visible cell. Reads show its format
except for borders, which describe each physical edge. To replace the
visible text, address the top-left cell directly. Each covered cell
keeps its own text, which is visible again after a split. Inserting a row or
column inside a merge expands it, and removing one shrinks it. Merges
cannot overlap. To change a merged border, set it on the table or split
the merged cell first.

Use `move` to reorder rows or columns within a table. For example,
`litchi move deck.pptx '/slide[1]/table[1]/tr[3]' --index 0` moves the third
row to the top. A horizontal merge travels with its row, and a vertical
merge travels with its column. If the move would separate merged cells,
split them first.

A cell can take replacement text together with its borders, wrapping,
text direction and paragraph spacing. A cell border
such as `border.left=2pt dash FF0000` specifies width, dash and RGB color.
`border.all` sets the four outside edges of the cell. On a table,
`border.horizontal` and `border.vertical` edit both sides of its interior
dividers. Use `border.tl2br` and `border.tr2bl` for cell diagonals. The value
`none` suppresses a border, and a null assignment restores its inherited style.

A PPTX slide's effects are listed in build order at `/slide[N]/animation[K]`.
A shape's effects are also available at `/slide[N]/shape[M]/animation[K]`.
Use `add --type animation` on a shape, picture, chart or shape paragraph
to append an effect. For example, `--prop effect=fade --prop class=exit
--prop trigger=afterPrevious --prop duration=400` makes the object fade
out after the preceding effect. Finite `duration` and `delay` are in
milliseconds. Use `set` or `remove` at the effect path to change or
delete one main-sequence effect. You can also remove an effect triggered
by a click on another shape. Removing the last effect in the sequence
releases its trigger. On a shape, `set` with
`--prop animation=fly-in-left-500-after` replaces its main effects with
one fly-in. Use `--prop animation=none` to clear them. Chart animations
apply to the whole chart. A dump warns when a target or timing sequence
cannot be reproduced.

For a custom motion path, use `--prop class=motion --prop path=custom
--prop 'd=M 0 0 L 0.3 0.1 E'`. A custom path reports the same coordinates
under `d` and `motionPath`. Preset paths report only `motionPath`.
Use one spelling per edit. Dumps use `motionPath` for both.

`/section[N]` exposes
the section name, identifier and slide count. A slide master or layout with
explicit header/footer settings exposes `showDate`, `showHeader`,
`showFooter` and `showSlideNumber`.

Set `geometry` when adding a shape to create a preset such as `ellipse` or
`roundRect`. Removing a shape inside a group refits the group bounds and keeps the remaining shapes in place. To remove the last child, remove its group. Removing
the final slide leaves an empty presentation.

The PPTX handle reports the slide size in EMU (914,400 per inch) and the
slide catalog:

```rust
use litchi::File;

fn main() -> litchi::Result<()> {
    if let File::Pptx(pptx) = litchi::open("../../test-data/ooxml/pptx/SmartArt.pptx")? {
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
