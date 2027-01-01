# Word-processing documents

DOC, DOCX, RTF, ODT, OTH and ODM files read through the document view. Pages
files are covered in [Apple iWork](iwork.md).

DOC covers Word 97 and later, and Word for Windows 2.0, Word for Macintosh
4/5, Word 6.0, Word 95 and Word for DOS read-only: their edits return
`unsupported_capability`, a save writes the original bytes unchanged, and
`File::export` converts them to DOCX.

## The document view

The document view lists paragraphs and tables through `elements()`.
DOC, DOCX, RTF and ODT keep them in body order. RTF numbers paragraphs and
tables independently, so the first table is always `/body/tbl[1]`.
When you add, move, copy or swap an RTF paragraph or table, positions
count both kinds in reading order. For example, if a table follows
`/body/p[1]`, placing a paragraph after that path puts it before the table.
If Word tracks the deletion of a paragraph mark beside a table, the mark
keeps its revision history and does not count as a paragraph.
A picture, note, field or equation on its own before a deleted mark belongs
to the following visible paragraph. Moving or removing that paragraph also
moves or removes the object, even directly after a table.
Use `NewNode::copy_from("/body/tbl[1]")` to copy a whole table, including
its nested rows. Set properties on the copy in a separate edit.
[Pages](iwork.md) lists paragraphs first, then tables.
Runs carry their direct formatting.

```rust
fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/docx/table-alignment.docx")?;
    let document = file.document()?;

    for paragraph in document.paragraphs()? {
        for run in paragraph.runs()? {
            println!("{:?} bold={:?} italic={:?}", run.text()?, run.bold()?, run.italic()?);
        }
    }

    for table in document.tables()? {
        for row in table.rows()? {
            let cells: Vec<String> = row.cells()?.iter().map(|cell| cell.text()).collect::<Result<_, _>>()?;
            println!("{}", cells.join("\t"));
        }
    }
    Ok(())
}
```

## DOCX themes

On the document root `/`, read or set `theme.color.accent1` through
`theme.color.accent6`, `theme.color.dk1`, `theme.color.dk2`, `theme.color.lt1`,
`theme.color.lt2`, `theme.color.hlink` and `theme.color.folHlink`.
A system colour reads as its last recorded RGB value (`lastClr`) when
available. A slot with a colour transform or an unsupported colour type is
omitted. Other slots, fonts and names remain readable.

Setting a colour replaces the selected slot with an opaque `srgbClr` and
removes the previous colour's transforms. Other slots keep their original
values and transforms. Word resolves references against the updated theme.
Cached `w:val` colours remain as written in the document, styles and other
parts. Readers that display these cached values, including LibreOffice
Writer, may still show the original colours.

Use `theme.font.major.latin` and `theme.font.major.eastAsia` for heading
fonts, and `theme.font.minor.latin` and `theme.font.minor.eastAsia` for body
fonts. Changing a typeface removes the old font's `panose`, `pitchFamily` and
`charset` attributes from that face. Empty typefaces are omitted.

The four names `theme.name`, `theme.colorScheme`, `theme.fontScheme` and
`theme.formatScheme` are read-only. Only internal relationships to parts with
the theme content type qualify. If several qualify, reads and edits use
the first relationship ID in lexicographic order. If none qualify, the
properties are absent and a theme write returns `path_not_found`. Setting
an East Asian font requires the corresponding `a:ea` element, which may
have an empty typeface.

One root `set` can change the title, [defaults and settings](#docx-document-defaults-and-settings)
and theme together. If any assignment fails, the entire edit is discarded.

```rust
use litchi::{FileFormat, keys::{doc_defaults, document, theme}, props, value::Color};

fn main() -> litchi::Result<()> {
    let file = litchi::create(FileFormat::Docx)?;
    let _updated = file.set("/", props! {
        document::TITLE => "Quarterly results",
        doc_defaults::BOLD => true,
        document::UPDATE_FIELDS => true,
        theme::color::ACCENT1 => Color::rgb(17, 119, 170),
        theme::font::major::LATIN => "Georgia",
    })?;
    Ok(())
}
```

## Paragraphs and runs by path

A paragraph is `/body/p[N]` and a run in it is `/body/p[N]/r[M]`, both
one-based. Tables are `/body/tbl[N]`.

```rust
use litchi::value::Length;
use litchi::{FileFormat, NewNode, props};

fn main() -> litchi::Result<()> {
    let file = litchi::create(FileFormat::Docx)?
        .add("/body", NewNode::new(litchi::ElementKind::Paragraph).prop(litchi::keys::TEXT, "Quarterly results"))?
        .file;
    let file = file.set("/body/p[1]/r[1]", props! { litchi::keys::run::BOLD => true, litchi::keys::run::SIZE => Length::from_points(14) })?;
    let run = file.get("/body/p[1]/r[1]")?;
    assert_eq!(run.kind(), litchi::ElementKind::Run);
    Ok(())
}
```

Use `litchi add report.docx /body --from '/body/p[1]'` to copy a DOCX
paragraph with its formatting. Bookmarks stay on the original. You can copy
paragraphs and tables between the body, table cells, headers, footers,
editable rich text controls, footnotes, endnotes and text boxes. For example,
`litchi add report.docx '/header[1]' --from '/body/tbl[1]'` copies the first
table into an existing header, including its inline pictures and links.
You can also copy unbound block controls to the body, runs to paragraphs
and rows within their table.
If the copy would touch another table, Litchi inserts an empty paragraph
between them so Word keeps the tables separate. This shifts the paragraph
numbers in later commands. For a vertical merge, copy the whole table.

Use `from` in a batch in place of `type`. The copy keeps its styles and
numbering and inherits formatting from its new parent. Any properties
you supply apply to the new element.

To copy a chart to the first paragraph and change its title, use
`litchi add report.docx '/body/p[1]' --from '/body/p[3]/chart[1]' --prop title=Forecast`.
The copy has its own workbook. You can also copy a picture, hyperlink or
embedded file into a paragraph. Pictures share the image data. For a
drawing that shares a run with text, copy its paragraph. For linked text
boxes, copy a block containing the entire chain. A copied subdocument
link still points to the same file.

Copy a paragraph with its footnotes, endnotes or complete comment threads
within the main story to give the copy its own annotations. Use Word for
partial comments, notes with embedded objects, permission ranges, tracked changes, complex fields,
section breaks and data-bound controls.

In DOCX, move a paragraph, table or editable block control between the
body, table cells, headers, footers, notes and text boxes. For example,
`litchi move report.docx '/body/p[2]' --to '/header[1]'` moves the second
body paragraph to the end of the first header. Use
`litchi swap report.docx '/header[1]/p[1]' '/footer[1]/p[1]'` to exchange
the first paragraphs. Within the body, you can also swap two tables or
exchange a table with a paragraph outside it. Within the main story,
comments and note references travel with the selected content.

With Track Changes on, move a direct paragraph of text or a whole table
between stories, or swap two such paragraphs or two tables. Litchi records
the deletion and insertion separately. Set `action=accept` or
`action=reject` on `/revision` to review all changes in the document.
Turn off tracking before transferring a drawing or a content control.

Pictures and hyperlinks travel with the block. To find links in a header,
use `litchi query report.docx 'header hyperlink'`. A hyperlink query
includes links in headers, footers and notes. A plain `p` query still
searches the main story.

When you move a note's first paragraph, its number stays in the note.
Keep comment ranges and footnote and endnote references in the main story.
Word drops comments pasted into headers, notes or text boxes. Use an inline
picture to move a drawing into a note or text box.

Replacing the text of a header, footer, note or comment removes pictures
in the replaced runs. A picture used elsewhere stays in the document.

In DOCX a move can set properties on the element it moves. If you specify
`--to` with `--before` or `--after`, the anchor must be a child of that
parent. For example, to move the first run to the start of the second
paragraph and make it bold, use
`litchi move report.docx '/body/p[1]/r[1]' --to '/body/p[2]' --before '/body/p[2]/r[1]' --prop bold=true`.
A batch uses `to`, `before` or `after`, and `props`. A failed move leaves
the element and its properties unchanged, even in a best-effort batch.
A run move cannot be tracked. To track a run's text replacement, move it
first and use a separate `set` so the insertion and deletion stay together.
For a tracked transfer between stories, omit `--prop` and turn on Track
Changes before the move. If a table follows the last body paragraph,
insert before that paragraph so the new break can be reviewed.

In a DOCX, `swap` exchanges two paragraphs or two runs, including those
in table cells and rich text content controls. For example, swapping
`/body/tbl[1]/tr[1]/tc[1]/p[1]` with `/body/tbl[1]/tr[1]/tc[2]/p[1]`
exchanges the first paragraphs of two cells while keeping each cell's
formatting in place.

A bookmark or permission range covering one whole paragraph travels with
it, including the paragraph mark. When only part of a range is moved or
swapped, its boundary stays at the cut. A comment moves with its reference.
Cutting only its end and reference turns it into a point comment.
Keep table column ranges and tracked moves together.

DOCX paths count paragraphs inside block-level custom XML alongside their
neighbours. Adding a paragraph before or after a wrapped paragraph puts it
inside the same wrapper. Moving or swapping paragraphs leaves their wrappers
in place. For example, you can add a paragraph to
`/body/tbl[1]/tr[1]/tc[2]` or edit its `p[1]/r[1]` even when a rich text
control surrounds the row or cell. A cell must end with a paragraph.
Adding or moving a table to the end of a cell adds an empty paragraph after
it. To remove or move the paragraph that follows the last table, add another
paragraph at the end of the cell first.

Removing or moving the last block out of a DOCX content control leaves an
empty paragraph in its place. Controls that were already empty stay unchanged.

When you replace text in a DOCX paragraph, unchanged words at either end
stay on their side of an inline equation, picture, note or comment reference.
For example, adding “and ” to “where¹ is a number” leaves the note after
“where”. To preserve a field result or a content control's displayed value,
set the surrounding runs separately. With
`--unsupported warn`, a blocked paragraph text change leaves those runs
alone and other supported properties still apply.

Address runs inside hyperlinks, smart tags and inline custom XML by their
position in the paragraph. Adding a run immediately before or after a run
in a tracked insertion keeps it in that insertion, with the same author.
Rejecting the insertion removes the added run too. When the anchor is a
direct run, `--after` puts the new run, field, picture, link or inline equation
before any control, revision or range marker that follows it.
For a MathType or Equation Editor object in its own run, you can also
anchor a new run with `--before '/body/p[1]/equation[1]'` or
`--after '/body/p[1]/equation[1]'` when adding to `/body/p[1]`.

When the parent is the paragraph, adding
after the last run of a hyperlink puts the new text outside the link.
To make the new text clickable, use the hyperlink as the parent, for
example `/body/p[1]/hyperlink[1]`. You can append or specify a run in
that link as an anchor. The returned path uses the paragraph's `r[N]`
numbering. Removing a run leaves its wrapper in place. To move a whole
field or bookmark, select a paragraph that contains both ends.

Setting `bold`, `italic`, `underline`, `strike`, `size`, `font`, `color` or
`highlight` on a DOCX paragraph formats all its runs, and its paragraph mark
when the mark has formatting of its own. An empty paragraph keeps the
formatting on its mark. Reading the paragraph does not return these keys: read
its runs instead.

One DOCX `set` can format paragraphs and runs together. For example,
`litchi set report.docx "/body/p[2], r[text='Total']" --prop bold=true`
formats the second paragraph and each run containing exactly “Total”.
A run selected with its paragraph receives the same character formatting
once. A key such as `direction` sets the paragraph direction on selected
paragraphs and the text direction on selected runs.

Use keys that both kinds of target accept. For paragraph-only keys such
as `align`, select paragraphs alone. When replacing text, select a paragraph
or its runs separately because a replacement can remove the original runs.
A `find` with formatting changes only the matching text.

To see where DOCX text gets its formatting, use `get` or `find` on the
paragraph or run at the default depth. Child listings and depth-zero views
show local formatting only. For example, `effective.size` might be `14pt`
and `effective.size.src` might be `/styles/Heading1` or `/docDefaults`.
When the document supplies no size, both keys are absent. Word can still
display a fallback size. Word ignores run formatting on the built-in
Normal Table style and honors it on custom table styles.
A paragraph uses its first run or, if empty, its mark. Direct formatting
appears under the ordinary key on the run. Only `effective.rtl` also
reports a direct value and its path.

The read-only `effective.*` keys cover size, bold, italic, color, underline,
rtl and the font slots `font.ascii`, `font.hAnsi`, `font.eastAsia` and
`font.cs`. Theme references resolve to typefaces and colors when available.
On a style, read `effective.alignment`, `effective.direction`,
`effective.highlight`, `effective.lineSpacing`, `effective.spaceBefore`,
`effective.spaceAfter` and `effective.strike`. Append `.src` to any of
these keys to identify the layer that supplied it. A selector such as
`r[effective.bold=true]` finds runs that inherit bold.

Runs with patterned shading also expose `shading.val`, `shading.fill`
and `shading.color`. On an empty paragraph, `kern` reads the mark's
kerning threshold in half-points. Use `markRPr.kern` to address the mark
on any paragraph.

A DOCX path can also name an element by the identifier stored in the file:
`/body/p[@paraId=X]`, `/comments/comment[@commentId=N]`,
`/footnote[@footnoteId=N]`, `/endnote[@endnoteId=N]`, `/bookmarkEnd[@id=N]`,
`/body/p[N]/permStart[@id=X]`, `/numbering/num[@id=N]` and
`/numbering/abstractNum[@id=N]`. Below such an `abstractNum`, `level[L]` is
the level index in the file, which starts at 0. Everywhere else `level[N]`
counts from 1, also in a path made with `path::raw::path`. `/revision` takes
`@id`, `@author` and `@type`, alone or together. An `@author` or an identifier
that several elements share is refused.

`capabilities()` lists the properties of paragraphs, runs, tables, cells,
sections, styles, comments, hyperlinks and the other elements each format
supports.

In RTF, a body run such as `/body/p[2]/r[1]` counts only text in that
body paragraph. Table cells, live field results and line breaks take no
body run numbers. Each cell numbers its own runs within each paragraph.
A detached field result counts as ordinary text, as it does in Word.
You can change text or formatting, insert or remove a run, and move or
swap runs within or between body paragraphs. The runs must stay within the same
bookmark and comment ranges. Choose paragraphs with the same style so the
run keeps its inherited formatting.

```sh
litchi set report.rtf '/body/p[2]/r[1]' --prop text=Summary --prop bold=true
litchi move report.rtf '/body/p[2]/r[2]' --to '/body/p[1]' --index 0
```

When a picture, field, numbered note or bookmark lies between runs, setting
paragraph text fills each visible run up to its original character count.
The last visible run takes the rest. Replacing `EastWest` with `BlueGreen`
keeps a picture after the fourth character, between `Blue` and `Green`.
When a custom note mark appears in paragraph text, keep it in its
original run. For example, replace `$Title` with `$Summary` to keep a
leading `$` reference. To change the length of the text before the mark,
edit that run separately. When the run boundaries at a bookmark are
unclear, the bookmark markers remain but the text they enclose can change.

You can remove an inline picture beside tracked text without accepting or
rejecting the changes. Body edits preserve the transport of compressed
RTF documents.
A final paragraph can end with a formatted group instead of a paragraph
mark. When you remove a paragraph with unknown commands, the editor
keeps the commands in scope so the next paragraph retains its formatting.
Cell text can span several character formatting groups. Replacement text
takes the first visible group's formatting.

In an RTF table, each cell numbers its own paragraphs and runs. Use
`tc > p > r` to query cell runs. A bare `r` still searches the body.
You can read, edit, add and remove paragraphs and runs by path.
You can limit find and replace to a table, row or cell, including one
inside another cell. In an outer cell you can also target a paragraph
or run. Removing the last paragraph clears its text and keeps the cell mark.

```sh
litchi query report.rtf 'tc > p > r[bold=true]'
litchi set report.rtf '/body/tbl[1]/tr[1]/tc[2]/p[1]/r[1]' --prop text=Total
litchi add report.rtf '/body/tbl[1]/tr[1]/tc[2]' --type paragraph --prop text=Tax
```

Add or remove a `cell` under a row, or use `column` under a table to
insert, remove or move the same cell position across its rows. A new
column repeats its `text` in each row. Placement by `--index` starts at
zero and paths start at one. You can also use `--before` or `--after`
with a sibling path. A column reports a width when all rows agree.

```sh
litchi add report.rtf '/body/tbl[1]' --type column --index 1 --prop width=72pt
litchi move report.rtf '/body/tbl[1]/col[2]' --index 0
litchi remove report.rtf '/body/tbl[1]/tr[2]/tc[1]'
```

For rows with different cell counts, edit individual cells. Keep at least
one cell in each row. Moving a column must leave merged cells together.
Insert an empty cell inside a horizontal merge to extend it, or insert
outside the merge to add visible text.

Query `tc > tbl > tr > tc` for inner cells. Set their text and formatting
by continuing the outer cell path, for example
`/body/tbl[1]/tr[4]/tc[4]/tbl[1]/tr[1]/tc[2]`. A search in that cell can
span runs, but the inner paragraphs and runs have no separate paths.
Use Word to change the structure of a row containing an inner table.
A dump keeps paragraph breaks in outer cell text and warns about omitted
formatting and inner tables.

Add an RTF `style` under `/styles` with a unique `name` and a `type` of
`paragraph` (the default) or `character`. Use the same formatting keys
as on a paragraph or run. For example, `fill` sets paragraph shading on
a paragraph style and character shading on a character style. Use
`/styles/Display` to change a style named Display, including its name.
When Word saves both a legacy and a Unicode stylesheet, use the Unicode
name. Renaming updates that stylesheet and keeps references intact.
Removing an unlocked non-default style
leaves the direct formatting in place. Detach dependent styles in Word
before removing their parent.

On a body or cell run, `rStyle` selects a character style by name. Set `rStyle` to
an empty string to clear it. Explicit run settings in the same command
take precedence.

Changing an RTF style leaves existing text looking as it did before.
Selecting the same style again keeps that formatting. To update the
text too, set the new formatting on the affected paragraphs or runs.

On RTF paragraphs, `style` selects an existing style by name or number.
Heading, Title and Subtitle styles can supply separate fonts for each
script, kerning and references to existing list numbering. Direct run
formatting takes precedence. In a complete Word paragraph style, missing
spacing and kerning use the RTF defaults. Sparse styles can inherit them
from a parent. An outline level of 9 means body text.

Styles that need an undefined list override,
a character border, patterned character shading or
character scaling cannot be applied. Document protection and paragraph
boundaries inside a continuing group can also prevent the change.
With `--unsupported warn` the CLI skips the style and keeps the other
supported edits.

On RTF runs, existing paragraph or character styles and the initial text
of a new paragraph, use `font.latin` for both Latin slots or `font.ascii`
and `font.hAnsi` separately. Use `font.ea` for East Asian text and
`font.cs`, `size.cs`, `bold.cs` and `italic.cs` for complex scripts.
`kern` is the threshold in half-points. The `lang.latin`, `lang.ea` and
`lang.cs` properties take a Windows language tag such as `ja-JP` or a
decimal language identifier. With proofing disabled, language reads retain
the language Word saved for when proofing resumes. Style edits can also add fonts and colours.
The `font.asciiTheme`, `font.hAnsiTheme`, `font.eaTheme` and `font.csTheme`
properties select existing theme fonts, for example `majorEastAsia`.
Reapplying a role preserves the font’s character set. A new selection uses
the role’s base font. A dump uses concrete names because the new file has its own
font table. Near the RTF event limit, a dump keeps the primary font and
warns when it omits script settings to allow replay.

DOCX accepts OfficeCLI spellings on add and set. For example, use
`font.size=14pt`, `font.color=224488`, `font.eastAsia=SimSun` or
`letterSpacing=1pt` on a run. Readable settings use their usual names
in the result, such as `size`, `color`, `font.ea` and `charSpacing`.
Use one spelling per setting. For example, specifying both `align` and
`alignment` fails by default. With `--unsupported warn`, the command applies
`align` and warns about `alignment` in either order. If you supply only
`alignment` and `halign` together, it skips both and warns for each.

Bare numbers for `charSpacing`, `letterSpacing`,
run `spacing`, `spaceBefore`, `spaceAfter` and paragraph indents such as
`hanging` are EMUs (635 per twip), so use `2pt` for two points.

Paragraphs, including those at `/body/textbox[1]/p[1]`, accept
`leftIndent`, `indentRight`, `hanging`, `keepTogether` and `halign`.
On a paragraph, `break=newPage` sets `pageBreakBefore=true`.
Paragraphs and cells accept `bidi=true` for right-to-left text and
`bidi=false` for left-to-right text. With `--unsupported warn`, an
unsupported value for a new spelling is skipped and the other settings
still apply. Use `border=single;8;FF0000` to set all four outside edges together.
Each edge reads back separately, for example as `border.top`.
Tables accept `tableStyleId`, `border.insideH` and `border.insideV`.
On a cell, `gridspan` has the same merge restrictions as `colspan`.
Use `numFmt`, `text` and `jc` for a list level's format, label and
justification, or `level0.numFmt`, `level0.lvlText` and `level0.jc`
when creating a list. On sections, `width`, `height`, `columns.count`
and `columns.space` set page dimensions and column layout.

On DOCX paragraphs, `markRPr.bold`, `markRPr.size` and the other `markRPr.*`
keys format the paragraph mark independently of the text runs. Use `tabs` to
replace the direct tab stops. It accepts comma-separated positions in twips
(`720,1440`) or a list of strings. The readback list keeps the alignment and
leader when present, for example `["720", "1440:decimal:dot"]`. Bare positions
use `start` alignment. Stops are written in ascending position order. Duplicate
positions are rejected. An empty list clears the direct stops. Set a property
to `null` to remove the direct setting. The `markRPr.kern` threshold accepts
0 through 1638 half-points.

To float a DOCX paragraph, add or set `framePr.w=4320` and
`framePr.wrap=around` for a three-inch frame. Width (`w`), height (`h`),
offsets (`x`, `y`) and clearance (`hSpace`, `vSpace`) accept integer twips or
lengths such as `3in`, `2cm` and `9pt`. They read back as integer twips.
Only offsets can be negative. Set `framePr.hAnchor` and `framePr.vAnchor`
to `page`, `margin` or `text`. A numeric offset replaces alignment on that axis.
Word groups adjacent paragraphs with the same frame settings into one frame,
so apply a change to every paragraph in the frame to keep them together.
Word creates no frame from `framePr.hSpace`, `framePr.lines` or
`framePr.dropCap=none` alone.

For a dropped initial, put the letter in its own paragraph before the
remaining text. Set `framePr.dropCap` to `drop` or `margin` and
`framePr.lines` to the number of lines (1 through 10). A new drop cap
defaults to `framePr.wrap=around` when no wrapping is specified. Word
drops the initial's drop-cap formatting when it cannot wrap the text,
for example with automatic wrapping and no frame width. A dump warns
when replay will supply `around` for a drop cap without stored wrapping.
Use JSON
`null` to clear an attribute. Clear a drop cap before or alongside its
wrapping. Clearing the last setting removes the frame unless that would
discard unrecognized XML. A dump warns when it leaves out unsupported
attributes or omits frames to stay within replay limits.

DOCX `shape` and `ole` queries enumerate the main body. To inspect a header
or footer, address its paragraph directly, for example
`/header[1]/p[1]/shape[1]` or `/footer[1]/p[1]/ole[1]`. A DOCX revision
exposes its integer `id`, `type`, `author` and `date` when present.
`query revision` returns one node per live XML marker in the main story,
including text boxes. It omits changes in headers, footers, notes and
comments. Word can group several markers into one item in its Revisions
collection. For paragraph marks, the metadata also appears as `paraMarkIns.author`, `paraMarkIns.date`
and `paraMarkIns.id`, or with the `paraMarkDel` prefix. Section, table, row
and cell formatting changes use `sectPrChange`, `tblPrChange`, `trPrChange`
and `tcPrChange` respectively with the same three suffixes. Their prefixed
IDs preserve the XML spelling. `revision.beforeLost` is true when replaying
the current formatting alone would lose previous settings.

To track a DOCX insertion, add a paragraph to a story or a run to a
direct paragraph. Supply `revision.author` alongside the text and
formatting. You can track additions, changes and removals in the body,
headers, footers, footnotes, endnotes, comments and text boxes. For a
header or footer shared by sections, the change applies to all sections
using that part. Choose a direct paragraph outside cells, smart tags and
content controls when adding text.

These commands add a paragraph and then append a run to the first paragraph.

```sh
litchi add draft.docx /body --type paragraph --prop text="Proposed wording" --prop revision.author=Ada --prop revision.date=2026-05-25T10:15:00Z
litchi add draft.docx '/body/p[1]' --type run --prop text=" edited" --prop revision.author=Ada --prop revision.type=ins --prop revision.id=9001
litchi query draft.docx revision
```

The timestamp is optional. Use an XML date and time. Word displays year
0001 as 1900, so litchi refuses year 0001. `revision.type` defaults to
`ins`. Without an explicit `revision.id`, each marker gets a
free ID. An explicit ID from 0 through 2147483647 must be unused in the
main story. It identifies the text insertion or, for a paragraph with no
run, the paragraph mark. Read the author, date and ID on the revision.
When you append another run immediately after a litchi insertion with
the same author and date, it shares that insertion unless you give it
a new ID. A lone empty author leaves the addition untracked. When you
supply only a date, ID or type, the default author is `OfficeCLI`.

At the end of a document, the new paragraph break belongs to the
preceding paragraph. The first paragraph in a blank document tracks
only the text and any formatting changes. Its final mark stays in place.
The final mark retains its character formatting, including its font and
language. These settings do not apply to the newly added text. Rejection
restores the previous paragraph formatting.

Add one paragraph per command. If an intervening block, pending change
or new list definition prevents tracking, insert before the last paragraph
or settle the pending change first. Explicitly tracked insertions also work
when the document's Track Changes setting is on.

With `--unsupported warn`, Litchi treats the revision properties as a group.
If it cannot track the edit, it reports each revision property and leaves the
document unchanged. It still skips independent unsupported properties when
it can apply the rest of the edit with tracking.

When the new final paragraph has different formatting, Word 2024 can
leave a formatting revision pending after Reject All removes the inserted
text, even with one author. If that happens, use Reject All again to
restore the original formatting. Changes by several authors at the end
can require more than two passes. Litchi rejects both together with
`action=reject` on `/revision`.

To track a text or formatting change, supply the same revision metadata
on `set`. Target the paragraph or run by its path. Use `find`
with `replace` for just the matching text, or with formatting alone to
change the appearance of each match.

```sh
litchi set draft.docx '/body/p[1]/r[1]' --prop text="Revised wording" --prop revision.author=Ada
litchi set draft.docx /body --prop find=April --prop replace=May --prop revision.author=Ada
litchi set draft.docx '/body/p[2]' --prop align=center --prop revision.type=format --prop revision.author=Ada
```

For replacement text, omit `revision.type`. Word can show the new text
as an insertion and the previous text as a deletion. A single edit can
create several markers where the text spans runs. An explicit ID goes
to the first new marker. Read run paths again after replacing text.
Formatting changes keep the previous properties for rejection.
`revision.type=format` is optional for formatting alone.

A tracked search can replace text beside fields and content controls.
If a match inside a simple field or control blocks the edit, the error
identifies its location. Narrow the search to an editable paragraph.
A search at `/` includes headers, footers, footnotes and endnotes.
Use `/body` to limit the search to the main document, or `/comments`
to search comments. Review another author's insertion or pending
formatting change before editing it.

For example, the following commands edit individual stories. The first
run of a note or comment may hold its reference mark. Check the path
with `get` before editing a run.

```sh
litchi set draft.docx '/header[1]/p[1]' --prop text="Annual report" --prop revision.author=Ada
litchi add draft.docx '/footer[1]/p[1]' --type run --prop text="Draft" --prop revision.author=Ada
litchi set draft.docx '/footnote[1]/p[1]' --prop align=left --prop revision.author=Ada
litchi set draft.docx '/comments/comment[1]/p[1]/r[2]' --prop bold=true --prop revision.author=Ada
litchi set draft.docx '/body/textbox[1]/p[1]' --prop text="Updated" --prop revision.author=Ada
```

For a story containing a single paragraph you can also target the
story directly, for example `/endnote[1]`. To accept or reject all
these changes together, set `action` on `/revision`. Review comment
edits before saving the file in Word. Word 2024 can keep the new comment
text and discard its revision history on save.

Use the same revision metadata for table edits in the main document.
These commands append a row and mark the second row for deletion.

```sh
litchi add draft.docx '/body/tbl[1]' --type row --prop revision.author=Ada
litchi remove draft.docx '/body/tbl[1]/tr[2]' --prop revision.author=Ada
```

Pending deletions occupy their positions until acceptance. Removing your own
pending insertion cancels it. Review any changes by other authors inside
the row or cell first. Review a pending deletion before editing its contents.

To mark one cell for deletion, use its path, such as
`/body/tbl[1]/tr[1]/tc[2]`. On acceptance, a neighbouring cell usually
spans the vacated columns. You can track adding a cell at the end of a
row when the last cell spans two columns and its preferred width still
matches the first of them, as after accepting a deletion. This requires
another row in the table. Omit the new cell's width or match the final
column. If the edit would widen the grid, shift a merge or change skipped
columns, edit the whole row or make the cell edit without tracking.

To track a text removal, supply revision metadata on a direct paragraph
or one of its runs. These commands mark a run and a paragraph for deletion
and list Ada's deletions.

```sh
litchi remove draft.docx '/body/p[1]/r[2]' --prop revision.author=Ada --prop revision.id=42
litchi remove draft.docx '/body/p[2]' --prop revision.author=Ada --prop revision.type=del --prop revision.date=2026-05-25T10:20:00Z
litchi query draft.docx 'revision[@author=Ada][@type=del]'
```

The same author, date and ID rules apply as on add. The default type for
removal is `del`. A lone empty author requests an untracked removal.
An explicit ID goes to the first deletion. A paragraph
can have separate revisions for its runs and its break. At the end of the
document the preceding break is deleted and the final mark stays in place.
If you remove the only paragraph, Word keeps the final mark and its
formatting. Litchi marks only the text for deletion in that case, and
when a table or a range boundary such as a bookmark separates the final
paragraph from its predecessor. A break inserted by another author also
stays in place when you mark a single paragraph for deletion.
If the last two paragraphs have different formatting, Word 2024 can leave
a formatting change pending after Accept All. Check the revisions again.
A deletion inside your own pending insertion cancels the inserted text.
Another author's insertion keeps its own revision.

Runs in hyperlinks and smart tags, picture and note references and complete
fields can be deleted. Select the whole field, including its delimiters.
Rejecting a simple field deletion restores it as a field with delimiters.
A pending change on a break or a section boundary can prevent removal.
With `--unsupported warn`, if all tracking properties are skipped, the
target stays in the document.

Removing a single paragraph from the main document, including a paragraph
in a table cell or block control, shortens bookmarks and editing permissions
to the surviving text. Removing the last paragraph in a range removes the range.
A comment stays on the remaining text when you delete its start. Deleting
the paragraph with the comment reference also deletes the comment.

Removing a body paragraph, run, table or row also removes pictures,
charts and embedded files that lose their last reference. Content that
holds a footnote or endnote reference cannot be removed this way. Remove
the note first, or track the deletion and accept it. Setting `text` can
keep these objects in their runs. To delete a picture while
keeping its paragraph, remove the picture directly, for example with
`litchi remove draft.docx '/body/p[3]/picture[1]'`.

While a deletion is pending, the package keeps its pictures and notes so
you can reject it. Accepting the deletion removes VML shapes and releases
pictures, embedded objects and notes that lose their last reference.
A bookmark that crosses the deletion still marks the surviving text.
Converting a DOCX to binary DOC keeps pending
deletions of text in the body and its tables as tracked deletions. Deleted
table rows, pictures and notes, and deleted text in headers, footers, notes
and comments, are left out with a warning. Review pending table edits before
conversion if you want to choose which rows and cells to keep.

Set `action` or `revision.action` to `accept` or `reject` on `/revision[N]`
to review one DOCX change. The unfiltered `/revision` command also reviews
headers, footers, footnotes, endnotes and comments. A header or footer
shared by several sections is reviewed once. Indexed and filtered paths
still address the main story.

Word can store a text box twice, once as a DrawingML shape and once as a
VML fallback. Tracked edits and review update both copies, including
individual paragraphs in a group. Each copy gets its own revision IDs.
If the copies already differ, reconcile them in Word before tracking a
change.
Accepting an inserted box or rejecting a deleted box keeps the box.
Rejecting an insertion or accepting a deletion removes the box.

If the copies disagree, a bulk command or a filter matching several
changes identifies the box in a warning and continues with the other
matches. A command targeting just one conflicting change leaves the file
unchanged and reports the reason.

If a change cannot be reviewed safely, a bulk command leaves it in place
and reports its original position and the reason in a warning. The same
warnings appear in both batch modes. Use `File::apply` to inspect them in
Rust.

Direct `File::set` and `Edit::set` calls require the main story to succeed.
They review each related header, footer, notes or comments part as a unit.
If any change in that part is unsafe, the entire part stays unchanged.
Run `query revision` again for the remaining main-story changes and their
current positions. For pending changes in other parts, use the warnings
from `File::apply` or a batch, or inspect the document in Word.

The `nativePath` of an addressable marker, such as `/body/p[2]/ins[1]`,
works with `get` and as a review target in single commands, batches and
transactions. Keep the XML names and their casing exactly
as returned. Read the path again after edits that shift positions.
For example, `query revision[@author=Ada][@type=del]` finds Ada's deletions.
Setting `revision.action=reject` on `/revision[@author=Ada][@type=del]`
rejects them together. Both author filters ignore case. A single `get` by
author still requires a unique, exact match. A deletion inside another
author's insertion has its own path. Accepting the insertion leaves that
deletion open for review. Rejecting the insertion discards both changes.

When you accept a deleted paragraph mark or reject an inserted one, the
joined paragraph takes the style, numbering and other formatting of the
following paragraph, even if either paragraph is empty. For consecutive
marks, the last paragraph supplies the formatting. A section break on a
removed mark disappears. Immediately before a table, the text joins the
first paragraph of the first cell. A bookmark at the start of the cell
still covers just the original text. Bookmarks and other range boundaries
between the paragraphs stay between their runs. A single-paragraph content
control can become an inline control around its own runs.

At the end of the document, a cell or a text box, reviewing the final
mark keeps the paragraph in place. Rejecting an inserted final paragraph
in a cell leaves an empty paragraph. Accepting its full deletion removes
it if the cell still has a preceding paragraph. A fully removed paragraph
before a table of contents leaves the contents unchanged. If joining text
would discard a custom XML block or split a control, the mark stays
open for review in Word.

Review also handles row and cell insertions and deletions, vertical cell
merges, list revisions and saved formatting. Selecting either side of a
complete named inline move or a whole-paragraph move reviews both sides,
including the moved paragraph marks. Text before the move range stays
at its original location and joins the following paragraph when the mark
goes. If text inside the outgoing range would spill into another paragraph,
review names the affected move. An ambiguous historical list definition
also needs manual review. Review works while
Word's Track Changes setting is on. Ordinary untracked content writes are
refused while tracking is on. Document and write protection still apply to
review.

DOC text views, paragraph and run reads, searches and Markdown show inserted
text and omit tracked deletions, as in DOCX. Run numbers count visible runs.
A paragraph whose mark is deleted still has its own path and stays separate
from the following paragraph, even when Word displays them together.
Use `query revision` to list changes in all DOC stories and `get /revision[1]`
to inspect the first change. The revision's `text` includes any deleted
characters. Its `type` is `ins`, `del`, `moveFrom`, `moveTo` or `format`.
The `author` and `date` come from the document when available. The `start`
and `end` positions count stored UTF-16 units from zero, including deletions.

Set `action=accept` or `action=reject` on `/revision[N]` to review a DOC
insertion, deletion or formatting change. Body changes come first, followed
by changes in footnotes, headers and footers, comments, endnotes and text
boxes. Read the paths again after an edit.

Use `/revision` to review all changes together, or filter by author and type.
For example, setting `action=reject` on `/revision[@author=Ada][@type=del]`
restores Ada's deleted text. Both filters ignore case. If the selection
removes a paragraph mark, holds moved text, or would split a field, cross a
text box boundary or erase another revision, all of it stays unchanged.
Accepting the deletion of a note reference also removes the note with every
change inside it.

In DOC headers, footers, footnotes and endnotes, replacing or clearing visible
text keeps tracked deletions. You can remove the entire header, footer or
note with its tracked changes. Removing just a paragraph containing a tracked
deletion is refused. Text boxes and individual runs inside comments are read-only.

A note whose reference is marked for deletion keeps its original
`/footnote[N]` or `/endnote[N]` path and shows `referenceDeleted=true`.
Reject the deletion to restore the reference. Accepting the deletion of
the reference alone or removing the whole note removes both the reference
and its definition. Undo restores both. DOCX export can retain revisions
with their authors and dates. A DOC dump replays the visible text and warns
that it omits the revision history.

In DOC and DOCX, `/comments/comment[N]` exposes a read-only `anchoredTo`
path. A ranged comment points to the paragraph containing the range start.
A point comment points to the paragraph containing its reference. In DOC, a
position between body paragraphs or in a later story resolves to the nearest
preceding body paragraph, including a paragraph in a table cell. DOC-to-DOCX
conversion writes a repaired reference at the end of that paragraph and
reports an approximated comment attachment. A range that crosses out of the
main story becomes a point comment.

To add a DOC comment, use `comment` under a body paragraph or a direct run.
Supply `author` and optionally `text`, `initials` and `date`. Use line feeds
between paragraphs of the comment. DOC stores up to 55 UTF-16 units for the
author and nine for the initials. Dates such as `2025-02-28T14:07:00` have
minute precision and require the Word 2002 or later date table.

By default the comment covers the paragraph or run. Use `range=false` for
a point at its end. On a paragraph, `runStart` and `runEnd` count runs
before each boundary. Alternatively `start` and `end` count UTF-16 units
from the beginning of their respective paragraphs, including stored reference
marks. The end is exclusive. For example, on `/body/p[1]`, `start=6`,
`endParagraph=2` and `end=5` select from the seventh unit of the first
paragraph through the first five units of the second.

Set the four comment fields at `/comments/comment[N]`. Comments are numbered
in reference order, so adding one earlier can change later paths. Remove
that path for one comment or `/comments` for all of them. DOC dumps restore
plain comments and their ranges in body paragraphs. A comment can be
skipped if either boundary or its reference lies in a paragraph containing
a hyperlink or another field, even when the selected text follows the field.
Warnings give the number skipped and up to three original comment paths.
A separate warning identifies replies restored as independent comments.

The DOC comment count includes every stored reference. A comment whose
annotation marker or final paragraph mark fails validation has no readable
node. Listing the children of `/comments` returns `corrupt_file` at the
first such error and yields no partial list. An indexed read of
`/comments/comment[N]` checks only that comment, so the other stored indices
remain usable.

Word 97 and later DOC readers discard an unreadable section table and record
`AuxiliaryTableDefect::Sections` under every leniency setting, including the
default `Strict`. Earlier Word formats retain the readable sections when an
individual section's properties are damaged.

## DOCX shapes and text boxes

You can add a `shape` or `textbox` to `/body`. Use the returned path to edit
its fill, outline, preset geometry, size or placement. A shape added without
paint has a black outline. Entering an absolute width or height replaces
relative sizing on that axis. Choose either an offset or an alignment per
axis, and either `fill` or `fill.gradient`. As in PPTX, changing the fill
color replaces the whole paint, so the new color is opaque unless you
also set `fill.opacity`. Setting the current color alone leaves the shape
and its opacity unchanged.

You can edit a DrawingML shape in a body paragraph run, including the
single shape choice Word stores in `mc:AlternateContent`. Set `text` on
`/body/textbox[N]` to replace its text. Line feeds reuse existing soft
breaks and paragraph boundaries in order. Extra paragraphs inherit the
last paragraph's formatting and final run style. The paragraphs of a text
box are `/body/textbox[N]/p[M]`. You can add, format and remove them, except
the last one. Edits apply to the DrawingML text and its VML copy alike.

Edits to text, size, position, solid RGB fill and outline colors, outline
width and alternative text also update the corresponding VML shape when
possible. Moving or resizing a line, polyline or curve removes the legacy
shape because its endpoints are stored separately. Other edits without
a VML equivalent can also remove the shape. Older readers that rely on
VML may then show nothing in its place.

Ordinary shape edits require a direct DrawingML shape outside a group.
To track text in a standalone VML box or a member of a group, address its
paragraph or run. A grouped drawing numbers its paragraphs across all
members. Nested alternatives or multiple choices can prevent a unique
match between the copies.

Markdown export puts each plain text box in its own block. It accepts
paragraphs of text, tabs and line breaks. A box containing an equation
uses the equation exporter, which can omit other text in that box.
Nested boxes and footnote references in a box are unsupported.

The CLI reports one warning with the number of shapes skipped because
they have no text. With `--json`, a result with omissions includes
`warnings` alongside `text` or the saved file details. Without omissions,
Markdown sent to standard output remains a JSON string. Rust callers can
use `File::export_markdown_with_warnings` to receive the warning.

## Paragraph layout in binary Word documents

On ordinary Word 97 and later DOC body paragraphs, set `align`, `indent`,
`rightIndent`, `firstLineIndent`, `spaceBefore`, `spaceAfter`, `keepNext`,
`keepLines` and `pageBreakBefore` at `/body/p[N]`. Use explicit point
lengths such as `12pt`. Lengths must be exact multiples of one twip
(0.05 points), up to 1,584 points in magnitude. Spacing must be
nonnegative. A negative `firstLineIndent` makes a hanging indent.

These settings also work in batches and transactions. A layout edit
requires the paragraph and its terminating mark to occupy one text piece
with its own paragraph formatting run. Replacing text can split a paragraph
across pieces. To change text and layout together, supply both in one
`set` call. The whole assignment fails for tracked text or formatting,
a conflicting style selector, or competing layout controls such as
automatic spacing on the side being changed.

Use `listStyle=ordered` or `listStyle=bullet` when adding or setting an
ordinary DOC body paragraph. A compatible preceding list continues
automatically. Use `start=5` to start a separate sequence at five, or
`listStyle=none` to take the paragraph out of its list. To continue an
existing list after a break, read its one-based `numId` and set that ID
on the next paragraph. `numLevel` (also `ilvl`) selects level 0 through 8
of a multilevel list. Single-level lists accept only level 0.

A paragraph added to a DOC takes over the layout and the list of the one
before it. Supply `listStyle=none` to add it without a number. Setting a
`start` that the list of the paragraph already has changes nothing.

To add a numbering instance under `/numbering`, supply `abstractNumId`,
the zero-based index of an existing definition. The new `num` takes the
next one-based ID. It restarts at the definition’s first value unless you
supply `continue=true`. Use `start` for a level-zero override or
`startOverride.0` through `startOverride.8` for individual levels. Starts
range from 0 through 32767. Setting `abstractNumId` on `/numbering/num[N]`
changes the definition used by that instance.

Instead of naming a definition, a new `num` can describe its own with
the template keys below. The two ways cannot be combined.

Add an `abstractNum` under `/numbering` for a new list definition. It has
nine levels that show decimal numbers, letters and Roman numerals in turn.
`format=bullet` gives bullets. The keys `format`, `text`, `start` and
`indent` describe the first level, except that `format` applies to every
level without a format of its own. `level0.*` through `level8.*` take the
same keys and `hanging`, `justification`, `suff`, `font`, `size`, `color`,
`bold` and `italic` for one level. `type` is `hybridMultilevel`,
`multilevel` or `singleLevel`, and `name` sets a unique list name.

Set the levels of any definition at
`/numbering/abstractNum[N]/level[L]`, where `L` is one more than the
`ilvl` of the level. In `lvlText`, `%1` through `%9` stand for the numbers
of the levels, down to the level itself. A bullet is a single character.
`lvlRestart` accepts the number of upper levels that restart the level, or
0 to never restart it, and `isLgl` shows the numbers of upper levels in
decimal. Restarting after every upper level is the default. For example,
setting `lvlRestart=1` on `level[2]` restores that default, so `get`
and `dump` omit the override. Indents are in twips. Adding a `level` with
its `ilvl` replaces the level of that number. A list with one level gains
the others when you set another `type`, but a list with nine levels keeps
them.

Removing `/numbering/num[N]` leaves the paragraphs that used that
instance unnumbered, including paragraphs numbered through a style.
Removing `/numbering/abstractNum[N]` also removes every instance of that
definition. Other lists keep their numbering. Later positions and IDs
shift down, so read them again before using them in another command.

DOC dumps recreate list definitions, instances and the lists of body
paragraphs. A warning names the first part of the definitions that the dump
leaves out, such as tab stops of a level or links to styles. Another one
reports numbered paragraphs outside the body.

Markdown exports show list numbers. They return `unsupported_element` for
a number format that they cannot spell out, such as `ordinal` on text
without a language.

You can apply a paragraph style and override its character formatting in
one assignment. For example, setting `bold` to `false` alongside `style`
keeps the paragraph nonbold even when the new style supplies bold.
Setting `underline` to `single` replaces an inherited double underline.

In a binary DOC, setting `bold`, `italic`, `underline`, `underline.color`,
`strike`, `highlight`, `size`, `color` or `font` on a paragraph formats its
existing text runs. You can also set `font.latin`, `font.ea`, `font.cs`,
`bold.cs`, `italic.cs` and `size.cs` on the paragraph. The paragraph mark
keeps its own formatting, so later insertions can inherit different values.
OfficeCLI also formats the paragraph mark on a DOCX paragraph assignment.
When adding a DOC paragraph, supply non-empty `text` for character formatting.
Layout settings alone also work on an empty paragraph.

To add a run to a DOC body paragraph, use `add` at `/body/p[N]` with a
`run` node and non-empty `text`. The default placement appends the text.
Use `rStyle` to select an existing character style and supply direct
formatting such as `bold`, `size` or `highlight` on the same node.
Adjacent runs with identical formatting can merge. The returned path
identifies the saved run containing the inserted text.

On a DOC run, `font.ascii` and `font.hAnsi` select the two Latin faces
separately. With `set`, use a name in the document’s font table. Adding a run
registers a missing name. Set `font.hint` to `default`, `eastAsia` or `cs`
for characters shared by multiple scripts.
The language keys `lang.latin`, `lang.ea` and `lang.cs` take Windows language
tags such as `en-US`, `ja-JP` and `ar-SA`. Horizontal `scale` takes an integer
percentage from 1 to 600. Set `em` to `dot`, `comma`, `circle`, `underDot`
or `none` for East Asian emphasis marks.

For a coloured wavy underline, set `underline` to `wave` and `underline.color`
to `#0055CC`. When a style supplies the underline, setting only
`underline.color` keeps the inherited pattern in DOC and selects a single
underline in DOCX. The run border `bdr` takes values such as `single;8;336699;0`.
For patterned shading, use `shading` with a pattern, background and foreground
such as `pct25;FFFFFF;112233`. Changing `fill` preserves the pattern.

Set `fill` on a DOCX cell when adding or editing it. The spellings `shd`
and `shading` also work in assignments and queries.
A single color such as `4472C4`, `red` or `rgb(68,114,196)` sets the background.
Use `pct25;FFFFFF;112233` for a pattern or `clear;4472C4` to replace it with
a plain background. With `solid`, Word displays the foreground, so use
`solid;auto;FF0000` for red. OfficeCLI color-first forms such as `FF0000;clear`
and `FF0000;pct25;0000FF` set a plain red background. A fill can also carry
a theme reference, as in `DDEEFF;themeFill=accent1;themeFillTint=33`.
Read or query the background with `fill`, the pattern with
`shading.val` and its foreground with `shading.color`. With any of these
three spellings of `fill`, use `null` to remove only the background or
`transparent` to remove the entire cell shading. A cell without shading of
its own shows the color of its table style; use `fill=auto` to keep it blank.
On DOCX runs and styles, `shd` is another spelling of `shading`.

### DOCX text effects

These keys work on runs, on the runs of a paragraph or cell, on styles and
with find and replace. Paragraphs and cells do not report them; their runs do.
A field in brackets is optional.

| Property | Value | Example |
| --- | --- | --- |
| `textOutline` | `width;fill[;dash][;cap]` | `0.5pt;#FF0000;dash;round` |
| `textFill` | a color, `noFill`, or `color;color[;angle]` for a gradient | `#FF0000;#0000FF;90` |
| `w14shadow` | `color[;blur;angle;distance;opacity]` | `#000000;4;45;3;40` |
| `w14glow` | `color[;radius;opacity]` | `accent1;8;75` |
| `w14reflection` | `tight`, `half`, `full` or a percentage | `half` |

Lengths are in points, angles in degrees and opacity in percent. Colors are
RGB or theme colors, with changes such as `accent1+lumMod75`. A gradient
starts with `radial:`, `rect:` or `path:` when it follows a path, takes up to
10 colors, and accepts a position after each one, as in `#FF0000@0;#0000FF@30`.
Inside an outline, commas separate the colors of a gradient.

`none` removes an effect. Where a style supplies the effect, `none` switches it
off for the selected text. Text with a `textFill` keeps that fill when you
change `color`.

On `/footnote[1]` or `/endnote[1]`, set `font`, `size`, `bold`, `italic`,
`color`, `underline` or the script font and complex-script formatting keys.
The note reference keeps its own formatting. On a table cell, set `font`,
`size`, `bold`, `italic`, `color`, `underline`, `strike` or `highlight` to
format the cell text.

In a binary DOC, add a `row` under `/body/tbl[1]` with optional comma-separated
`data`. Unspecified cells are empty. The new row inherits the layout of the
following row, or the last row when appending. You can also supply `header`,
`cantSplit` and either `height` or `height.exact`. To copy text and formatting
together, use the source row path with `--from`.

```sh
litchi add report.doc '/body/tbl[1]' --type row --index 1 --prop 'data=Apples,3'
litchi add report.doc '/body/tbl[1]' --from '/body/tbl[1]/tr[2]' --after '/body/tbl[1]/tr[3]'
litchi remove report.doc '/body/tbl[1]/tr[1]'
```

Move a row by its zero-based index after removing it, or place it before
or after another row. Use `--to` to move it to another table. To move or
swap rows across tables, both tables must have the same column count
throughout. Moved, swapped and copied rows take the destination table’s
position, alignment, indentation, text direction and table style. They keep
their cell widths and direct formatting.

```sh
litchi move report.doc '/body/tbl[1]/tr[2]' --to '/body/tbl[2]' --index 0
litchi swap report.doc '/body/tbl[2]/tr[1]' '/body/tbl[2]/tr[2]'
```

Move a whole table before or after a body paragraph or another table.
A table move by index counts both paragraphs and tables in body order,
starting at zero after detaching the table. An empty paragraph separates
neighboring tables. Use `swap` to exchange two tables in place.
Copy a paragraph or whole table with `add` under `/body` and `--from`.
At a section boundary, `--after` the preceding paragraph keeps the pasted
block in that section. Use `--before` the next paragraph to place it at
the start of the new section.

```sh
litchi move report.doc '/body/tbl[1]' --before '/body/p[2]'
litchi swap report.doc '/body/tbl[1]' '/body/tbl[2]'
litchi add report.doc /body --from '/body/tbl[1]' --before '/body/p[2]'
litchi add report.doc /body --from '/body/p[1]'
```

Moving a DOC body paragraph, row or table carries its complete fields,
bookmarks, comments, notes and picture anchors. Copies get their own
comments, notes and pictures. The original keeps the bookmark names.
Swapping two paragraphs inside a bookmark keeps both in its range.
Copied floating bitmaps can be replaced independently. Removing the
last reference to an embedded object removes its storage. If ownership
is unclear, the command warns that the DOC may still contain the data.
Check the file in Word before sharing it. Resolve tracked text,
dependent drawings and ranges that would be split before editing.

Removing the last row removes its table. To remove a whole table directly,
use `remove` on its path. A template row or row copy source must have no
nested table or merged cells. A new row uses one paragraph per cell.
Copy the row to keep all its paragraphs.

Add a `cell` to a DOC row or a `column` to a table. The optional `text`
goes into each new cell. The default width is one inch (1440 twips), or
the space left before the row reaches the DOC width limit. Supply a length
from 1 to 31680 twips for an explicit cell or column width. For a fixed
layout, an explicit table width in twips follows the widest row so Word
preserves cell widths. AutoFit keeps its preferred table width.
The new cell inherits the layout of the next cell, or the last cell when
appending. `--index` starts at zero. Cell and column paths start at one.

```sh
litchi add report.doc '/body/tbl[1]/tr[2]' --type cell --index 1 --prop text=Tea --prop width=900
litchi remove report.doc '/body/tbl[1]/tr[2]/tc[2]'
litchi add report.doc '/body/tbl[1]' --type column --before '/body/tbl[1]/col[2]' --prop width=45pt
litchi remove report.doc '/body/tbl[1]/col[2]'
```

Column edits require the same number of cells in every row. A column
reports a width when the cells agree. In rows with merged cells or nested
tables, resolve the merge or nesting in Word before changing the cell count.
Removing the only cell removes its row. To create a table with different
grids, separate the rows in both `data` and `colWidths` with semicolons,
for example `data=Item,Qty;Total` and `colWidths=2400,3600;6000`.

For a binary DOC, use `/body/tbl[1]/tr[1]/tc[2]` to format the second
cell of the first row. For example, set `fill` to `#FFEEDD`, `valign` to
`bottom` and `border.left` to `single;8;336699` for a one-point blue
border. Border widths are in eighths of a point. Use `height` on the row
for a minimum height or `height.exact` for a fixed height. Bare distances
are twips. On the table, `colWidths` takes comma-separated widths, one
per cell in each row. A table `style` must already exist in the document.
Read `height.rule` to distinguish `exact` from `atLeast`. Setting the
reported height again keeps that rule. Table alignment, indent and cell
spacing appear only when the rows agree.

These edits work on top-level tables with row formatting stored inline or
in the DOC Data stream. When Word includes a compatibility copy, Litchi
writes the resolved table borders there. Word 97 can show only the nearest
palette color for borders and fills. Diagonal cell borders are available
only to readers that use the Data stream.

If a style change would also change row or cell defaults that the
compatibility copy cannot reproduce, the edit fails without changing the
document. The same applies if the copies disagree on the cell count or
either copy cannot hold the edit. Nested tables and vertically merged
rows can also be refused.

Batch dumps group paragraphs with the same layout, including nonadjacent
paragraphs. They can also group repeated character formatting on single-run
paragraphs. Atomic replay shares an edit across consecutive paragraph
appends or layout assignments, even when each indent is different.
When separate layout and character groups would retain too many copies
of a document, the dump places each run override immediately after the
paragraph it formats and batches the layout assignments together.

Replay a complete version 2 dump, including its leading `meta` command,
into a newly created blank DOC. Replay registers missing font names in
the document's font table. For custom font attributes or a nonstandard
default text font, the first item includes `docFonts`, a base64-encoded
Word font table. Keep this field even when no run names a font. Text
can inherit a symbol font from the document. Even with an explicit ASCII
font, a run can inherit its East Asian, other or complex-script font.
Replay validates the records before applying them and does not embed
font files.

Keep the dump's `font` values intact. A single name retains the original
version 2 behavior. For partial assignments a DOC dump can use five
strings in this order — legacy default, ASCII, East Asian, other and
complex-script. An empty string leaves the corresponding modifier unset.
For example, `["", "Courier New", "", "", ""]` changes only the ASCII
font. This list form is specific to replay on the blank DOC template.

The dump carries resolved character and paragraph settings where writable.
Check its warnings for omitted style definitions, read-only formatting or
separate script-specific defaults. Conflicting records for the same font
name prevent a dump. Ordinary `set` commands on existing documents still
require a font already in the table.

## Writer controls in ODT and FODT

Use `query formfield` to list text boxes, check boxes and drop-downs in
form definition order. Select one by position or by its unique name.
Set `text` (also `value`) on text boxes and combo boxes, `checked` on
check boxes and `result` on drop-downs. The first item has index zero.
You can also select a list item by its unique label with `text`.
These edits leave Writer’s reset defaults alone.

```sh
litchi set survey.odt '/formfield[@name=City]' --prop text=Paris
litchi set survey.odt '/formfield[2]' --prop checked=true
litchi set survey.odt '/body/p[3]/sdt[1]' --prop text=Green
```

Use `query sdt` for Writer’s inline content controls. Set `text` for
plain text, a combo box or a drop-down label, and `checked` for a check
box. Date and picture controls are listed, but set them in Writer.
Controls in headers and footers are not listed. Use `name` to rename a
form field and `alias` to rename an inline control. Edit bound fields, locked values or complex content in Writer.
Removing a form field removes its drawing anchor. Removing an inline
control also removes its displayed value. A dump warns about controls
because it cannot recreate them. Word can show the inline text but
drops the interactive controls when saving the ODT file.

## Embedded objects in ODT

Use `/body/chart[N]` for a packaged chart and `/body/ole[N]` for another
embedded file, including a spreadsheet. Each path counts frames of its kind
in body order, starting at one. Formula objects keep their `equation` paths.

```console
litchi query report.odt chart
litchi get report.odt '/body/ole[1]'
litchi get report.odt '/body/chart[1]' --save graph.odc
litchi remove report.odt '/body/chart[1]' --out revised.odt
```

Both kinds report the frame name and dimensions when present. Charts also
report the chart type, title, legend position, axis titles, series
count and alternative text when available. For Writer charts, `chartType`
reports `column` for upright columns and `bar` for horizontal bars.
Other objects report their content type and, for a single file, its size
in bytes. Editing the surrounding text preserves the embedded files
and their individual document versions.

Extraction saves the embedded file or assembles a standalone OpenDocument
package from its directory. Removing a frame keeps resources still in use
elsewhere. Linked and inline objects are outside these two selections.
A dump cannot recreate the live object. Extract it separately before replay.

## ODT and FODT document defaults

Use `/` to set the default paragraph and character formatting. A paragraph
or style with its own value keeps it, even when it repeated the previous
default. Changing `docDefaults.font` supplies the Western, East Asian and
complex script families. Set `docDefaults.font.eastAsia` or
`docDefaults.font.complexScript` in the same edit to choose a different
family for that script. ODT has one Western family for ASCII and high ANSI.
Dump and replay keep each script’s font, size, weight and italic settings
separate. A Western font alone stays Western on replay. Dumps warn when
they omit script languages or relative font sizes.

The other keys are `docDefaults.fontSize`, `docDefaults.color`,
`docDefaults.bold`, `docDefaults.italic`, `docDefaults.rtl`,
`docDefaults.alignment`, `docDefaults.spaceBefore`,
`docDefaults.spaceAfter` and `docDefaults.lineSpacing`. Use an opaque
RGB color. Line spacing accepts a multiple such as `1.15x`, a percentage
or a fixed length such as `14pt`.

`defaultTabStop` accepts a positive interval in twips or a length such as
`36pt`. Use `autoHyphenation` for hyphenation, `kinsoku` for strict line
breaking and `overflowPunct` for hanging punctuation.

## ODT and FODT table values

Set `value` on a cell such as `/body/tbl[1]/tr[1]/tc[1]`. Writer stores the
value separately from its displayed text. Read `valueType` to see the type
and `text` to see the display. Setting `text` always writes a label, even
when it matches a number or formula result. Use `type=string` with
`value=01234` to keep the leading zero.

The CLI recognizes the following `--prop` spellings. JSON and Rust strings
stay text unless you specify `type`. Use a JSON number for a numeric cell,
or pass `type` with the value, for example
`{"type":"date","value":"2024-02-29"}`. The accepted types are `string`,
`number` (also `float`), `date`, `time`, `currency` and `percentage`.

| Assignment | Display | `valueType` |
|---|---|---|
| `value=42.5` | 42.5 | `float` |
| `value=2024-02-29` | 2024-02-29 | `date` |
| `value=09:30:00` | 09:30:00 | `time` |
| `value=12.5%` | 12.50% | `percentage` |
| `value=EUR 8.5` | EUR 8.50 | `currency` |
| `value=USD 101.01` | $101.01 | `currency` |

Use dates from 1582-10-15 onwards, clock times below 24 hours and
three-letter uppercase currency codes. Durations of 24 hours or more
are unsupported. Move footnotes and endnotes outside a cell before writing
a typed value because Writer drops those notes when it opens the file.

Changing a value of the same type keeps its number format, including
decimal places, grouping, currency placement and numeric date order.
If Litchi cannot reproduce a custom format, simplify it in Writer first.

Writer formula results must be numeric, including dates, times, percentages
or currency amounts. To write a formula, supply
its cached result in the same command. Litchi stores the Writer expression
without calculating it. For example, if A1 and B1 total 15, use

```sh
litchi set report.odt '/body/tbl[1]/tr[1]/tc[3]' --prop 'formula=SUM <A1:B1>' --prop value=15
```

You can also write `=A1+B1` or `SUM(A1:B1)`. Litchi converts references
to Writer syntax. Use existing, uncovered cells. Litchi reports circular
references, missing cells and unsupported expressions such as OpenFormula
under `formula`.

Changing an input clears dependent stored results and their displayed text
until Writer recalculates them. When you insert, remove or move a row,
column or cell, references follow the surviving cells, including references
from other tables. For example, inserting a column before A changes
`<A1>+1` to `<B1>+1` and preserves the result. Writer counts columns
`A` through `Z`, then `a` through `z`, then `AA`.

A copied row uses relative row references within its own table. References
to other tables stay fixed. Litchi clears results when the inputs may
have changed. A new blank inside a range counts as zero, so a sum can
stay the same while an average changes.

Writer marks a deleted address with `?`. Renaming a table also breaks
links that use its old name. For example, `<Prices.B2>` becomes
`<Prices.?>`. Set the new formula and its result together to repair a link.

A different value replaces the previous formula unless you also supply
`formula`. Dump warns when it can keep only the displayed text of a cell
with a custom number format or when flattening merges prevents replay
of a formula. A plain number takes one command. When the batch limit
leaves no room for more cells, the dump warns about the omitted values.

Word 2024 keeps the displayed text when it resaves an ODT table but drops
the typed values and formulas.

## ODT and FODT table grids

Use `cell` under a row and `column` or `row` under a table. Paths count
from one. An insertion index counts from zero.

```sh
litchi add report.odt '/body/tbl[1]/tr[1]' --type cell --index 1 --prop text=Tea
litchi add report.odt '/body/tbl[1]' --type column --index 0
litchi move report.odt '/body/tbl[1]/col[1]' --index 2
litchi remove report.odt '/body/tbl[1]/tr[1]/tc[2]'
litchi add report.odt '/body/tbl[1]' --from '/body/tbl[1]/tr[1]'
```

A new cell shifts the rest of its row right. The other rows gain a blank
at the right edge. Removing a cell shifts the row left and leaves a blank
at the end. In a one-row table it removes the column. Move a cell within
its row or a column within its table. Column paths count each copy of a
repeated declaration. A row or cell path names a stored element. Split
a repeated row or cell in Writer to edit an individual copy.

Inserting a row or column inside a merge extends it. Removing the first
row or column keeps the merged content in the first surviving slot.
A move that separates parts of a merge splits it into rectangles, keeping
the content once. Copy a row within its table with `--from`. The copy
keeps horizontal merges. For rows with named objects, notes or tracked
changes, copy in Writer so it can assign new identities. If a covered
cell contains text or fields, unmerge it in Writer before replacing it.

Dump replays a rectangular grid and warns when it omits merges.

## ODT list definitions

Numbering paths list common and imported body styles first, then header and footer styles, then generated body styles in creation order, while paragraph `numId` values count only body styles from zero.

## ODT and FODT page layout

At `/`, read or set `pageWidth`, `pageHeight`, `orientation`, `marginTop`,
`marginBottom`, `marginLeft`, `marginRight`, `columns`, `columnSpace`,
`columns.separator`, `pageNumFmt` and `direction`. The root uses the first
master page declared in the document. The first paragraph can select a
different master through `style:master-page-name`. All masters sharing
the edited layout change together.

With a header, `marginTop` measures the distance from the page edge to
the header. Without a header it measures the distance to the body text.

In Writer, `mirrorMargins` enables facing pages and `marginGutter` sets the
binding offset within the page margin. Word ignores these two ODT settings.

LibreOffice can save individual column widths. Those layouts keep their
column count and gap. A single column can store a gap for later use.

### Headers and footers

Add a `header` or `footer` under `/` on the first master page. Use
`type=default` for all pages, `type=even` for left pages or `type=first`
for the first page. Writer needs a default region for the other variants
to appear. Adding a variant first creates an empty default if needed.

Read or set `text`, `type`, `align`, `direction` (`ltr` or `rtl`), `font`,
`size`, `bold`, `italic` and `color` on paths such as `/header[1]` or
`/footer[@type=even]`. When adding a region, use `field` to append a live
`page`, `numpages`, `date`, `author`, `title`, `time` or `filename` field
after the text. In the text of a new region, a line feed starts a new
paragraph and U+000B breaks the line. Replacing text that contains a field
is refused. You can still change its formatting. A dump replays the
paragraphs of the visible regions of the first master page with uniform
formatting, and a single trailing field if the region has one paragraph. It
warns about everything else, such as lists, tables, links and mixed
formatting.

### Notes and links

Add a `footnote`, `endnote` or `hyperlink` under a paragraph such as
`/body/p[1]`. The new element follows the existing content of the paragraph.

- **Notes:** besides `text`, set `font`, `size`, `bold`, `italic`, `color`,
  `underline` (`single` or `none`), `align` and `direction`. `font.latin`,
  `font.ea`, `font.cs`, `bold.cs`, `italic.cs` and `size.cs` override the
  general setting for one script. The note number keeps its own formatting.
  A note inside a note or comment is refused.
- **Links:** give `url`, or `anchor` for a bookmark in the same document.
  `tooltip`, `rStyle`, `color`, `font`, `size`, `underline` (`single` or
  `none`), `bold` and `italic` are optional. To change the formatting of an
  existing link, set it on the runs of the link.

A dump keeps one paragraph per note with the formatting that all its text
shares, and warns when a note or link has more. A note or link with more
than 1 MiB of text is left out with a warning.

### Page and column breaks

Add a `pagebreak` under a paragraph or heading. A break goes after the
paragraph by default. Index zero places it before the paragraph. Choose
`page` or `column` with `type` or `breakType`. Query `break` or set
`breakType` on a path such as `/body/p[1]/break[1]`. Writer stores a single
hard break on a paragraph, so a second break is refused.

For a paragraph edit, use `breakBefore` and `breakAfter` with the same two
values. The existing boolean `pageBreakBefore` also works. Paragraph edits keep
the master page of the selected style. Dumps warn when the page style or
page number restart cannot be preserved. ODT cannot put a hard break in
the middle of a run.

When an element rebinds a namespace prefix or introduces a local alias
for a break or comment namespace, use the existing `pageBreakBefore` flag.
The extended break commands are unavailable in these documents.

### Comments

Add a `comment` under a paragraph and edit it at a path such as
`/body/p[1]/comment[1]`. You can set `text`, `author`, `initials`, `date`
(an ISO date or date and time) and `done` (also accepted as `resolved`).
To reply, pass the original comment's numeric `id` as `parentId` on add.
`anchoredTo` reports the path containing the start marker.

By default a comment marks a point at the end of its paragraph. Pass
`range=true` to cover the paragraph. `runStart` and `runEnd` count the runs
before each marker, with zero at the paragraph start. For example, adding
a comment under `/body/p[1]` with `runStart=1`, `endParagraph=2` and
`runEnd=3` covers the rest of the first paragraph after its first run and
the first three runs of the second. Removing the comment removes both
markers and keeps the text they enclose. A dump keeps one unformatted
paragraph per comment. When a range cannot be represented exactly, replay
keeps a point comment and the dump warns. Dumps omit headings, including
their comments and breaks, with a warning.

If an element changes a namespace prefix or uses a local alias for a
comment namespace, you can still add a plain comment and edit its text.
Extended comment fields and ranges are unavailable. Removing a paragraph
leaves any comment marker in a different paragraph in place. This can leave
an end marker without its start.

LibreOffice keeps reply threads and the resolved state. Word 2024 imports
ODT replies as separate comments and discards the resolved state on save.

## Tracked changes in ODT and FODT

Use `query revision` or `view annotated` to see each changed region in
declaration order. The path `/revision[1]` names the first one. Its `type`
is `ins`, `del` or `format`. The text of a deletion comes from the saved
content. Insertions and formatting changes normally show the text between
the live marks. The author and date appear when the document supplies them.

Writer can store several changes in the same region. The listing shows
the outer change first. For example, rejecting a deletion of inserted
text can expose the earlier insertion. Rejecting all changes discards
both layers.

```sh
litchi query draft.odt 'revision[@author=Ada][@type=del]'
litchi get draft.odt '/revision[1]'
litchi set draft.odt '/revision[1]' --prop action=reject
litchi set draft.odt '/revision[@author=Ada]' --prop action=accept
litchi set draft.odt /revision --prop action=accept
```

An unnumbered path reviews all matching changes. Query again after an
edit because the remaining changes are renumbered. The listing covers the
body. If headers or footers have their own changes, the listing warns you
and a review of all changes stops before writing. Review those changes in
Writer first. Use Writer for protected changes, overlapping marks that
cannot be separated and missing prior paragraph settings. A dump
recreates the visible text and warns that it omits the revision history.

## Pictures in binary Word documents

Add a `picture` to a paragraph in the body, a table cell, a header, a footer
or a note. Supply `src` as a file path or a base64 `data:` URI. PNG, JPEG
and TIFF keep their encoding. Litchi embeds compatible bottom-up RGB,
RLE8 and 16-bit bitfield BMPs with a 40-byte header as DIBs. It converts
other BMPs and the first frame of a GIF to PNG so Word can display them.

```sh
litchi add report.doc '/header[1]/p[1]' --type picture --prop src=logo.png --prop width=3cm --prop alt="Company logo"
```

Set both `width` and `height` to choose the display size, or one to keep the
aspect ratio. Each dimension must fit in 1 to 32,767 twips. Without a size,
Litchi uses 96 pixels per inch and shrinks the picture to fit inside the page
margins and the available width of a table cell. Supply a size when a header
or note has no single page layout. Use `crop=5` to trim 5% on every side or
`crop=10,0,5,0` for separate left, top, right and bottom percentages.
You can also specify individual edges with `cropLeft`, `cropTop`,
`cropRight` and `cropBottom`. Read the result at a path such as
`/header[1]/p[1]/picture[1]`.

A DOC dump keeps inline pictures it can replay. If pictures would displace
tables or comments, the dump keeps those first. A warning gives the number
of skipped pictures and the first affected location.

On an existing inline picture, `set` changes only the dimensions and crop
edges you supply. Replacing `src` keeps the display size, cropping and alt
text unless you also set them. Move a picture to a paragraph with `--to`,
place it beside a run or picture with `--before` or `--after`, or copy it
with `add --from`.

```sh
litchi set report.doc '/body/p[1]/picture[1]' --prop src=logo.png --prop width=3cm --prop cropLeft=5
litchi add report.doc '/body/p[2]' --from '/body/p[1]/picture[1]'
litchi move report.doc '/body/p[1]/picture[1]' --to '/header[1]/p[1]'
litchi remove report.doc '/body/p[2]/picture[1]'
```

A floating picture has `floating=true`. You can change its `alt` text and
remove it when it has an independent body anchor. Replacing a floating
bitmap requires an unshared image of the same format and encoded length.
Edit an embedded object through its owner. Its preview cannot be edited as
an independent picture.

## DOC watermarks

Use `/watermark` or `query watermark` to read the first named WordArt or
picture watermark in header order. Editing or removing it applies to all
header copies. Use an opaque RGB fill, a font name of up to 31 UTF-16 code
units and a rotation in degrees. For text, `size` sets the font size in
points. Set `opacity` from zero (transparent) to one (opaque), or use a
percentage such as `25%`. The frame's `width` and `height` are lengths
before rotation.

```sh
litchi add report.doc / --type watermark --prop text=Draft
litchi get report.doc /watermark
litchi set report.doc /watermark --prop text=Draft --prop color=#446688 --prop font=Arial --prop rotation=315
litchi set report.doc /watermark --prop size=24pt --prop opacity=0.25 --prop width=350pt --prop height=121pt
litchi remove report.doc /watermark
```

Adding a text watermark covers default, first and even pages. Later
sections keep their links to earlier headers. A picture watermark supports
resizing, rotation and removal. DOC-to-DOCX conversion keeps text and
picture watermarks in their owning headers. A DOC dump can restore one
uniform text watermark. It warns when it skips picture or mixed watermarks.

## DOC embedded objects

Use `query ole` to find objects in paragraphs and text
boxes. Paths such as `/body/textbox[N]/ole[M]`, `/header[N]/textbox[M]/ole[K]`
and `/footer[N]/textbox[M]/ole[K]` count objects across all paragraphs
of the selected box, starting at one. You can save an object from a text box
with `get --save`. To remove it, edit the text box in Word.
The `ole` node reports the program ID (`progId`), display name (`name`),
link status (`linked`), and the stored preview's `width` and `height`
when available. `display` distinguishes an icon from a content preview.
`fileSize` is the byte length of the package or the main data stream
of a recognized native object. A saved compound file also includes its
directory and supporting streams.

```sh
litchi query report.doc ole
litchi get report.doc '/body/p[7]/ole[1]' --save workbook.xlsx
litchi remove report.doc '/body/p[7]/ole[1]'
```

Extraction never follows links. Removing an inline object deletes its field
and preview. This works in the body, including cells such as
`/body/tbl[1]/tr[1]/tc[1]/p[1]/ole[1]`, and in headers, footers, footnotes,
endnotes and comments. For example, use
`/footnote[1]/p[1]/ole[1]` for the first object in the first paragraph of
the first footnote. Shared storage stays until the last reference is removed.
If a tracked change overlaps the object, accept or reject that change
before removing the object. A dump warns about omitted objects.
Save attachments separately before replaying the document.

### Embedded charts in DOC

Use `query chart` to find Microsoft Graph charts and chart sheets in
embedded Excel chart objects. Each chart belongs to its `ole` field.
A worksheet attachment remains an `ole` node. Litchi never follows links.

```sh
litchi query report.doc chart
litchi get report.doc '/body/p[9]/ole[1]/chart[1]'
litchi query report.doc 'chart > series'
litchi query report.doc 'chart > axis'
```

These nodes are read-only. A chart reports its stored `title`, `chartType`
and `seriesCount`. Series include the name, categories and comma-separated
values when available. Select an axis by position or by a unique role,
such as `axis[@role=value]`, to read its title and explicit scale settings.
Save the parent object with `get --save` to keep the workbook separately
from a dump. A chart that cannot be read is listed without properties. Use
`get` with its path to see the reason.

## DOCX pictures

Add a `picture` below a paragraph with `src`, a file path or a base64 `data:`
URI. These properties go beyond its size, crop and placement:

| Property | Use | Value |
| --- | --- | --- |
| `id` | get | the picture's drawing identifier in Word |
| `contentType` | get | the embedded image's MIME type, such as `image/png` |
| `fileSize` | get | the embedded image's uncompressed size in bytes |
| `decorative` | add, set, get | `true` tells screen readers to skip the picture |
| `link` | add, get | the address a click opens, or `#` and a bookmark name |
| `effectExtent` | add | `left,top,right,bottom` in EMUs, the space effects take around the picture |
| `fallback` | add | a PNG, JPEG or other raster image for readers that cannot show the SVG image in `src` |

For SVG pictures, `contentType` and `fileSize` describe the raster fallback.
An SVG picture without a `fallback` is transparent in readers that do not
support SVG. Setting `src` to a raster image removes the SVG. Setting it to
a new SVG replaces both the vector and the fallback with the new SVG and
a transparent PNG. Setting the same SVG again keeps its existing preview.
The picture keeps its size, crop, alt text and link.

## DOCX breaks and list levels

A `break` in a paragraph has a `breakType` of `page`, `column` or
`textWrapping`, which you can set when you add the break or later. `type` is
accepted for a new break too.

A new `level` of an `abstractNum` takes `direction`, `ltr` or `rtl`, for lists
in languages written from right to left.

Dumps carry the lists of paragraphs and styles: every definition and instance
in use, with its levels, formats, indents, fonts and restarts. A replay gives
a list a new number where the document already uses its old one. Dumps warn
about what they leave out, such as picture bullets, custom number formats,
number fonts for other scripts and links to paragraph or numbering styles. Lists that share
one definition but have levels of their own count separately after a replay.

## DOCX paragraph text and contents tables

On a paragraph, `font.latin`, `font.ea`, `font.cs`, the theme fonts
(`font.asciiTheme`, `font.hAnsiTheme`, `font.eaTheme`, `font.csTheme`),
`size.cs`, `bold.cs`, `italic.cs`, `underline.color` and `rStyle` format all
of its text. Reading one returns a value only when all the text has it.

`title` on a `toc` is the heading of a contents table. Set it to add or change
the heading, and to `null` to remove it.

## DOCX embedded objects

Add an `ole` to a paragraph, or to `/body` for a paragraph of its own. `src`
is the path of a file or a base64 `data:` URI. The program that opens it
normally follows from the file. Word keeps DOC, XLS and PPT files as
native objects. A compound file with an Office Open XML name, media type
or `progId` uses a Windows `Package` so Word keeps it on save. This includes
password-protected files, rights-managed files and an XLS renamed to XLSX.
Leave `progId` unset to use the automatic choice. A wrapped file keeps
the `Package` ProgID even if you specify another program. To repair an
older object, set `src` to the original file again before saving in Word.

When adding or replacing an Office Open XML archive, Litchi uses the
type declared by its main part, even if `contentType` or `embedExt`
specifies a different type. For example, a workbook named
`figures.zip` or `figures.xls` is embedded as an XLSX workbook. To keep
the original file name, use `oleKind=object` on insertion. This also lets
you attach an incomplete ZIP as a file. Selecting a legacy program such
as `Excel.Sheet.8` for an XLSX workbook also packages the workbook.

As with PDFs, text files and other attachments, the package stores the
file name and the original bytes. Ordinary ZIP archives and OpenDocument
files are packaged this way too. To store a ZIP directly, specify
`oleKind=package` when adding the object. For a Windows `Package`, `get`
reports the stored part’s size and content type. The original file name
and bytes are inside its `Ole10Native` stream.

```rust
use litchi::{props, ElementKind, Key};

fn main() -> Result<(), Box<dyn std::error::Error + Send + Sync>> {
    let file = litchi::create(litchi::FileFormat::Docx)?;
    let notes = "data:text/plain;base64,TGl0Y2hp";
    let added = file.add("/body", (ElementKind::Ole, props! {
        Key::wire("src") => notes,
        Key::wire("embedExt") => "txt",
        Key::wire("width") => "4cm",
    }))?;
    let path = added.path.to_string();
    let file = added.into_file();
    let file = file.set(path.as_str(), props! { Key::wire("height") => "2cm" })?;
    let _document = file.to_bytes()?;
    Ok(())
}
```

An object is shown as a picture. `preview` gives that picture, and without one
the object gets a plain placeholder. When you change `src`, the object keeps
its picture until you open and save it in Word. `contentType`, `embedExt` and
`oleKind` say what a new file is when its name does not. Reads report the
program, size, content type and file size, never the file itself. Removing an
object also removes its file and picture, unless something else uses them.

## DOCX dump replay

Replay the entire batch, starting with its version declaration. A newly
created DOCX gives the closest match. Keep the `import` item of type `wordStories` together
with the preceding commands. It inserts the WordprocessingML blocks that
hold fields, bookmarks, controls, smart tags, links, pictures, embedded
objects, shapes, nested tables and column spans at their original positions. Tracked
changes retain their authors, dates and deleted text. The import also
carries headers, footers, notes and comments with their formatting and
references. Several references to the same media part share one payload.

A styled table can travel as one block with its original grid and table
look. Word applies borders, cell margins, shading and conditional formats
such as first-row and banded-row styles from the shared definitions.
The dump also keeps the final page size, margins, default typography and
Word compatibility mode when they fit. If the ordinary cell commands would
exhaust replay history, tables and numbered paragraphs can travel together.

Schema and capabilities reports identify this batch-only item as
`batchReplay`. The separate `import` verb describes worksheet import.
You can start from a template with your own styles, fonts and language.
Replay keeps customized definitions and fills in missing styles and
defaults. A warning names each conflicting style retained from the
destination. A dump with independent tables can append to an existing
body without replacing its final section. Replay warns when it keeps the
destination page layout. A wide table can extend beyond a narrower page.
Use a blank document to retain the original layout or when the dump brings
headers or footers that depend on that section.

The item targets `/`. Its `props` keys can appear in any order.

- `block/N` holds a Word block at its one-based position in the rebuilt
  body. `section` holds the final section properties.
- `styles` and `theme` hold the shared Word style and DrawingML theme
  definitions. An `absent` value for `styles`, `theme` or `settings`
  leaves the corresponding defaults to Word. Replay can replace or
  remove only unmodified template parts. A numbered `settings` value
  selects the compatibility mode for a new document, with `,even` when
  even pages have separate headers or footers.
- `header/ID`, `footer/ID`, `footnotes/ID`, `endnotes/ID` and `comments/ID`
  hold the related XML parts. For a simple text watermark, edit `text` to
  change the shared label.
- `media/N.ext` and `embeddings/N.ext` carry a single base64 picture or
  embedded file per part. Embedded files include a data URI prefix.
- `image/OWNER/ID`, `ole/OWNER/ID` and `package/OWNER/ID` point to those
  payloads. `link/OWNER/ID` carries a web or mail link. The owner is
  `body` or a story ID.

Review the source before opening the result in Word. Replay checks part
types, references and payloads together. File links and Office files of a
macro-enabled type are excluded, but an embedded file is otherwise carried
unchanged and its contents are not checked. Invalid or unused references fail
the whole item.
Best effort can still apply independent commands. If related content is
unreadable, unsupported or exceeds 4 MiB, 128 package parts or the replay
budget, the dump warns and uses ordinary text and formatting commands
for affected blocks. That fallback omits runs in deletions and at the
source of moves. Charts and SmartArt diagrams are omitted.

## DOC and DOCX section breaks

Adding a `section` under `/body` or `/` appends a break after the existing
content. The new break copies the final section’s layout, headers and footers.
Properties supplied with the break apply to the content **before** it.
The final section keeps its original settings for content added later.

In DOC, the first text added after a break goes into the empty paragraph
behind it, so Word shows no extra blank line. The paragraph number stays the
same, and its text starts with a line feed that stands for the break. You can
change the text and its formatting, move it or remove it. `move` puts the
break that ends `/section[N]` at another paragraph boundary, and `remove`
joins the section with the following one, whose layout applies.

A break added under a paragraph, as in `/body/p[3]`, goes to the end of its
text. The paragraph mark then starts the new section as an empty line, and
text added later follows below that line. Add the break under `/body` to avoid
it. A break that stands directly before a table counts as a paragraph of its
own, which you cannot edit, move or add anything to. `move` with `--before` or
`--after` puts a paragraph on the named side of a table. Find and replace and
template merges search the text on each side of a break separately.

New breaks can only be appended. The default `nextPage` break can leave a blank
last page until you add more content. To change the existing layout without
adding a break, set properties on `/section[N]`, where `N` is the one-based
section number. For example, after adding the first break, set
`type=continuous` on `/section[2]` to let the following content continue on
the same page when the layout allows it.

Selectors visit each section once, in document order. Only the final section
is a child of `body`, so `body > section` selects it. DOC accepts
`/body/section[1]` for that section and returns its `/section[N]` path.
Wildcards such as `/body/*` include it too, and a section takes no paragraph
properties or text. To edit paragraphs, select them by type, for example with
`/body/p:contains(Total)`.

## DOCX final section settings

You can also edit the **final section** by setting these properties on
the document root `/`.

- Use `pageWidth`, `pageHeight` and `orientation` for the page size.
- Use `marginTop`, `marginBottom`, `marginLeft`, `marginRight`,
  `marginHeader`, `marginFooter` and `marginGutter` for page spacing.
- Use `columns.equalWidth` and `columns.separator` for columns, and
  `docGrid.type`, `docGrid.linePitch` and `docGrid.charSpace` for the grid.
- Set `sectPr=present` to create an explicit final section if one is missing.

Reading `/` leaves the document body unopened and omits these properties.
Use the section path to read the layout. For example, to change the final
section and check the result, run

```sh
litchi set report.docx / --prop orientation=landscape --prop marginTop=2cm --out wide.docx
litchi get wide.docx '/section[last()]' --depth 0
```

## DOCX footnotes and endnotes

Add a `footnote` or `endnote` with `text` under a body paragraph or run.
Edit an existing note by position at `/footnotes/footnote[N]` or
`/endnotes/endnote[N]`. For plain notes, `align` and `direction` apply to
every paragraph. Run formatting leaves the reference mark unchanged.

On add or set, `font` supplies the general font. Override individual scripts
with `font.latin`, `font.ea` (East Asian) and `font.cs` (complex script).
Likewise, `bold.cs`, `italic.cs` and `size.cs` override `bold`, `italic` and
`size` for complex scripts. The specific setting wins in either order.

## DOCX content controls

Use `add` with `--type sdt` on a paragraph to append a control. To wrap
existing text, use a run path or give a paragraph and a unique, case-sensitive
`find` value. A match can span adjacent text runs. Their formatting stays
with the text. Select plain runs outside field results, links, revision
wrappers and other controls.

```sh
litchi add report.docx '/body/p[1]' --type sdt --prop type=text --prop text=Draft
litchi add report.docx '/body/p[2]/r[1]' --type sdt --prop type=date --prop format=yyyy-MM-dd
litchi add report.docx '/body/p[3]' --type sdt --prop type=dropdown --prop find=Blue --prop items=Blue,Red
litchi add report.docx '/body/p[4]' --type sdt --prop type=checkbox --prop find=Approved --prop checked=true
```

A checkbox keeps the selected label and puts the box before it. If the
selection already contains a single ☒ or ☐, the control uses that symbol
and sets it to the requested state. Read the resulting inline control at
`/body/p[N]/sdt[M]`. The runs outside it keep their order.

Read `/body/sdt[N]` to inspect the displayed text, control type, lock,
placeholder state and, where applicable, choices, stored selection, date
settings or checkbox state. Set `alias` to change the display name and
`tag` to change the identifier used by applications. These edits preserve
the displayed text and stored value. Changing either property requires
an unlocked control with no data binding. Set `lock=unlocked` in a
separate edit before renaming a locked control.

## Headers, fields and notes in binary Word documents

Add a `header` or `footer` at `/` for the last section or at `/section[N]`
for another one. `type` is `default`, `first` or `even`, and a section holds
one of each. A section without its own shows that of the section before it.
Adding a `first` header switches on `titlePage`, and an `even` one
`evenAndOddHeaders`. `text`, `align`, `direction`, `font`, `size`, `bold`,
`italic`, `underline` and `color` work on add and set. On add, `field`
appends a field such as `page` or `numpages` to the text. For example,

```sh
litchi add report.doc / --type header --prop text="Annual report" --prop align=center
litchi add report.doc / --type footer --prop text="Page " --prop field=page
litchi add report.doc /body --type p --prop text=Overview --prop outlineLvl=0
litchi add report.doc '/body/p[last()]' --type footnote --prop text="Unaudited figures."
litchi add report.doc /body --type toc --prop title=Contents --index 1
litchi refresh report.doc
```

You can also edit the paragraphs and runs inside, such as
`/header[1]/p[1]/r[1]`, and add fields and line breaks to them. Links go
into body paragraphs only.

A `field` goes into a paragraph and takes `fieldType` with its operands, or
the whole code in `instruction`, as in DOCX. It stores the given `text` as
its result, or a placeholder until you run `refresh` or update the field in
Word. Set a field at `/field[N]`. A `hyperlink` accepts `rStyle`, `color`,
`font`, `size`, `underline`, `bold` and `italic` on add.

A `toc` takes `levels`, `title`, `hyperlinks` and `pageNumbers`. `refresh`
builds its entries from the headings and outline levels. Page numbers need
a word processor.

Add a `footnote` or `endnote` with `text` under a body paragraph or run, and
edit it at `/footnote[N]` or `/endnote[N]`. Later notes are renumbered. The
keys are those of DOCX notes. Add a `break` with `type` `page`, `column` or
`line` to a paragraph, and set `breakType` to change it. The binary format has no positional tabs, so `ptab`
is refused.

DOC dumps recreate headers, footers, fields, links, notes, breaks and
contents tables. A warning names what a dump leaves out. If the commands for
them would exceed the limits of one replay, the dump omits them and says so.

## RTF document properties

When a document property exceeds the RTF decoder's text limit or would
bring the retained information text above 1 MiB, the reader skips that
property and records its offset in the tolerance report.

Read or edit the properties at `/`. To select a document by author, use
`document[author=Ada]`. Use JSON `null` in a batch to clear a property.

```sh
litchi set report.rtf / --prop author=Ada --prop 'title=Annual report' --prop 'keywords=sales, annual'
litchi get report.rtf / --depth 0
```

| Property | Values |
|---|---|
| `title`, `subject`, `author`, `category`, `lastModifiedBy` | Single-line text |
| `description` | The comment shown in Word's document properties |
| `extended.manager`, `extended.company` | Single-line text, also settable as `manager` and `company` |
| `keywords` | A list or text separated by commas or semicolons |
| `revisionNumber` | A whole number from 1 to 31681, returned as text |
| `created`, `modified` | RFC 3339 or zone-less ISO 8601 dates and times from 1900 through 2411, to the minute |

Word keeps 255 UTF-16 units per text property, including the separators
between keywords, and 256 for `description`. RTF carries no time zone.
Litchi converts offsets to UTC, treats zone-less times as UTC and returns
times with a `Z` suffix. Changing a property leaves `modified` alone unless
you set it. Dumps warn when a value cannot be replayed.

## Tracked changes in RTF documents

Use `query revision` to list changes in source order across body
paragraphs, table cells, headers, footers, footnotes and endnotes. This
includes hyperlink labels, field results, text boxes and equations.
`get /revision[1]` shows the first change, including deleted text and
the author and local date and time when available. The `type` is
`ins`, `del`, `moveFrom`, `moveTo` or `format`. A paragraph formatting
change or row end can have empty `text`.

Set `action=accept` or `action=reject` on one path or on `/revision`
to review all changes. Selecting either end of a named move reviews
both ends. Rejecting a formatting change restores the saved character
or paragraph properties. Discarding a tracked label keeps the link.
When the field itself is tracked, discarding it removes its result too.
Discarding a tracked row removes the row, including in inner tables
and tables with merged cells.

Review overlapping changes or incomplete saved formatting in Word.
A bulk or filtered review leaves such changes in links, fields, text
boxes, equations and paragraph formatting as they are. It warns about
them and about unlisted changes that remain, such as cell revisions. Run the query again after editing because the
remaining changes are renumbered.

```sh
litchi query draft.rtf revision
litchi set draft.rtf '/revision[@author=Ada][@type=del]' --prop action=reject
```

Use `query permStart` to read the text covered by each editing permission
and its `id` when present. These ranges are read-only. Dumps omit
permissions and revision marks with a warning.

## Bookmarks in RTF documents

Add a bookmark under a body paragraph. With just a name it marks a
position. Giving `text` inserts a plain run between the markers. RTF
uses the name as the identifier at both ends, so the read-only `id`
changes when you rename the bookmark.

```sh
litchi add report.rtf '/body/p[1]' --type bookmark --prop name=Intro --prop text=Introduction
litchi get report.rtf '/bookmark[@name=Intro]'
litchi query report.rtf 'bookmark[id=Intro]'
litchi set report.rtf '/bookmark[1]' --prop name=Opening
litchi move report.rtf '/bookmark[@name=Opening]' --to '/body/p[2]'
```

RTF bookmark names can contain 1 to 255 UTF-8 bytes. Hidden names such
as `_Toc1` are valid. Braces, backslashes and control characters are
not allowed. A name in any story, including a header or a field result,
is already taken. Renaming leaves field instructions unchanged. The CLI
and batch results warn how many REF, PAGEREF, NOTEREF and local HYPERLINK
fields still refer to the old name.

Use a numbered path when a source repeats a name. A move transfers a
point or an isolated plain label with both markers. Removing a bookmark
leaves the text in place.

Dumps can replay a bookmark around plain text at a paragraph edge. If
the label uses a named font or the document has a stylesheet, theme or
language default, the dump keeps the text and its formatting, omits the
bookmark and issues a warning. This is common in files saved by Word.
Point bookmarks have no label and are unaffected by these settings.

## Legacy form fields in RTF documents

Use `view forms` to list existing text inputs, check boxes and drop-downs.
Select a control by position or by its name. The first list item has
`result=0`. A check box reports its current state in `checked` and its
initial state in `default`.

```sh
litchi view survey.rtf forms
litchi query survey.rtf 'formfield[checked=true]'
litchi set survey.rtf '/formfield[@name=City]' --prop text=Boston
litchi set survey.rtf '/formfield[2]' --prop checked=true
litchi set survey.rtf '/formfield[3]' --prop items=East,West --prop result=1
litchi remove survey.rtf '/formfield[3]'
```

Use `text` or `value` to fill a regular text input or select an entry by
its label. In an unprotected document you can also rename a field with
`name`, change `enabled` or replace its list of up to 25 choices. Use up
to 20 characters for a field name and 255 for each choice. A document
protected for form filling accepts only value changes on enabled fields.
Use Word to insert a field or change its type. A dump warns when it omits
form controls. Form fields inside text boxes are not listed.

## Embedded and linked objects in RTF documents

Use `/ole[N]` to address objects in source order across the body, table cells,
headers, footers, notes, comments, list labels, text boxes and field results.
An object in a text box counts once, and removing it also removes it from the
copy of the box for older programs. The first object is `/ole[1]`. Check `progId` for the application and `linked` for
an external reference. Tracked insertions appear in the list. Rejecting a
deletion restores the object and its preview. Accepting a deletion or
rejecting an insertion removes both.

Move or swap a body paragraph to take its embedded objects with it.
To copy the paragraph with its objects and their previews, use
`litchi add report.rtf /body --from '/body/p[7]'`.

```sh
litchi query report.rtf ole
litchi get report.rtf 'ole[linked=false]' --save attachments
litchi remove report.rtf '/ole[1]'
```

Extraction keeps a packaged file's name when available and never follows a
link. `fileSize` reports the size of the packaged file or a known native
data stream in bytes. Removing an object also removes its cached
preview. Dumps warn when they omit objects.

## Hyperlinks in RTF documents

Add a `hyperlink` under a body paragraph. Use `url` for a file or web
address and `docLocation` for a place inside that document. For a link
within the current document, use `anchor` on add. RTF uses the same
location for both, so setting `docLocation` also updates `anchor`.

```sh
litchi add report.rtf '/body/p[1]' --type hyperlink --prop url=https://example.org/report --prop docLocation=Summary --prop text=Details
litchi set report.rtf '/body/p[1]/hyperlink[1]' --prop 'color=#123456' --prop underline=double
litchi query report.rtf 'hyperlink[docLocation=Summary]'
```

Use `text` for the displayed label. Read and set `font`, `size`, `bold`,
`italic`, `color` and `underline` on the link. Sizes use half-point
increments. Colors accept opaque RGB or `auto`. Reads show the first
displayed run. Formatting changes apply to all displayed runs. Replacing
a mixed label with `text` uses the first displayed run’s formatting for
the entire new label. Bookmarks, notes and comments inside the link
keep their original groups. You can change the target of a link whose
label contains an equation, object result, shape, nested field or Unicode
alternative. Edit the label itself in Word to preserve those parts.
A dump warns about mixed formatting, extra field switches and tracked
changes. It omits hidden and deleted text and skips links where a drawing
and a deletion cannot be separated.

Changing the displayed label leaves hidden text and tracked deletions
in the link intact. Markdown can include hidden characters in the cached
label. It leaves out deleted text.

## Tracked changes in RTF documents

Ordinary reads show the current text, including in field results, table
cells, headers, footers, notes, comments and text boxes. Saving an RTF file
preserves its change history. A dump omits deleted fields and their link
addresses. It warns when it skips a text box.

DOC and DOCX conversions can keep deleted text as revisions. When a field
was deleted, rejecting the deletion can restore its saved text. Keep the
original RTF to recover the field instruction, its pictures or objects, or
a deleted note or comment. A word marked both inserted and deleted stays
out of the text on either review decision.

Conversions use the current text of text boxes. They can lose character
formatting and insertion marks in field results and secondary stories.
Binary DOC also omits deletion history in headers, footers, notes and
comments.

## Headers and footers in RTF documents

Add a `header` or `footer` at `/` for the last section or at `/section[N]`
for another one. `type` is `default`, `first` or `even`, and a section holds
one of each. Files can also hold an `odd` header, which takes the same place as
the `default` one, so change or remove it instead of adding another. A `first`
header or footer gives the section a different first page. An `even` header
or footer switches on facing pages throughout the document. For example,
adding an even footer also hides the default header on even pages. Add an
even header with the same text if you want it on both pages.

`text`, `align`, `direction`,
`font`, `size`, `bold`, `italic` and `color` work on add and set. On add,
`field` appends a field such as `page` or `numpages` to the text.

```sh
litchi add report.rtf / --type header --prop text="Annual report" --prop align=center
litchi add report.rtf / --type footer --prop text="Page " --prop field=page
```

You can edit the paragraphs and runs inside, such as `/header[1]/p[1]/r[1]`,
and add fields, links and pictures to them. Styled text runs beside fields can
be edited when their source boundaries are unambiguous. The field instruction
and cached result stay intact.

Set `text` on a header, footer, footnote or endnote to replace the whole
story. Separate paragraphs with line feeds. Inline pictures, fields and
page breaks stay between the surrounding runs. Table cells have their own
text. Use a path such as `/footer[1]/tbl[1]/tr[1]/tc[2]` to edit a cell or
`/footnote[1]/p[2]` to replace a single paragraph.

Add a `section` at `/` with a zero-based `--index` counting the preceding body
paragraphs. The first section starts at zero. Add subsequent sections in
document order. Dumps use these boundaries for page settings and the headers
and footers of each section.

## Notes, comments and lists in RTF documents

Add a `footnote` or `endnote` to a body paragraph to put its reference at the
end. Use `--index` to count the runs before the reference, or add the note
directly to the run it should follow. Word numbers the references. At
`/footnote[N]` or `/endnote[N]` you can set text and formatting, add a
paragraph or remove the note with its reference.

```sh
litchi add report.rtf '/body/p[1]' --type footnote --prop text="Source" --prop italic=true
litchi add report.rtf '/body/p[1]' --type comment --prop text="Check this" --prop author=Ada --prop initials=AB
litchi add report.rtf '/body/p[2]' --type pagebreak --prop breakType=column
litchi set report.rtf '/body/p[3]' --prop listStyle=ordered --prop start=5
```

Comments use `/comments/comment[N]`. Their `date` accepts an ISO timestamp
with minute precision or the packed decimal date that RTF returns.
A `pagebreak` defaults to a page break. Use `type` or `breakType` to select
`page`, `column` or `line`. To start a paragraph on a fresh page, set its
`pageBreakBefore` property.

For paragraph additions and edits, `listStyle` accepts `bullet`, `ordered` or
`none`. Use `numId` to select an existing list, `numLevel` for a level from
zero through eight, and `start` to restart numbering. New tables can take
`align` and an `indent` in twips.

Add an `abstractNum` under `/numbering` to define a nine-level list.
Use `format` for the number format, `text` for the first label, `start`
for its starting value and `indent` for the left indent in twips.
A new `num` takes the definition’s `id` as `abstractNumId`. Its own
`id` is the `numId` to use on paragraphs. These IDs can differ from the
one-based positions in paths. Selecting a list with `numId` copies the
level’s left and first-line indents to the paragraph. Separate paragraph
settings take precedence, including an explicit `indent=0pt` or
`firstLineIndent=0pt` in the same command. Changing the level later leaves
existing paragraph indents in place. Setting `listStyle=none` clears each
indent that still matches the level.

```sh
litchi add report.rtf /numbering --type abstractNum --prop id=12 --prop format=upperRoman --prop 'text=%1)'
litchi add report.rtf /numbering --type num --prop id=9 --prop abstractNumId=12
litchi set report.rtf '/body/p[1]' --prop numId=9
```

For the first definition and instance, use
`/numbering/abstractNum[1]/level[1]` to set `numFmt`, `lvlText`, `start`
or `indent`, and `/numbering/num[1]` to restart the first level with
`start`. The label can use `%1` through the current level, up to `%9`.
A bullet takes one character. Remove unused instances before removing
their definition. Older `\pn` numbering belongs to an individual
paragraph. It has no shared definition or instance to edit at these paths
and stays in the source when editing the modern lists.

## Section settings in binary Word documents

Use `/` to set document properties and layout together. For example, this
command changes the title, switches on mirrored margins and sets a half-inch
default tab interval in one edit.

```sh
litchi set report.doc / --prop title="Annual report" --prop mirrorMargins=true --prop defaultTabStop=720
```

| At `/` | Values |
|---|---|
| `title`, `subject`, `author`, `description`, `category`, `lastModifiedBy` | Text |
| `keywords` | A list or text separated by commas or semicolons |
| `created`, `modified`, `revisionNumber` | RFC 3339 timestamps for the dates and a whole number for the revision |
| `extended.application`, `extended.company`, `extended.manager`, `extended.template` | Text |
| `extended.pages`, `extended.words`, `extended.characters`, `extended.totalTime` | Read-only saved statistics, with total editing time in minutes |
| `mirrorMargins`, `autoHyphenation`, `evenAndOddHeaders` | Boolean settings for the whole document |
| `defaultTabStop` | A length or a whole number of twips, up to 32767 |
| `docGrid.type` | `default`, `lines`, `linesAndChars` or `snapToChars` |
| `docGrid.linePitch`, `docGrid.charSpace` | Line height in twips (1–31680) and character pitch adjustment in 1/4096 point units (−670925 to 6488064) |

The grid keys at `/` read and edit **only the final section**. Enabling a
grid without a stored or supplied line pitch uses 360 twips (18 points).
Metadata edits update the OLE property sets. Old values can remain in
the file. See [Confidential content](editing.md#confidential-content-in-doc-ppt-and-xls-files).

Use `/section[N]` for an existing section, starting at 1. To draw a
four-point box with a different left edge and number every fifth line,
run this command.

```sh
litchi set report.doc '/section[1]' --prop pgBorders=box --prop 'pgBorders.left=double;8;AA8800;10' --prop lineNumberCountBy=5
```

| At `/section[N]` | Values |
|---|---|
| `pgBorders` | `box` or `all` supplies single lines on unspecified edges. `none` clears all four edges. |
| `pgBorders.top`, `pgBorders.bottom`, `pgBorders.left`, `pgBorders.right` | `style;size;color;space`. Use 2–96 eighths of a point for size, RGB or `auto` for color and 0–31 points for space. Use `none` to clear an edge. |
| `pgBorders.display`, `pgBorders.offsetFrom`, `pgBorders.zOrder` | Choose `allPages`, `firstPage` or `notFirstPage`, measure from `text` or `page`, and draw in `front` or `back`. |
| `lineNumbers`, `lineNumberCountBy`, `lineNumberDistance` | Restart on `restartPage` or `restartSection`, or use `continuous`. Count every 1–100 lines. Distance is 0–31680 twips, with 0 for automatic. |
| `columns.equalWidth`, `colSpaces` | Read-only equal-width flag and individual gaps between unequal columns in twips |
| `paperSrc.first`, `paperSrc.other` | Printer tray identifiers from 0 through 65535 for the first and subsequent pages |
| `formProt`, `textDirection` | Whether form protection applies to the section, and text flow `lrTb`, `tbRl` or `btLr` |
| `footnotePr.numFmt`, `endnotePr.numFmt` | A Word number format such as `decimal`, `upperRoman` or `lowerLetter` |
| `footnotePr.numRestart`, `endnotePr.numRestart` | `continuous` or `eachSect`. Footnotes also allow `eachPage`. |
| `footnotePr.numStart`, `endnotePr.numStart` | 0–16383. Section-specific starts require continuous numbering. |
| `footnotePr.pos`, `endnotePr.pos` | `pageBottom` or `beneath` for footnotes, `sectEnd` or `docEnd` for endnotes |

Within one `set`, repeating a writable key from either table with the same
value applies it once. Different values for that key conflict. With
`--unsupported warn`, the command skips that key and applies the others.
For page setup keys such as `pageWidth`, `marginTop` and `pageStart`, the
last assignment wins.

Setting `lineNumbers` or `lineNumberDistance` enables numbering, using an
interval of 1 if it was off. Set `lineNumberCountBy=0` alone to disable it.

In Word 97 and 2000 files, note settings apply to the whole document.
Endnote placement is document-wide in every DOC version. On a file with
several sections, a section edit that would change a document-wide note
setting is refused. Confirming the existing value, such as
`endnotePr.pos=docEnd`, succeeds without moving any notes.

Binary DOC section edits accept `pageStart` from 0 through 32766, or `off` to continue numbering.

DOCX-to-DOC conversion uses decimal page numbers when `w:pgNumType` omits `w:fmt`. Explicit formats or starts that cannot be represented produce a section finding. Strict conversion refuses these values before publishing the DOC.

LibreOffice can display the same stored page-number format differently when importing DOC and DOCX. For example, Litchi preserves `decimalZero` as DOC format code 22, but LibreOffice can display page seven as `07` in DOCX and `7` in DOC. Check the printed page numbers in the application that will render the document.

## Equations

Use `litchi query report.rtf equation` to read native Word equations,
including those in links, tables, notes, headers, text boxes and comments.
The first equation is `/equation[1]`. RTF keeps unrecognized equations
in the file and reports an `error` on the corresponding read-only node.
Markdown includes supported body equations as LaTeX. When you convert RTF
to DOCX or ODT, Litchi carries supported equations in body paragraphs,
ordinary table cells, notes, headers and footers into the target format.
DOC keeps equations in body paragraphs as embedded objects and reports
omissions elsewhere. Conversions from DOCX and ODT to RTF write
native Word equations where possible. Check the conversion findings for
approximations, text fallbacks and omissions. Font sizes and spacing can
change.

When replacing paragraph text, Litchi keeps an inline equation at its
character position as far as the new text allows. To control the text on
each side, edit the adjacent runs separately.

When you add or set an equation, `formula` is another spelling of `latex`.
Giving both with different values is refused. Reading an equation returns
`latex`. In DOCX, `mode` marks an equation as `display`, for a line of its own,
or `inline`. Word follows it only where the place allows: it shows an equation
that is alone in its paragraph on its own line, and one with other text beside
it in the text.

With the `equation` feature, `litchi::equation` converts MathType, Equation
Editor and Office Math (OMML) equations to LaTeX:

```rust
fn main() -> Result<(), Box<dyn std::error::Error + Send + Sync>> {
    let latex = litchi::equation::omml_to_latex(
        "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>",
        &litchi::equation::Limits::DEFAULT,
    )?;
    println!("{latex}");
    Ok(())
}
```

## DOCX document defaults and settings

Set metadata, formatting defaults and document settings together on `/`.
If a value is invalid, the whole edit fails and the original file stays unchanged.

```rust
use litchi::{FileFormat, keys::{doc_defaults, document}, props, value::Length};

fn main() -> litchi::Result<()> {
    let file = litchi::create(FileFormat::Docx)?.set("/", props! {
        document::TITLE => "Quarterly results",
        doc_defaults::FONT => "Georgia",
        doc_defaults::FONT_SIZE => Length::from_points(12),
        doc_defaults::SPACE_AFTER => Length::from_points(8),
        doc_defaults::LINE_SPACING => "1.15x",
        document::EVEN_AND_ODD_HEADERS => true,
        document::UPDATE_FIELDS => true,
        document::DEFAULT_TAB_STOP => "0.5in",
    })?;
    let root = file.get("/")?;
    let mut format = root.view().format()?;
    assert!(format.any(|p| p.key() == "docDefaults.spaceAfter" && p.to_string() == "8pt"));
    assert!(root.view().format()?.any(|p| p.key() == "updateFields"));
    Ok(())
}
```

Unstyled text inherits `docDefaults.*`. Named styles such as Normal and direct
formatting can override these values. Reading `/` returns the explicit defaults,
including false flags.

Read or set `locale` on `/` to use the default Latin-script language
in `docDefaults`, for example `fr-CA`. East Asian and complex-script
languages and explicit run languages keep their own values. Use `null`
to clear the default. On a run that begins a field, `dirty` reports
the stored request to update that field. Each `/numbering/num[N]` reports
its own `abstractNumId`.

Setting `docDefaults.font` writes the same name for ASCII, high ANSI, East
Asian and complex-script text. Reading it returns the ASCII name. To override
one slot, set `docDefaults.font.hAnsi`, `docDefaults.font.eastAsia` or
`docDefaults.font.complexScript` after the general font.

Like OfficeCLI, Litchi preserves theme references such as `w:asciiTheme`.
Word gives each theme reference precedence over the explicit name for that
slot, so a font change can appear in readback without changing the rendered
text. Like run `size`, `docDefaults.fontSize` leaves the separate complex-script
size unchanged. `docDefaults.rtl` controls paragraph direction. Writing it
also removes any legacy direction flag from the default run properties.

`defaultTabStop` accepts twips or a length such as `1cm`. The document keys
`autoSpaceDE`, `autoSpaceDN`, `kinsoku` and `overflowPunct` change the default
paragraph properties. Set `charSpacingControl` to `doNotCompress`,
`compressPunctuation` or `compressPunctuationAndJapaneseKana`.

Set `compatibility.mode` to `11`, `12`, `14` or `15`. You can still read other
values stored by the document producer.

`recalcFields=seq` updates supported SEQ results in the main story. If a
sequence has an invalid reset, that field and later fields in the same
sequence keep their cached values. Heading-relative sequences and fields
that need page layout stay unchanged.
`removePersonalInformation` and `removeDateAndTime` set instructions for Word.
Litchi leaves the existing personal information and dates in the file.

Read `protection` and `protectionEnforced` on `/`. To turn tracking off,
set `trackRevisions` to false in a separate operation. Enforced protection
still applies.

## Legacy DOCX form fields

Use `formfield` to query legacy text inputs, checkboxes and dropdowns in the main
document. Address one by position (`/formfield[1]`) or name
(`/formfield[@name=Email]`). Add it to `/body` for a new paragraph or to an
existing paragraph for an inline field. New fields share their `name` with a
bookmark. Leaving out the name generates one.

The `type` is `text` by default. An input's `maxLength` limits the number of
characters in new text. Zero or an absent limit allows any length. Setting
the current display text again leaves it unchanged. Empty text clears the input.

Number inputs accept finite numbers with currency symbols, digit grouping,
a trailing percent sign or accounting parentheses. Litchi preserves the supplied
text, including its separators. For dates, Litchi enforces only `maxLength`.
Word uses the field's `w:format` and the user's locale to interpret date text.

Set `checked` on a `checkbox`. Word draws the box from its state, so the text
of a new checkbox is empty. If another tool stored a single box glyph as
plain result text, toggling the checkbox updates that glyph too.

A `dropdown` takes 1 to 25 nonempty `items`.
Pass a list of strings to keep commas in labels, or use comma-separated text
for simple labels. Select by zero-based `result` or by `text`. A matching
label takes precedence over interpreting `text` as a number.

Changing the type resets the control. Changing a value keeps the stored
default. Removing a form field removes the result and its matching bookmark,
keeping the surrounding paragraph.

## DOCX specifics

The `litchi::docx` module is the Word format crate, with its own builder and
error type:

```rust no_run
use litchi::docx::Builder;

fn main() -> Result<(), Box<dyn std::error::Error + Send + Sync>> {
    let mut builder = Builder::new()?;
    let document = builder.document()?;
    document.add_heading("My Document", 1)?;
    document.add_paragraph_with_text("Hello, World!");
    builder.build()?.save("output.docx")?;
    Ok(())
}
```
