# iWork file format

A field reference for the binary packages written by Pages, Numbers and
Keynote. Start at the package envelope or follow one document down to a
paragraph, slide, table cell or embedded image. This is an independent
description of observed iWork formats. It is incomplete and carries no
guarantee about future Apple writers.

## Reading order

- [Packages and objects](package.md) covers the ZIP, IWA frames, archive
  headers, field numbers, references and component directory.
- [Shared documents and themes](shared.md) follows common settings,
  style galleries, drawing tools and links between layers of the document.
- [Pages](pages.md) covers sections, page layout, pagination and body content.
- [Keynote](keynote.md) covers presentation order, layouts, notes and transitions.
- [Recordings and playback](playback.md) describes event tracks, movie
  segments, local playback state and presentations on the pasteboard.
- [Motion backgrounds](motion.md) maps Keynote generators, style presets
  and their parameters.
- [Numbers](numbers.md) covers sheet order, tables and print settings.
- [Table layout](tables.md) explains rows, columns, hidden axes, merges
  and [interactive cells](tables.md#interactive-cells).
- [Table styles](table-styles.md) covers cell overrides, borders,
  inherited region styles and conditional highlighting.
- [Cell records](cells.md) gives byte offsets, presence bits, values and list keys.
- [Cell formats and locale](formats.md) maps format slots, custom patterns
  and saved display conventions.
- [Formulas](formulas.md) covers stored expressions and their separate results.
  The [calculation owners](formulas.md#join-a-table-to-its-calculation-owners) section
  connects a table's identities to the records for its grid and dependent features.
- [Categories and pivot tables](pivot.md) follows pivot views, grouping
  definitions, aggregate codes and result coordinates.
- [Text and styles](text.md) covers text storage, ranges and style inheritance.
- [Property changes](properties.md) connects style operations, undefined
  flags, explicit resets and stored values.
- [Drawing](drawing.md) covers geometry, shapes, fills and strokes.
- [Charts](charts.md) covers chart data, axes, series and style extensions.
- [Media](media.md) covers data references, image adjustments, masks and playback.
- [Comments](comments.md) covers anchors, authors, threads and replies.

## Collections and editing operations

These chapters describe records for selection, edits and undo. An old
value in a history item can differ from the visible document. To read
the current content, follow its owner in the chapters above.

- [Collections and revisions](package-records.md) explains segmented
  arrays, session state, cursors and revision boundaries.
- [Shared commands](document-commands.md) describes local history,
  operation positions, galleries, themes and presets.
- [Pages sections and edits](page-commands.md) covers templates,
  attachments, margins and notes.
- [Keynote editing](presentation-commands.md) covers slide insertion,
  placeholder changes, build steps and view state.
- [Sheets and calculations](calculations.md) covers printing, forms,
  coordinate maps, formula reuse and dependencies.
- [Cell values and selections](table-values.md) distinguishes tagged
  cell messages from tile bytes and maps expression trees.
- [Table operations](table-commands.md) follows formatting, merges,
  formula rewrites, sorting and transposition.
- [Text fields and undo](text-commands.md) covers generated content,
  style changes and the two levels of undo entries.
- [Drawing operations](drawing-commands.md) describes Bézier controls,
  masks, geometry, media and group changes.
- [Chart operations](chart-commands.md) covers values, materials and
  selection paths.
- [Earlier charts](chart-compatibility.md) compares the representation
  of data, labels, number formats and 3D properties across layouts.

## How to interpret a field

`KN.ShowArchive#4` means field number 4 of `KN.ShowArchive`. An IWA type
ID selects a payload schema. An object ID selects an instance. These are
different numbering systems. Numeric type IDs can depend on the app.
Field numbers are local to the containing message.

| Basis | What the entry establishes |
| --- | --- |
| Native | A relationship or value visible in native packages, including the effects of controlled edits where indicated. Examples describe those encodings only. |
| Layout | A structural interpretation from the declarations, reference graph or reader and writer logic. Other combinations may exist. |
| Declaration | The tag, type, cardinality and options from the schema. The app behavior has not been isolated. |

An interpretation describes file contents. It does not imply that Litchi can
edit that property. Preserve unknown values and distinctions such as
absent, present but empty, explicitly false and inherited. Never infer a
safe rewrite from a field's name.

## Offline lookup

From the repository root, use Python 3.10 or later and a `protoc` installation
with the standard protobuf includes. The archive commands use Python Snappy
when available and can decode raw Snappy blocks with the standard library.
The HTML export and portable inspector generator also use Python Markdown.

```sh
python3 -m venv /tmp/litchi-iwork
. /tmp/litchi-iwork/bin/activate
python3 -m pip install -r tools/iwork/requirements.txt
python3 -m tools.iwork schema TST.TileRowInfo
python3 -m tools.iwork schema 'TST.TileRowInfo#8' --json
python3 -m tools.iwork schema 6002
python3 -m tools.iwork schema 1 --app keynote
python3 -m tools.iwork search slideTree
python3 -m tools.iwork html --examples /tmp/iwork-reference.html
```

The HTML file contains these chapters, the complete field and enum index
from the tracked proto2 declarations, extension fields on the receiving
types, source locations and links back to fields using each type. Press
`/` to search. Enter `TST.TileRowInfo#8` for an exact field,
`TST.TileRowInfo.has_wide_offsets` for a qualified name or
`apple:3D-cube` to find the Keynote effect table. The search also
matches phrases in the chapters and byte sequences such as `12 02 0a 00`.
Choose a result or press Enter to open the first match. The export
refuses to overwrite an existing file.

With `--examples`, the export reads the fixture packages and detached
objects under `test-data/iwork` that come from application saves. Open
**Saved example** on a Native field
to see its original key bytes, the source member, the object identifier
and the byte span in the decompressed stream. Scalar fields show the
encoded value and its interpretation. For example,
`KN.TransitionAttributesArchive#9` shows `4d 33 33 53 40` for the twist
amount. The `decode` command on each scalar example runs from the folder
containing the [portable inspector](#build-a-portable-inspector) without
the original document. Length-delimited fields show the key and length
only. Use the `inspect` command in the checkout to read the full contents.
Omit `--examples` to build the reference without reading any fixture.

The bars show how often the field appears in messages of its containing
type in each app's examples. For example, `TST.TileRowInfo#8` can be
absent or explicitly false. Both forms use byte offsets. A true value
selects units of four bytes. Open **Observed enum values** on an enum
field to see the numbers, labels and counts. These are examples of
stored values. A field's absence from an app's examples says nothing
about that app's ability to read it.

The type ID index groups the supported registry entries by number.
An app name on this page indicates which registry resolves the type.
The label does not mean that every file from that app uses the type.
Each field has a hexadecimal key in storage order. For example, `40`
selects field 8 with wire type 0. The key `92 01` selects field 18
with wire type 2. Lengths and values follow these bytes. Repeated
scalars can occur in packed or unpacked form even when the declaration
specifies one as the preferred encoding.

## Build a portable inspector

Run the generator from the checkout with the dependencies above. Choose
a new output path. The generator refuses to overwrite an existing file.

```sh
python3 -m tools.iwork.bundle --examples /tmp/iwork.pyz
python3 /tmp/iwork.pyz schema 'TST.TileRowInfo#8'
python3 /tmp/iwork.pyz decode TP.DocumentArchive 'd0 02 01'
python3 /tmp/iwork.pyz cells test-data/iwork/numbers/value-after-text.numbers --cell A1 --resolve
```

Copy the `.pyz` file to a machine with Python 3.9 or later. It includes
the inspector, the schema and these chapters. It runs with the standard
library. To use the commands in this guide, replace `python3 -m tools.iwork`
with `python3 /tmp/iwork.pyz` and supply the path to your own document.

The optional `--examples` flag adds the same field locations, counts and
wire previews as the HTML export. It lets you run `html --examples`
from the portable copy. The original documents stay in the checkout.
Rebuild the inspector to pick up changes to the definitions.

## Compare another reader

Generate partial protobuf messages from the saved examples in a checkout.
The commands use the [schema tools](#offline-lookup) and create new files.
The descriptor set contains the iWork declarations. Load the standard
protobuf descriptor definitions first.

```sh
python3 -m tools.iwork.samples /tmp/iwork-fields.jsonl
python3 -m tools.iwork.samples --descriptors /tmp/iwork.pb
python3 -m tools.iwork.samples --check /tmp/iwork-fields.jsonl
```

Each line contains one occurrence of a numbered field. For example, the
Numbers [wide-offset flag](cells.md#row-offsets) has this encoding.

```json
{"app":"numbers","field":"TST.TileRowInfo#8","hex":"4001","value":{"8":true},"wire":0}
```

Use the name before `#` as the parent type. Decode `hex` including the
field key. The parent can lack required siblings. Keep explicit zeros,
false values and empty messages. Omit absent fields and their defaults.

| Field type | JSON value |
| --- | --- |
| Message | Object with decimal tag strings as keys, including extension tags |
| Repeated field | Array in stored order, including the elements of packed fields |
| Boolean | `true` or `false` |
| Enumeration or 32-bit integer | Number after any signed or zigzag decoding |
| 64-bit integer | Decimal string to avoid loss of precision |
| Float or double | Little-endian bits in lowercase hexadecimal |
| Byte array | Lowercase hexadecimal for the data alone |

Write one object per line with the same `field` and your reader's
`value`, for example `{"field":"TST.TileRowInfo#8","value":{"8":true}}`.
Pass the result file to `--check`. Order is immaterial across lines.
The checker rejects missing, duplicate, unexpected and different results.

The export skips occurrences containing strings, unknown fields or
opaque bytes, even inside another message. It includes the four typed
row storage and offset arrays. Only occurrences that reserialize
byte for byte are included. This comparison checks field encodings.
It cannot predict how an app will display an edit.

## Decode a byte sequence

Use `decode` to read one message body without the IWA header, or one
[packed cell](cells.md#worked-record) without its offset table. The
starting byte has offset zero. Quote bytes separated by spaces or omit
the spaces. An empty message produces no leaf fields. Use `--json` for
one object per leaf or one object for the entire packed cell.

```sh
python3 -m tools.iwork decode 1 '0a 02 08 01' --app numbers
python3 -m tools.iwork decode TSCH.PreUFF.ChartGridArchive.ValueRow '09 00 00 00 00 00 00 f0 3f'
python3 -m tools.iwork decode TSCH.GridRow '0a 09 09 00 00 00 00 00 00 f0 3f'
python3 -m tools.iwork decode tile-cell '050200000000000001320800 87000000000000000000000000003e30 01000000 01000000 02000000 02000000'
```

The first example gives sheet object ID 1 at offset 2. The next two
both give 1.0 at different offsets in [earlier and current chart
rows](chart-compatibility.md). The last returns a saved result of 13.5
and four separate words. `tile-cell` needs only Python. For a tagged
cell message use its full name, for example `TST.Cell`. These commands
do not resolve objects or look up cell keys in another record.

## Examine a package

```sh
python3 -m tools.iwork list test-data/iwork/pages/basic.pages --object 1
python3 -m tools.iwork inspect test-data/iwork/numbers/basic.numbers --type TN.SheetArchive --find name
python3 -m tools.iwork inspect test-data/iwork/keynote/basic.key --object 1 --header
python3 -m tools.iwork cells test-data/iwork/keynote/slide-table-read-native.key --cell D2 --json
python3 -m tools.iwork cells test-data/iwork/numbers/tiled-controls.numbers --cell C260 --resolve
python3 -m tools.iwork owners test-data/iwork/pages/floating-table.pages
python3 -m tools.iwork owners test-data/iwork/numbers/volatile-highlight-native.numbers --volatile
python3 -m tools.iwork owners test-data/iwork/numbers/chart-data-native.numbers --engine
python3 -m tools.iwork dependencies test-data/iwork/numbers/chart-data-native.numbers --owner 22 --host C1
python3 -m tools.iwork merges test-data/iwork/keynote/slide-table-merges-native.key --check
python3 -m tools.iwork headers test-data/iwork/numbers/chart-arrangement-native.numbers --find april --json
python3 -m tools.iwork inventory test-data/iwork/numbers/basic.numbers test-data/iwork/pages/basic.pages --check
python3 -m tools.iwork inventory test-data/iwork/numbers/wide-text.numbers test-data/iwork/pages/basic.pages --observations --json
python3 -m tools.iwork diff test-data/iwork/pages/basic.pages test-data/iwork/directory/pages/basic.pages --type 11006
```

`list`, `chart-fonts`, `headers`, `owners`, `dependencies`, `merges` and
plain `cells` need only the Python standard library. Use
[`chart-fonts`](charts.md#trace-a-chart-label-to-its-font) to follow each
label style to its point size and byte offset.
`headers`, `owners`, `dependencies` and `merges` require
the document root and its engine. `owners --engine` lists the full
[owner map](formulas.md#owner-kinds-and-base-identities). `dependencies`
compares inline and tiled [cell and range inputs](formulas.md#trace-a-saved-precedent).
`merges --check` compares the [table's merged ranges](tables.md#check-a-merge-against-the-calculation-engine)
with those inputs and both UUID indexes.
With `--volatile`, `owners` shows the [volatile formula sets](formulas.md#volatile-formula-sets)
for each resolved owner. The read commands
accept a ZIP, a package directory with `Index.zip` or `Index/`, or a single
`.iwa` stream. For a detached component, `--app numbers`, `--app pages`
or `--app keynote` selects the application registry in `list`, `inspect`,
`links`, `inventory` and `diff`. Use `--json` for one JSON object per line. Text and asset
metadata in diagnostic output can be private.

`headers` resolves [header names](tables.md#header-names) through the
base table's row and column UUIDs. In the example, `april` has name
precedent (3, 1) and one use at B1. Each use shows the model object
number and cell address when available. `!?` marks an unresolved use.
JSON retains all three UUIDs and the reason in `status`. A null `uses`
means that the field was absent. An empty array means it was present
with no listed uses.

`cells --resolve` follows table-local keys and reports offsets within the
owning member. For a pop-up menu it previews up to 32 typed items in wire
order, including nil and text labels. [C260](cells.md#numeric-value-with-a-text-menu)
shows how the cell can store a decimal alongside the menu. Use `inspect`
on type 6206 for the full item fields. In `links`, a role for an empty
selection marker depends on its position. Its type remains unresolved in
the inventory.

### Map the fields in a collection

`inventory` chooses the registry separately for each input. It counts
all archive headers once and follows declared submessages in each known
payload. A packed sequence counts as one field occurrence even when
it holds many elements. The basis counts refer to distinct declared
fields. They describe the reference, independent of which app created
the input. `--fields` lists these fields with their occurrence counts.

`--observations` includes those rows and breaks them down by app.
Each row's `observations` object describes the messages containing that
field in the schema. Incremental payloads contribute to the ordinary
wire counts. They are excluded from these per-app summaries because
unchanged fields may be omitted. For detached input without an app
registry, the group is `detached`.

| Counter | Unit |
| --- | --- |
| `messages`, `present`, `omitted` | Complete containing messages. A repeated tag makes the field present once per message. |
| `occurrences`, `packed` | Tags with a compatible wire type and the subset encoded as packed sequences. |
| `items` | Individual values, including each element of a packed sequence. A zero-length packed sequence has no items. |
| `empty` | Strings, bytes or submessages of length zero. |
| `false`, `true`, `zero` | Stored Boolean values or the number of numeric zeros. Implicit defaults are excluded. |
| `codes`, `unknown_codes` | Counts by declared enum number and a separate total for unknown numbers. |
| `wrong_wire` | Tags seen with an incompatible wire type. They count as present but supply no items. |

A diagnostic gives the first one-based input number, member, object,
zero-based message index and byte offset in the decompressed member.
Unknown types, tags and enum values remain visible. The observed number
is the type ID for an unknown payload, the wire code for an unknown or
mistyped tag, or the numeric value for an unknown enum. These can be
extensions from a different writer. Bytes inside an unknown payload
are opaque.

Use `--check` to return a failure status for a wrong wire type, invalid
UTF-8 in a declared string or a missing required field in a complete
message. A partial update can omit fields. The check operates on physical
messages before protobuf merging. Invalid framing, truncated data and
exhausted limits always fail. Success does not establish consistent
references, valid packed table cells or a matching rendered document.

### Read an individual field

In `inspect`, `1/2[0]` means object 1, type 2, occurrence zero. A field
path includes the name, tag and zero-based occurrence in wire order.
`+N` on a packed value is the byte position in the packed sequence.
`@59+4` spans four bytes at offset 59 of the **decompressed IWA member**.
A normal span includes the field key. A packed element span covers that
element alone. Strings and byte arrays have bounded previews. A digest
distinguishes longer values. Use `--depth 0` for a single message level.

`diff` pairs payloads by object ID, message type and occurrence.
It reports added and removed objects separately, compares encoded leaf
values and marks a changed outer encoding if the leaves match. Use
`--header` to compare the archive headers separately. A re-save can
renumber or reorder objects. Field paths alone cannot identify equivalent
content across those saves. This comparison does not check ZIP members
outside the IWA streams, apply incremental merges or compare rendering.

Use small, trusted, unencrypted local inputs. This diagnostic reader has
separate 64 MiB limits on a ZIP, its IWA members and their combined
expansion. It caps directory entries and ZIP members at 8,192 and IWA
messages at 100,000. It does not handle the older XML formats. An
unrecognized field can remain an opaque byte string even when another
message happens to parse from the same bytes.
