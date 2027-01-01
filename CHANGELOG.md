# Changelog

All notable changes to Litchi are documented in this file.

The format is based on [Keep a Changelog], and this project adheres to
[Semantic Versioning]. The versioning, MSRV and deprecation rules are in
[docs/VERSIONING.md](docs/VERSIONING.md).

## [Unreleased]

### Added

- In RTF, list, fill, rename and remove legacy form fields, review tracked objects with their previews, find objects in comments, list labels, text boxes and field results, and copy embedded objects with their paragraphs.
- In XLSX, move or swap rows and columns, update control links across sheets, and extend rules and editable ranges on insertion. Hyperlink reads and dumps support UTF-16 worksheets and UTF-8 worksheets with a byte order mark.
- ODP and FODP text edits preserve inline objects outside the replacement and report removals. Dumps of slides with many text boxes replay in groups.
- In DOCX, swap tables with comments or note references and track paragraph and table transfers between stories. Replacing story text releases unused pictures, and mixed note queries skip unrelated blocks.
- In Numbers, move or swap rows and columns and edit large tables. New Pages and Keynote tables accept text and numbers beyond row 256.
- In PPTX, remove unused slide masters and layouts, move table rows and columns without breaking merges, and split a merged range from any of its cells.
- Keynote can move, resize and rotate slide objects, add a first table from the theme and hide placeholders alongside animations. Pages keeps comment authors when you delete a body table.
- XLSX row and column fills accept `type`, and changing an input clears dependent formula results in Latin-1, Windows-1252 and US-ASCII worksheets.
- In DOC, read embedded charts, extract objects from header and footer text boxes, remove objects from headers, footers, notes and comments, and add, resize or change the opacity of text watermarks. DOCX conversion keeps text and picture watermarks.
- In PPT, switch slide and title masters, copy slides with comments and shared notes, add numbered notes pages and select plain Cut. Warnings explain sound size limits.
- In PPT, read and edit individual text runs in table cells, including their formatting, even when the table is inside a nested group.
- In ODT and FODT, use `formfield` and `sdt` paths to read, fill, rename and remove Writer form fields and inline content controls.
- In ODT and FODT, list, accept or reject tracked body changes individually, by author or type, or all at once. Listings warn about incomplete ranges and separate header or footer changes.
- In ODP, removing drawings or slides deletes unused embedded documents, previews, pictures and media. Chart queries and reads report `chartType` even when a preview follows the chart.
- In DOCX and PPTX, list, extract, edit, remove and replay Office extended charts stored with fallback pictures. Edits warn when Office needs to refresh the picture.
- XLS formulas keep undefined names, row and column edits support frozen and split panes, and cell fonts and fills use free palette entries or warn when a nearest colour is needed.
- XLSX row, column and cell shifts move form and ActiveX controls, update links and editable ranges, and preserve saved views. Sheet edits can rewrite UTF-16 XML.
- In RTF, use `/ole[N]` to inspect embedded and linked objects, extract packaged files by their stored names and remove objects with their previews.
- In DOCX, keep unchanged words beside note and comment marks, shorten ranges when removing a paragraph, accept tracked deletions with bookmarks or VML shapes, and insert runs beside embedded equations.
- In DOCX, wrap a run or a text match in an inline content control, insert content beside a run without skipping a wrapper, and replace paragraph text while keeping inline equations.
- In PPT, insert, remove and resize rows and columns and merge or split cells in grouped tables. Changing the whole table’s height now scales its rows in PowerPoint.
- In XLSB, row and column edits update connection parameters and keep nearby reserved records intact. Sheet edits follow array and shared formulas, and worksheet copies keep query outputs.
- In XLSB, copy a worksheet with `duplicateFrom`, rename sheets alongside UTF-16 XML and drawing text links, and remove chart sheets beside shared or array formulas.
- In XLSB workbooks with VBA, insert blank worksheets or remove worksheets without code names. Sheet removal updates table references and connection parameters. Broken parameter links no longer block later removals, and an unresolved `OFFSET` no longer leaves other formula results stale.
- In ODP and FODP, replacing shape text keeps list levels and numbering. Character formatting applies across nested spans and to empty text boxes.
- In PPT, set and replay transition speed and advance time without a visual effect. Shared speaker notes stay with the owner when slides move and transfer to a remaining slide when the owner is removed.
- In Keynote, remove slide tables, shapes, text boxes and pictures together with their animation builds and playback steps.
- In ODS, merging keeps the contents of the other cells hidden instead of deleting them, as Calc does, and unmerging reveals them. Calc counts hidden values in formulas over the range, Excel does not. Batch edits keep validation rules on untouched rows, and sheet edits update form bindings and recorded cell positions.
- In DOC, read, rotate or remove existing WordArt and picture watermarks across headers, and change the text, font and colour of WordArt watermarks.
- Review tracked RTF changes in links, field results, text boxes and equations, restore paragraph formatting, and accept or reject rows in headers, footers, notes and nested tables, including rows with merged cells.
- In RTF, list editing permissions and review tracked insertions, deletions, moves and character formatting changes individually or in bulk. A bulk review warns about tracked changes that it cannot reach.
- In RTF, find and replace now covers nested tables, headers, footers, notes and text boxes. Paragraph edits can preserve a custom note mark in its original run, and you can remove inline pictures beside tracked changes.
- In XLSX, XLSB, DOCX and PPTX, edit axis titles, fonts and visibility on extended charts and set bounds, major and minor units, gridlines and number formats on their value axes.
- In Numbers, read and set row heights and column widths or clear them to restore the table defaults.
- In ODT, list, inspect, extract and remove packaged charts and embedded files with `/body/chart[N]` and `/body/ole[N]`.
- In PPT, add speaker notes without a notes master, detach one of two slides from a shared notes page, and replay single-line notes from a dump.
- In ODS, deleting the first row or column of a merged range unmerges the remaining cells. Moving a covered row or column out of the range shortens the merge.
- In PPT, edit text and formatting inside nested groups. Group frames follow as you move, resize, add or remove drawings. Setting a slide or its copy to Blank now clears an overriding PowerPoint layout.
- In DOCX, one set can format paragraphs and runs together. Runs added beside a tracked insertion’s runs share its author and revision.
- DOC paragraphs expose embedded and linked objects as `ole` nodes. Save embedded files or remove inline body objects without deleting storage still in use.
- PPTX shapes accept text and formatting even without a text body. Slides inherit text frame settings from layouts and masters, and formatting a covered table cell updates the visible cell.
- In RTF tables, insert and remove cells, add, remove and move columns, edit text and formatting in inner cells, and find and replace text within an outer cell.
- DOCX and PPTX dumps restore supported charts and warn when they skip a chart with missing points. In DOCX, PPTX, XLSX and XLSB, use `colorRule` to color columns and bars by value and `--clear colorRule` to remove the rule.
- In XLSB workbooks with chart sheets, insert worksheets and rename, move, swap or remove tabs. Removing a worksheet with XML-mapped cells keeps the workbook’s XML map.
- XLS sheet copies preserve formulas and drawings and give workbook names that refer only to the source sheet a local scope on the copy. You can rename and hide chart and macro tabs and query rows by heading. Table edits keep totals in sync. Dumps restore column widths or keep the saved row heights.
- In XLS, insert or remove rows and columns with formulas and internal hyperlinks, and remove worksheets beside Excel 4 macro sheets in workbooks without VBA.
- In XLS, add or change a classic array formula or a one- or two-input what-if table by selecting its entire result range.
- ODT and FODT table formulas follow cells through grid edits and row copies, keep valid results and mark broken references with `?`.
- ODT and FODT tables support inserting, removing and moving cells and columns, copying rows, and moving rows across merged cells. Grid edits clear affected formula results.
- In DOC, resize, crop, replace, move, copy or remove inline pictures and change alt text or remove independently anchored floating pictures. DOCX and PPTX keep BMPs with unused alpha channels visible.
- Removing an XLSB sheet now updates table formulas, chart ranges and XML map bindings, removes unused query connections and keeps shared text editable.
- PPT users can group drawings, ungroup them with supported adjustments intact and add more pictures in a batch. `get` reports the correct position and size of rotated members. `dump` restores simple groups in order with clips and attachments and gives tables priority near the replay limit.
- In DOCX, move or swap paragraphs, tables and editable block controls between stories while keeping bookmarks and permission ranges separate. `get` and `query` resolve links in headers, footers and notes, and mixed queries respect each selector’s scope.
- In DOCX, `add --from` copies paragraphs and tables with pictures and links between the body, cells, headers, footers, rich text controls, notes and text boxes. Bookmarks stay on the original.
- In DOCX, use `revision.author` to track text and formatting edits in headers, footers, footnotes, endnotes, comments and text boxes.
- Converting RTF to DOCX, DOC or ODT keeps supported Word equations, and converting DOCX or ODT to RTF writes native Word equations.
- RTF headers, footers and notes support paragraph and table edits while retaining inline pictures, fields and note numbers. You can also edit detached field results and remove or reorder paragraphs with unknown commands or a missing final mark.
- XLSX merges keep the top-left value and warn about cleared cells. If the top left is empty, the command identifies the first filled cell to move. Unmerge from a single cell or select the full range named in a partial unmerge error.
- In XLSX, fill rows and columns across the used range with a value or a formula that adjusts relative references.
- XLSX `remove` can delete a chart sheet while keeping its source cells, shared drawings and names on other sheets.
- XLSB row and column edits can split shared formulas and move entire arrays and what-if tables. Set `formula=TABLE(,H5)` on a table’s output range to change its column input.
- DOCX copies keep pictures, charts, embedded files, linked text boxes, links, notes and comments. Moving or swapping a whole paragraph carries its bookmark, comment and permission ranges with it.
- ODP and FODP dumps restore supported pictures, nested groups and member labels, reuse shared image data and warn about omitted charts, audio and video.
- You can edit ODP decks that PowerPoint saves with custom shapes in speaker notes and set each shape’s accessible title and description separately.
- In XLSX, XLSB, DOCX and PPTX, `referenceline` draws a target across all categories on 2D column, line and area charts, and outlined negative columns keep their alternate fill.
- In DOCX tables, pass `--prop revision.author=NAME` to `litchi add` or `litchi remove` to track row and cell changes that Word can reverse within the existing grid.
- In ODS and FODS, you can edit workbook and sheet names for ranges and expressions, format cells with different styles together and set Calc views. Renaming a range or expression updates formulas, validation lists and conditional formats. ODS row and column edits preserve directly anchored pictures, update chart references and keep notes aligned.
- DOC paragraph, row and table edits keep comments, notes, fields and pictures with their text, preserve enclosing bookmarks on swaps and respect section boundaries. Copied floating pictures can be replaced independently, and deleting the last reference removes the embedded object.
- ODS row and column edits use blank space at the grid edge, keep notes aligned across hidden and filtered lines, resize merged ranges, keep formulas with `#REF!` for deleted inputs and warn when drawings or groups lose their anchors.
- XLS sheet edits update 3-D ranges and preserve saved reorders. Removing a sheet clears its cached chart data, keeps links and visible tabs, and marks deleted references with `#REF!`. Stop sharing in Excel first if change tracking is on.
- ODP and FODP edits keep list levels and numbering with moved, copied or swapped paragraphs, preserve styles when editing merged cells, and report repairs to links, animations, connectors and custom shows.
- You can query and edit RTF cell paragraphs and runs without changing neighbouring cells. You can also adjust list spacing, replace text across paragraph resets and format merged cells and outer tables.
- Binary PPT slide copies can override the title, body and compatible layout. Slides saved by PowerPoint 2007 or later cannot be duplicated yet. Removing slides updates jumps and custom shows with warnings, and setting a background creates a missing rectangle.
- Binary PPT slide copies now keep notes, animations, pictures and embedded objects in files saved by newer versions of PowerPoint. You can change the copy’s title, body and layout without losing displaced placeholders. Removing slides updates jumps and custom shows with warnings, and setting a background creates a missing rectangle.
- XLS supports editing shared formulas with more than 255 cells, shifting cells through shared formulas and deleting complete array or what-if table outputs while closing the gap.
- Removing a PPTX slide updates jumps on slides, layouts, masters and notes pages, and reports affected drawings, zooms, shows and sections. Moving or swapping slides preserves numbered ranges and presentation extensions.
- ODT supports creating, editing, refreshing and replaying outline tables of contents and setting footnote and endnote numbering.
- DOC supports moving and swapping tables and rows. Moving, swapping or copying rows between tables preserves the destination’s position, direction and style. Column edits preserve shading in wide tables.
- `set --clear KEY` and batch JSON `null` reset properties marked `clearable` in schema and capabilities, including 17 more DOCX table, row and cell properties. Clearing a solid cell fill in XLSX or XLSB leaves the cell unfilled in Excel.
- DOCX commands and batches can copy paragraphs, runs, tables, rows and unbound block controls with `add --from`, set properties during a move and place an element beside a sibling under a specified parent.
- In binary PPT files, setting `title` edits inline and outline titles, restores missing title placeholders from the slide master, and preserves outer spaces and line breaks.
- Removing an XLSB sheet can now delete its unreferenced tables, keep shared pictures and printer settings, preserve hyperlink destinations and redirect local names to matching workbook names.
- XLSB sheet edits adjust 3-D formula ranges, keep surviving names bound to their targets and show `#REF!` for references to deleted sheets. Previously saved XLSB patches still reproduce the original workbook bytes.
- ODT and FODT table cells support numbers, dates, times, percentages, currency amounts and Writer formulas. Edits keep common Writer number formats and clear dependent stored results.
- XLS users can edit individual shared formulas, remove formula cells and replace or remove entire array and what-if results. Excel recalculates affected formulas on open.
- In binary PPT files, you can add, replace and replay embedded Office files and other attachments with names and shared preview pictures.
- In binary PPT files, you can add, replace, remove and replay embedded WAV sounds and linked audio and video with posters and playback settings. Saving clears the data of sounds and attachments after their last use is removed.
- PPT drawings can change stacking order alongside other edits, including inside groups. Presentation settings and metadata can be set together, and partial print settings use PowerPoint defaults.
- In PPT tables saved by PowerPoint, you can insert, remove or resize rows and columns, merge cells with text, and split them along grid lines while keeping the merged cell’s formatting. When all grid boundaries are visible, PowerPoint grows rows to fit joined text and multiline insertions.
- In top-level native PPT tables, inserting or removing rows and columns adjusts merged cells. Dumps restore grid sizes and text and warn when merges must be omitted or stacking order can change.
- In XLSB, you can edit one shared formula cell at a time and replace, clear or remove array and what-if table results by selecting their entire output range.
- Read document properties with `query metadata` or `/metadata/title`, supply them with `create --prop`, and replay descriptive and custom properties without hiding sheets named `metadata`.
- DOCX users can add, edit, remove, move and swap paragraphs and runs inside custom XML and wrapped table rows and cells. Removing or moving the last block out of a content control leaves a paragraph inside it. This also fixes a bug in the document body that prevented Word from opening the file. Moved tables keep their namespace bindings, and tables added or moved to the end of a cell get a trailing paragraph.
- In DOCX files, `litchi set` can track text and formatting edits on runs and paragraphs, including changes made with find and replace.
- `litchi get --save`, Rust’s `File::extract` and Python’s `File.extract` save original pictures and embedded files, report skipped matches and limit the total output.
- XLSX supports editing table totals while preserving user-entered values. Column number formats apply to existing and new values. Dumps preserve General cells, array results and column widths when replaying formatted columns. Reads report matching tables, picture anchors and workbook statistics. DOCX supports editing the default language and reports field update flags.
- DOC users can add, edit, remove and replay comments on paragraphs, runs and text ranges. DOCX-to-DOC conversion preserves comment dates to the minute.
- RTF paragraph edits preserve inline pictures, fields, bookmarks and numbered note references. Moving or swapping runs between body paragraphs with the same style keeps neighboring text formatted correctly in Word.
- RTF users can edit paragraph and character styles by name, clear a run’s style, define and restart lists with Unicode labels, and remove inherited tab stops from the first paragraph.
- In DOC tables, you can add and remove cells and columns and specify text and width when adding them.
- In DOCX files, `litchi remove` can mark a body paragraph or run for deletion with an author, date and revision ID.
- DOCX, XLSX, PPTX and XLSB edits keep the password, encryption settings and other outer streams and storages. Rust, Python and CLI users can change or remove the password when saving.
- PPTX drawings can be added inside groups and added or removed on slide masters and layouts. Removing a shape detaches its connector ends and removes its click triggers with a warning.
- XLSX worksheets can be added with a tab position, visibility, view, print and protection settings. Use `ifExists=skip` to leave a matching sheet unchanged.
- XLS worksheets support default row heights and column widths, restoring automatic row height, and editing and querying header and footer sections on ordinary, first and even pages.
- ODT tables keep merged cells intact when rows are added or removed. Rows with horizontal merges can move within their table.
- ODS sheet renames and moves keep chart series linked to their source cells, including when the chart is on another sheet.
- In DOC files, you can add inline pictures with size, crop and alt text to body paragraphs, table cells, headers, footers and notes. Dumps keep pictures that fit after tables and comments. Direct removal is unavailable, and bitmap replacement requires a matching format and byte length.
- DOC users can remove list instances and definitions without renumbering unrelated paragraphs. Nested labels stay visible in Word when every upper level restarts the list.
- In ordinary XLSX, XLSB, DOCX and PPTX charts, you can format the first six points of the first series without losing their other styling and choose marker symbols for the first three series.
- `litchi create` makes Word, Excel and PowerPoint templates, and `create --from` starts a document from an Office XML template while preserving its content and any VBA project.
- ODP and FODP slides accept new shapes, pictures, connectors and groups at a drawing index or immediately before or after another drawing.
- XLS worksheets support adding, editing, removing and replaying ordinary tables with styles, filter arrows and populated totals rows. Column names follow heading edits and table ranges follow whole-table shifts and row insertions.
- RTF users can edit and reorder runs beside tables, fields and pictures, including in compressed documents. Oversized document properties are skipped with a warning.
- Batches can run `get`, `query`, `view`, `raw`, `validate` and `dump` between edits. Each read sees earlier edits and returns the standalone JSON value in the indexed item’s `output` field.
- PPT slides accept new tables with cell text, column widths and row heights. Dumps replay plain table grids and warn about skipped content.
- Binary PPT slides support adding and replaying pictures with crop, rotation, flips, brightness, contrast and alt text, removing pictures, tables, groups and runs, and inserting or removing soft line breaks.
- XLSX worksheets support listing, extracting, adding, replacing, positioning, removing and replaying embedded OLE objects.
- XLSX embedded files follow their Excel placement settings when rows, columns or cells shift, even when a corner lands in a smaller or hidden cell. Edits that would erase an attachment stop and identify it.
- PPTX slides accept new text boxes, shapes, pictures, tables, charts and connectors at a drawing index or immediately before or after another drawing.
- PPTX slides support reading, adding, editing, removing and replaying embedded GLB models with automatic framing, texture checks, three-axis rotation, editable alternative text and a preview picture.
- XLSX, XLS, XLSB and ODS accept a leading `=` in cell and conditional formatting formulas. Excel data bars distinguish numbers from percentages and percentiles. XLSX converts physical widths using the Normal style’s font, restores a missing closing quote on a simple number format suffix and identifies incomplete codes. XLSX borders accept `border.start` and `border.end` for setting and clearing lines and colors. Setting a color adds a thin line where needed, and `border.left.color=none` clears just the color. Fill, border and font color edits keep extension data.
- XLSX cells and ranges accept `arrayformula` on add and set. Automatic placement skips the entire array. Partial value edits and imports are refused. Changes to input cells clear stale array results and update shared string counts. Dumps preserve cached values when an array cannot be replayed.
- XLSB workbooks with a calculation chain now support adding, moving, swapping and removing sheets and deleting ordinary formula cells.
- DOCX users can swap paragraphs and runs across table cells and rich text controls. Runs in hyperlinks, smart tags and inline custom XML support swaps, removal, and insertion or movement before or after another run.
- DOC users can accept or reject changes across stories by position, author or type, identify notes with deleted references, and remove whole headers, footers and notes with their tracked text.
- In binary DOC files, you can insert, copy and remove formatted table rows or remove a whole table.
- XLSX pivot slicers follow the pivot’s filter and item order. You can add, edit, remove and replay them, including on reports with formatted amounts and dates.
- PPTX users can add, edit, remove and replay slide zooms in drawing order, and query slide, section and summary zooms. Changing a zoom’s target replaces the old slide preview with a neutral tile and preserves custom covers.
- DOCX accepts OfficeCLI formatting aliases on runs, paragraphs, tables, cells and list levels. Use `border` for a paragraph box. With `--unsupported warn`, a command keeps the original name and skips conflicting aliases. Unsafe `colspan` edits now return `unsupported_property` (exit 4, previously 5), so warning mode can apply the other settings. Dumps warn when replay adds drop-cap wrapping.
- DOCX, PPTX, XLSX and XLSB charts support manual and automatic plot, title and legend placement. Changing the legend position resets its layout unless you also specify coordinates. XLSX dumps replay reproducible layouts with inline data.
- DOCX paragraphs support floating frames and drop caps through `framePr.*`. Dimensions accept twips or physical units. Dumps preserve cell shading and headers before fitting frame settings and warn about omissions.
- PPTX slides report transition speed, duration and Morph mode. Custom animation paths also appear under `d` and keep their original spelling when reapplied.
- ODP dumps preserve formatted speaker notes, slide comments, layout names, text placeholder roles and supported transitions, and warn about omitted details. Comment edits work alongside long slide text. ODP edits resolve layouts by name or number and report unchanged slide settings.
- XLSX extended charts support chart and plot fills and borders, title formatting on existing Excel charts, and dump replay for reproducible charts with inline data.
- DOCX and PPTX pictures report the embedded image’s content type and byte size. DOCX also reports the drawing ID. PPTX identifies pictures, audio and video, and reports clip details separately from the poster image.
- XLS cell formulas can reference other sheets, use workbook and sheet names, and call newer Excel functions such as `SUMIFS`, `IFERROR`, `TEXTJOIN`, `XLOOKUP` and `EOMONTH`. Dumps keep stored values when a formula cannot be replayed.
- XLSX dumps replay supported conditional formats, hidden names, pictures and preset shapes. They keep cached array results, including empty strings, and skip trial replays when formatted grids and links fit. Near replay limits, they preserve cell formats and validation dependencies in each working batch mode and report omitted cells, notes, page breaks, hyperlinks and themes.
- PPTX slides can embed, replace and remove files, including password-protected, legacy, macro-enabled and binary Office files. ZIP and OpenDocument attachments keep their file names. You can rename, move, resize and edit the alt text of objects saved by PowerPoint.
- Copy slides and top-level drawings within a PPTX presentation with `add --from`, JSON `from` or Python’s `from_` argument. Slide copies keep SmartArt, editable charts and anchored comments.
- DOCX paragraphs, runs and styles expose inherited formatting and its source through `effective.*` keys. Runs also report patterned shading, and empty paragraphs report kerning.
- DOC styles now support editing and replaying gallery visibility, priority, locking, vertical alignment, shading, line spacing, grid snapping and paragraph direction.
- DOCX, PPTX, XLSX and XLSB charts accept seven named style presets on add and set. Explicit properties override the preset in either order.
- XLSX workbooks gain an Office theme on the first colour or font edit. Sheets accept paper size and fit-to-page dimensions alongside margins, print titles and view settings. Dumps replay theme colours, fonts and page setup.
- PPTX tables support resizing and splitting merged cells, inserting and deleting rows and columns through merges, proportional table resizing, and setting cell text together with borders and paragraph formatting.
- Excel now displays ODS comparison and formula rules, including overlapping and disjoint ranges. Rule edits preserve shared formatting and the original formula text, even in repeated conditions. Moving or removing a rule restores the original cell style. Litchi warns when an edit removes another rule’s Excel formatting.
- DOCX cells accept `shd` and `shading` as aliases for `fill`. Runs and styles also accept `shd`. Cell text and vertical alignment can change together. Dumps preserve cell shading when it fits alongside the table layout.
- XLSB users can insert, remove and move worksheet rows and columns. Formulas keep or get their correct stored results. Edits that cannot shift a dependent reference or update a result are refused and name the obstacle.
- ODS users can anchor pictures and shapes to cells, rotate them, replace or crop images and adjust brightness and contrast. Row and column edits keep drawings with their cells. Pictures inside groups and shapes follow direct pictures and object previews in the numbered list. Dumps preserve picture positions, name omitted grouped pictures and store each shared image once.
- Pages, Numbers and Keynote report damaged package members through `validate` and `view issues`. Matching assignments preserve package bytes, including Numbers values after type conversion. Cell comments clear independently and JSON views warn once when omitting unreadable chart font sizes.
- The CLI can add, edit and remove Office Math in PPTX slides and shapes. The optional `equation` feature also enables embedded equation objects and editing in XLSX, DOC, PPT and XLS.
- DOCX users can use the native paths from `query revision` in `get`, `set` and batches, and accept or reject every change matching an author, type or ID even when IDs repeat.
- DOCX `add` can track new body paragraphs and runs with `revision.author`, `revision.date`, `revision.id` and `revision.type=ins`.
- DOCX review updates both copies of tracked and grouped Word text boxes, completes safe paragraph joins and names any boxes that still need review.
- DOCX bulk review includes headers, footers, footnotes, endnotes and comments. Commands name pending changes, and direct setters leave unsafe secondary parts intact. Paragraph joins preserve leading cell bookmarks.
- DOCX review keeps final paragraphs, preserves range markers and the following paragraph’s formatting on joins, handles nested deletions, and keeps text before a whole-paragraph move in place.
- DOCX dumps can replay first, even and default headers and footers, anchored notes and comments, pictures, embedded Office files, shapes, fields, bookmarks, controls and links. They report skipped content with counts and locations.
- DOCX dumps preserve smart tags, nested tables and tracked changes, including deleted text, moves, formatting history, authors and dates.
- XLSX dumps replay row and column bands, merges, notes, frozen panes, margins, print titles, page breaks, sheet protection, and supported filters, named ranges and validations. For external formulas, dumps warn and keep cached values when available. Best-effort batches accept long runs of plain cells.
- XLS users can insert cells by shifting right or down and delete cells by shifting left or up, with formulas and references adjusted across worksheets.
- XLS users can insert sized or hidden rows and columns, edit named range scopes and comments, add typed cells with hyperlinks, read array formula ranges, create hidden sheets and control validation dropdowns.
- XLSX users can sort and filter PivotTables, display percentages and running totals, repeat or merge labels, and separate row groups with blank lines.
- Subtotal captions of XLSX and XLSB PivotTables now show dates as Excel does when a column mixes dates with other values.
- ODT users can add, query and edit page and column breaks at paragraph boundaries. Dumps warn when replay limits omit breaks or when page styles or numbering restarts cannot be preserved.
- ODT users can edit comments and replies across paragraphs. Dumps warn when a range becomes a point or replay limits prevent keeping a comment.
- ODT and FODT users can set and replay script-specific default fonts, text and paragraph formatting, tab stops, hyphenation, line breaking, mirrored margins and gutters.
- XLSX and XLSB charts added with `dataRange` name their series by the header cells, so renaming a header in Excel renames the series. Setting `name` makes the name literal text again.
- XLS cell formulas can use `TEXT`, `COUNTIF`, `SUMIF`, `INDEX`, `MATCH` and the other built-in functions of Excel 97.
- XLSB and XLS dumps warn once per sheet about each kind of content they leave out: notes, conditional formats, data validation, hyperlinks, merged cells, panes, page settings and breaks, protection and drawings. They also name defined names they leave out.
- ODT users can create list styles, edit level labels and fonts, apply new styles to paragraphs and headings with `numId`, and replay supported lists with their restarts and continuations.
- XLSB users can create pivot tables from worksheet ranges, tables and defined names, then refresh the saved results in Excel. Times and early dates keep their order on refresh, and renaming a source sheet updates its pivot caches. XLSB workbooks with VBA procedures that omit their description fields now open.
- XLSB users can change pivot table settings, rebuild worksheet reports, also when Excel has saved them, and remove reports while keeping shared caches.
- DOCX users can replay the lists of paragraphs and styles from dumps, add, resize, replace and remove embedded files, set and read script fonts, theme fonts, underline color and character styles on whole paragraphs, change the title of a contents table, and switch equations between `display` and `inline`.
- PPT users can insert formatted text runs before or after a run or line break without extending a neighboring hyperlink.
- PPT users can add paragraphs with alignment, level, indents, tabs, spacing and lists, set the direction and language of speaker notes, add slides with a background, transition and timing, and add shapes with links and screen tips. Assigning the displayed text preserves blank paragraphs and tabs. Text animations follow surviving characters and paired paragraphs. Removing an effect reports the slide, shape and a sample of its old text. A batch can change a title and remove the slide.
- RTF users can add bookmarked text, query by ID, rename both markers and move points or isolated plain labels. Names are unique across stories. Renames warn about fields that still use the old name. Dumps keep run formatting when a bookmark cannot be replayed.
- RTF users can edit and replay hyperlink URLs, document locations and label formatting. Labels show equations, object results and shape text. New links stay visible beside hidden text. DOC, DOCX and ODT conversions preserve hidden and visible runs in labels. Edits preserve bookmarks, notes and comments. Dumps warn about lost formatting, objects and tracked changes, and leave out deleted label text.
- RTF users can read, query, edit and replay document properties at `/`, including Unicode titles and author names saved by Word and LibreOffice. Revision numbers can be set from 1 to 31681.
- RTF users can add, format, edit, remove and replay default, first-page and even-page headers and footers in every section, change the text of existing footnotes and endnotes, and remove them. The character formatting of text in a named paragraph style, as in most headers from Word, cannot be changed in place yet.
- RTF users can add and edit footnotes, endnotes, comments, lists, headers and footers, insert page, column and line breaks, and edit styled text beside fields. Dumps retain section settings, table alignment and indentation. They warn about unsupported section boundaries, list formats, cell line breaks and objects omitted to fit replay limits. Best-effort replay keeps numbered text and note anchors in large documents, and batch warnings identify the affected property.
- RTF users can edit pagination on styled and numbered paragraphs, read list number formats and start paragraphs with right-to-left text. Table indents take precedence over padding changes. Replacing or deleting Unicode text preserves the surrounding formatting. Replay keeps text directly after tables, accepts large batches of formatted paragraphs and reports skipped numbering properties. Best-effort replay keeps valid paragraphs even when many commands fail. Adding headers and footers with different fonts or colors is faster.
- PPTX dumps match layouts by name or type, replay formatted tables, shared pictures, connectors and nested groups in drawing order, and keep links and formatting on individual text runs. They report hidden drawings, skipped charts, lost formatting and objects omitted to fit replay limits. Batches can add formatted text boxes to new slides, and equation queries run faster on dense slides.
- PPTX users can group shapes, pictures, charts and connectors with `add --type group`, take a group apart with `ungroup`, and read and set the `x`, `y`, `width` and `height` of equations. New notes pages show the slide, and formatting a paragraph also formats its end, so that PowerPoint no longer reports mixed formats.
- XLSB users can read and query pivot table sources, fields, values, layout, styles and totals. Dumps and conversion to XLS or XLSX report omitted pivot tables.
- XLS users can read and query pivot table sources, fields, filters, aggregates, layouts, totals and styles, and remove a standalone range-backed pivot with its result cells and cache. If a pivot exceeds a reader limit, its name and range remain available and other pivots still load. If removal is blocked, the error identifies the obstacle. Dumps and conversions warn when they omit pivot tables.
- XLSB users can convert the type of a cell, write rich text, merge lists of ranges together with other properties, set theme colors and fonts, lock the workbook structure or windows, set a sheet password, comments on defined names and the negative color, axis and direction of data bars. Conversions from XLSB to XLSX and XLS keep icon sets.
- DOC supports creating formatted body tables, switching between fixed widths and AutoFit, and replaying plain rectangular tables from dumps.
- DOC users can set document defaults, final-section page layout and Word preferences on `/`, replay supported settings and recalculate sequence fields.
- DOC users can append a section break with `add --type section`, set the preceding section’s layout and keep the final section’s settings and linked headers and footers.
- DOC users can move and remove section breaks, replay section layouts with their headers and footers, and format paragraph marks, line spacing, character indents and text alignment. Text added after a break under `/body` starts the new section without a blank line, and text behind a break can be edited, searched and merged. A break added under a paragraph leaves its paragraph mark as an empty line in the new section. Dumps of large files keep as many sections and extra paragraph settings as a replay takes, and always the text.
- PPTX users can set bevels, depth, lighting, material, warped text, gradient and outlined text, subscript and superscript, fill shapes and table cells with pictures, add shadow and glow to pictures, control the volume, start, repetition and trim of audio and video, and set the direction and language of speaker notes.
- PPT users can add, edit and remove connectors that stay attached to shapes when these move, dump and replay shapes, text boxes and connectors with their stacking order, and read the `id` of shapes, placeholders, tables, groups and charts.
- DOCX users can set, find and replay the Word text effects `textOutline`, `textFill`, `w14shadow`, `w14glow` and `w14reflection` on text and styles, add pictures with a link, effect margins, a decorative mark or an SVG image with its fallback, and change the type of a break.
- ODP users can style runs, read Impress comments, and format and merge table cells. PowerPoint displays slide backgrounds and picture descriptions. Dumps give one formatting warning per slide, including fills on skipped shapes, and a separate warning for omitted comments.
- ODP and FODP users can style connector lines, set custom dash patterns and marker widths, choose attachment sides, reorder drawings, and group or ungroup shapes. Dumps preserve drawing order in plain nested groups. At replay limits, they retain equivalent dash presets and warn about omitted patterns or stacking order. Group edits that would lose hyperlinks, animations or group metadata are refused.
- ODP and FODP users can edit and replay two-color gradients, hatch patterns and shape opacity. Gradient angles follow the ODF version and source program, including older versions of Impress. Packaged ODP files also support picture fills and insets.
- ODP and FODP users can rotate and mirror shapes and pictures and set the dash, arrowheads, caps, joins, color, width and opacity of their lines. `x`, `y`, `width` and `height` of a turned object describe the box before the turn, and dumps replay turned text boxes with their lines.
- DOC users can add, edit, remove and replay headers and footers, fields, footnotes, endnotes, page, column and line breaks, and contents tables, and format hyperlinks when they add them.
- XLSB users can add, edit and remove worksheet charts with the same properties as in XLSX, and dumps replay the charts that `add` can build again. In both formats, setting `x`, `y`, `width` or `height` of a chart or shape moves it by whole cells and keeps its offsets inside the cells.
- DOC users can number paragraphs, restart and continue lists, add and change list definitions, levels and instances, and replay them from dumps. A paragraph added to a DOC no longer passes its layout on to the next one.
- RTF users can add and remove inline PNG and JPEG pictures, hyperlinks, fields with cached results, and point bookmarks in body paragraphs.
- ODS and FODS users can add and remove charts with the inputs of XLSX charts, from sheet ranges or literal values. Flat spreadsheets also support chart edits.
- PPT users can add slides with a layout, title and body text, then dump and replay the slide size, slide names, layouts, backgrounds, and titles and bodies with their positions, names, visibility, hyperlinks and text formatting.
- XLS users can read, set, clear and replay the criteria of worksheet filters, which show and hide rows, set `autoFilter` on a sheet, and format cell ranges faster on large sheets.
- XLSX users can change the source, fields, values and position of pivot tables, also of those that Excel saved. A change that would lose something in the report or cover used cells is refused.
- XLSX users can remove pivot tables with their report cells and unused caches. Removing a sheet removes its pivot tables. Pivot tables that slicers, timelines, pivot charts or `GETPIVOTDATA` formulas use are kept with an error.
- XLSX users can create pivot tables from a range, table or defined name, with row, column and filter fields, eleven aggregates, subtotals and grand totals. The sheet shows the results at once.
- DOC users can create, rename, format and link paragraph and character styles, remove unused custom styles, and replay styles with the text that uses them.
- PPTX users can add, edit, and remove main-sequence animations on shapes, pictures, charts, and paragraphs, including motion paths and chart builds.
- DOCX users can add, edit, remove and replay text and picture watermarks across section headers.
- ODS and FODS users can insert, remove and move rows and columns in filtered sheets and keep database ranges with sheets they rename, move or copy.
- XLSX users can sort a sheet or range by multiple columns, keep a header row and read or clear the saved sort order.
- XLSX users can remove cells and ranges, shift cells left or up, and insert or delete whole rows and columns with updates to ordinary A1 references across sheets.
- RTF users can create tables with data, column widths and borders, insert rows, append cells, and remove rows or tables. Dumps keep body tables in paragraph order.
- PPTX `get` shows inherited text formatting and its sources on shapes, placeholders and runs, including table cells, plus theme names and presentation statistics at `/`.
- ODP and FODP users can add, edit and remove lines and connectors, attach endpoints to shapes, and replay slides, text boxes and connectors from a dump.
- XLS users can read, write and replay rich text in cells and edit underline and strikethrough on individual runs.
- XLSX users can create tables over cell ranges, with headings, a style and a totals row, and remove tables while keeping their cells. Editing a heading cell renames the table column.
- DOCX users can format whole paragraphs with `bold`, `size`, `color` and other run settings, edit the paragraphs of text boxes, address elements by their stored identifiers, and list content controls and form fields with `view forms`. `formula` is accepted wherever an equation takes `latex`. In `litchi-docx`, `text_box_stories()` returns the text boxes with their stories, `edit_text_box` edits one, `format_body_paragraph_runs` formats the runs of a paragraph, and `Refusal::TextBoxCopies` reports stored copies that differ.
- In `litchi_xlsb::sheet::settings`, `Edit::set_sizes` applies a list of `Resize` requests and reports which changed the sheet. Atomic and best-effort XLSB batches can update thousands of heights, widths and cell values within the existing undo history limit.
- DOCX field edits preserve nested fields and store instructions without running commands or loading external content. `query field` lists nested fields, and `query toc` includes cached page numbers.
- DOCX users can add and edit block and inline content controls, including checkboxes, date pickers, lists, placeholders and locks.
- XLS users can reposition existing legends, change chart and plot fills, and edit blank-cell display, pie and doughnut settings, bubble scale and 3-D series spacing. Dumps warn about omitted charts.
- XLS users can inspect chart series and edit names, equal-length ranges, colors, line styles, markers, smoothing and negative-value fills on existing two-dimensional charts. Supported extended fills and lines retain exact RGB colors.
- DOC users can format runs with script fonts, languages, coloured underlines, borders and patterned shading, and apply text formatting to paragraphs, cells, footnotes and endnotes.
- DOC users can edit page borders, line and note numbering, paper trays, form protection and text direction, and set metadata and page settings together, including in files saved by LibreOffice.
- ODT and FODT runs, paragraphs and headings support script-specific fonts and languages, letter spacing and text effects. Dump replay preserves spaces around hyperlinks and after line breaks, tabs and explicit spaces.
- ODT users can add and format headers, footers, footnotes and endnotes, add hyperlinks with anchors, tooltips and formatting, and replay them with bookmarks from a dump.
- ODT users can add, resize, position and remove pictures and text boxes, change wrapping and alternative text, and replay supported frames from a dump.
- In ODT and FODT, `/` edits the first master page’s paper size, orientation, margins, columns, numbering format and writing direction. Hyperlink edits respect local XLink prefixes, and dumps keep the visible text of links without a usable URL.
- XLS users can crop pictures and add, replace or clear external hyperlinks. Dumps store each shared PNG or JPEG once and warn about omitted picture offsets and formatting.
- RTF users can resize, crop and replace inline pictures, edit their alt text, and set page and line numbering, text direction and paper trays for each section. Cropping keeps the drawn size. If that size is unknown, supply the width and height with the crop. Word compatibility pairs now count as one inline picture, so saved `picture[N]` paths may shift.
- ODS and FODS users can read, add, and format cell text runs, remove rich-text cells, and edit sheet autofilters. With `--unsupported warn`, run edits skip unsupported properties and apply the rest. XLSX to ODS conversion keeps run fonts and sizes in mixed-script text and phrases containing spaces. Dumps warn when they omit run formatting.
- DOCX users can set table padding, direction and style flags, format rows, and edit cell widths and merge markers. Dumps warn about omitted pictures.
- DOCX users can set the final section’s layout from the document root, override note formatting by script, edit control aliases and tags, and batch run additions in a table cell. Warning mode keeps supported edits when layout or control changes are unavailable.
- DOC users can set paragraph borders, patterned shading, tab stops and grid alignment, adjust right indents automatically, and append paragraphs to files saved by LibreOffice.
- ODT and FODT users can read and edit the title, subject, description, author, last editor and keywords at `/`, and read the creation date, modification date and revision number.
- PPTX users can add slides without naming a layout or by layout type, set transitions while adding a slide, address cells as `cell[R,C]`, use translucent colors such as `#FF000080` or `80FF0000` on shapes, lines, text, cells and borders, fill shapes, cells and table rows with gradients, and add objects to slides with hundreds of shapes. Eight digits without a `#` are now `AARRGGBB` in slide backgrounds, shadows and glows too, so `FFFF0000` is red. XLSX shadows and glows follow the same rule, and chart colors read `#RRGGBBAA`.
- PPTX users can read drawing IDs, reorder drawings within slides and groups, attach or detach connector ends, and resize groups proportionally.
- PPTX users can set slide, layout and master backgrounds, advance slides by time or click, and apply table borders around merged cells.
- XLS users can edit workbook calculation settings, the active tab, object visibility, passwordless structure and window locks, and company and manager metadata.
- XLSX users can rename unreferenced tables, fit columns to formatted values and set the validation dropdown flag. XLSX dumps warn about omitted tables, column layout and print titles. XLSX and XLSB column edits keep column ranges ordered and disjoint.
- XLSB users can create and rename tables, edit column headings and table styles, and read totals functions and labels. Setting a heading cell renames its column; clearing it or giving two columns the same name is refused. Dumps warn when they omit tables.
- XLSB users can replace embedded pictures in place, move pictures while keeping their sub-cell offsets, and set rows and columns to repeat on every printed page.
- XLSB users can set shadow, glow, soft edge, reflection, gradient fill and link of shapes and pictures, and crop pictures or change their opacity. XLSB dumps warn once per sheet about pictures they skip.
- XLSB users can set sheet gridlines, headings, paper size, page fitting and margins, and read manual page breaks and sheet protection details.
- DOCX users can set fonts, kerning, shading, borders, emphasis marks, direction and vertical alignment on runs, set the font of a whole paragraph, and add borders, shading and East Asian line breaking to styles. Dumps replay these properties and warn when a shading color loses its theme reference. Long documents with many formatted runs now replay in one batch.
- ODS and FODS users can format shape text, alignment and margins, adjust picture opacity, and set shadows on shapes and pictures.
- ODS and FODS users can group and collapse rows and columns, set print titles and auto-filters, and edit cells within groups and print titles.
- XLSX data bars can now use custom negative and axis colors, axis positions, and display directions.
- ODS users can edit embedded chart titles across scripts, legends, axes, gridlines and bar spacing. Dumps warn when a sheet contains charts.
- DOCX users can add and edit shapes and text boxes in body paragraphs, including single shapes Word wraps in alternate content. Text edits keep soft breaks and formatting. Edits update the VML fallback or remove the legacy shape when necessary, including when moving a line. Only shapes with a text box story now count toward `/body/textbox[N]`, so saved paths may shift.
- Find and replace text in Pages, Numbers and Keynote, including shapes and text boxes. Match case or whole words and undo all replacements in one step.
- XLSB users can edit pattern fills, diagonal borders, cell locks, hyperlink labels, subscript, superscript and rich-text runs. As in XLSX, `fill` now reads and recolors the foreground of a patterned cell. `fill=null` clears the foreground but keeps the pattern. Use `fillPattern=none` to remove it.
- Edit chart plot options in DOCX, PPTX, XLSX and XLSB, and position XLSX charts with cell ranges.
- RTF users can edit paragraph shading, borders, tabs, direction and line spacing, choose fonts by name or theme and set languages by script, and apply Word styles such as Title and TOC Heading with their spacing, kerning and numbering. Use `--unsupported warn` to skip unsupported properties and keep the rest of the edit.
- RTF edits can add fonts and colors, apply run effects and fills, and set paragraph spacing, hanging indents, outline levels and widow control. Dumps now replay fonts, colors and highlights. Paragraphs under a document-wide `\widowctrl` now report widow control, and DOCX and ODT exports keep it.
- RTF users can format existing tables, rows and cells, including column widths, borders, Word-compatible cell padding and exact or minimum row heights.
- `litchi markdown` now prints embedded pictures from PowerPoint, Excel, OpenDocument, RTF and iWork as `data:` URIs on standard output. With `--output`, the Markdown links to image files under `assets/`.
- ODS and FODS users can edit whole-cell hyperlinks, tooltips and display text, merge ranges by cell address, and unmerge them from their anchor cells. Dumps omit links and merges with one warning per sheet.
- ODS and FODS users can set cell borders, alignment, text decoration, locking and common number formats. Dumps warn once per sheet when they omit these properties.
- DOCX users can format cell text, fills, borders and diagonals, control wrapping and fitting, and span unused trailing columns. Cell reads now show explicitly disabled `nowrap`, `tcFitText` and `hideMark` flags as `false`.
- PPT users can set solid, gradient, pattern and picture backgrounds on slides and masters, rename masters, read legacy heading and body fonts, and set tab stops on single-paragraph text boxes. PPT slide backgrounds now keep the opacity of eight-digit colors, `#RRGGBBAA` or `AARRGGBB`, as PPTX does.
- PPT shapes support two-color patterns, stretched or tiled pictures and multi-stop linear gradients, including in files saved by LibreOffice. PPT and XLS keep shared pictures when a frame is removed. DOC refuses to overwrite a picture used by another shape.
- Replace embedded PPT pictures without changing other frames that share the image, and read or set two-color linear gradients on PPT shapes. Old pictures and text can remain recoverable in edited PPT and XLS files.
- PPT users can read Microsoft Graph series and edit existing chart titles, axes, gridlines and bar spacing. The CLI warns when the slide preview needs refreshing. When slides share a chart object, each of them now lists it, so later charts on such a slide move up by one in `chart[N]`.
- XLS users can edit existing axis titles, linear scales, axis order, gridlines, bar spacing and overlap, and point color variation on embedded charts and chart sheets.
- RTF users can select document fonts, colors and highlights for runs and new paragraphs. When a style’s character formatting changes, existing text keeps its own formatting.
- PPT users can read and set the proofing language (`lang`) of text runs, paragraphs, shapes, placeholders and new text boxes. Text formats that PPT cannot store are refused with the reason.
- Binary PowerPoint users can name slides, edit solid master backgrounds, add unattached connectors and read connector endpoints, picture IDs and embedded theme fonts. The `/theme` read now reports values shared across slide masters and overriding slides. Corrected colors and scheme names come from the active palette, ignoring alternate palettes. Legacy scheme colors are editable in decks without embedded themes or color maps.
- Binary PowerPoint now reports row heights and column widths in slide units for offset and scaled tables. Users can resize rows and columns, edit existing borders and set table alt text. Slides with unique drawing IDs and unshared shape IDs support adding, positioning and styling shapes and text boxes even when a new ID cluster is needed.
- ODP users can insert slides with a layout, title, body and speaker notes. They can add and edit notes and comments. Adding or moving a comment respects the namespace prefixes in the file. Editing a comment, including an empty one, preserves unrelated attributes, their spacing and extension data.
- ODP and FODP users can add PNG, JPEG and GIF pictures at their natural size and crop them by length. LibreOffice Impress now displays changes to shape fills and opacity.
- ODP and FODP users can read slide text and notes, hide slides, set solid backgrounds, directional transitions and advance timing, edit picture alt text and opacity, and add or remove shape and picture links.
- ODP users can set fonts, highlights, capitalization, strikeout and letter spacing on shapes, text boxes and runs, adjust paragraph alignment, margins, indentation and line spacing, and raise or lower individual runs.
- ODT and flat ODT users can set paragraph borders, padding, shading, tab stops and contextual spacing, and mix bullets and decimal numbering without counting bullets as numbers.
- ODT and flat ODT users can edit named paragraph and character styles, inspect inherited formatting and replay large batches of formatted paragraphs. Style queries use `name` for the display name and `id` for the stored identifier.
- ODT users can apply named character styles to runs, format paragraphs and headings, keep lines together and control widows and orphans.
- ODT, ODM and OTH users can format tables and cell text, set column widths and row heights, and repeat header rows across pages.
- `litchi markdown` exports a file or ZIP with deduplicated images, preserves Word picture frames, converts legacy images, skips empty links, and supports dollar or LaTeX math.
- DOCX users can crop inline and floating pictures, add floating pictures, and change their position, text wrapping and placement behind text.
- XLSX users can crop worksheet pictures, adjust opacity, mark pictures as decorative, and add, change or remove external links. Dumps warn once per sheet about skipped pictures.
- XLSX users can add, edit and clear glow, outer shadows, reflections and soft edges on shapes and pictures. Shapes also support linear gradients and external hyperlinks.
- RTF users can add formatted paragraphs, edit superscript, subscript and character spacing, and read style formatting inherited from parent styles.
- XLSX users can edit workbook privacy, date compatibility, object visibility and lock flags, and inspect calculation, page setup, page breaks and sheet protection details.
- XLSX and XLSB users can add and remove sparklines, change individual ranges and destinations, and format whole sparkline groups.
- XLSX users can inspect pivot sources and fields and edit an existing pivot table’s name, style, layout, totals, caption and blank rows.
- XLSB users can add formatted cells without overwriting values or formulas, set worksheet direction, and edit document properties at the workbook root.
- XLSB users can resize, hide and group individual rows and columns, fit columns to text, set column number formats and change workbook calculation settings and the date system.
- XLSX users can repeat pivot labels, select classic layout and set subtotals for outer fields or all axis fields. They can also inspect theme names and change theme colours and fonts.
- DOC edits can insert formatted paragraphs, write Word 97-compatible alignment and indents, and set outline levels, pagination, spacing, underlines, superscripts and subscripts.
- DOC users can insert a run at a chosen position in a body paragraph and apply an existing character style with direct formatting.
- DOC users can format top-level tables, rows and cells with inline or Data stream properties. Edits keep Word’s compatibility copy in sync for older readers.
- DOC users can set text direction and solid fills on paragraphs and runs, change line spacing rules, and preserve direct alignment and indents when changing style and direction together. Runs support automatic text color over a style, script-specific fonts from the document, complex-script bold, italic and size, proofing, kerning and baseline position.
- DOCX users can add section breaks that preserve the current layout and edit borders, page and line numbering, footnotes and endnotes per section.
- DOCX users can set and clear custom tab stops and paragraph-mark formatting, change text direction, and adjust line breaking and spacing.
- PPTX users can set the outline level, left and right margins, first-line or hanging indent, line spacing, tab stops, list style and default language of new and existing paragraphs. Dump warns once per slide when replay would lose individual paragraph formatting.
- PPTX users can edit shape and outline opacity and linear gradients, pattern fills, inner and outer shadows, glow, soft edges and reflections.
- PPTX users can size and style new tables, merge cells, and edit wrapping and diagonal borders. New connectors can snap to facing sites on two drawings. Retargeting an existing connector keeps its position.
- PPTX users can name shapes on creation, set or reset preset adjustments, style new connectors, and read endpoint IDs and site indexes.
- DOCX users can edit document settings and East Asian paragraph defaults, inspect protection and recalculate SEQ fields from the document root.
- DOCX users can read theme and scheme names and change theme colours and Latin and East Asian fonts. Cached text colours remain unchanged.
- DOCX documents support reading and setting default fonts, text formatting, paragraph alignment and spacing.
- DOCX users can add legacy text, checkbox and dropdown form fields and read, edit or remove them by name or position.
- DOCX edits can close an open bookmark by name or ID, manage editing permissions for a range, and add, change or remove absolute position tabs.
- PPTX can read the default body font and edit slide size, numbering, reading direction, compatibility mode, privacy on save, printing and slideshow playback. Resizing keeps shapes in place at their original size.
- Binary PowerPoint users can set slide presets and notes dimensions, adjust text box insets and autofit, inspect inherited formatting and edit shadows on shapes, lines and pictures. Shadow colors follow the same theme slots as PPTX exports.
- PPT edits can create, change and clear photo album settings for grayscale pictures, captions, layout and frame shape.
- ODS users can set tab colours, sheet visibility, keyless protection, print areas, frozen panes, zoom and gridlines, and adjust row and column sizes, visibility and default cell styles.
- ODS users can edit calculation settings and workbook metadata, inspect Calc views, and add or update cells with font, fill and wrapping options. ODS cell selectors now compare `value` against the stored value, as in XLSX, XLS and XLSB. Use `display` to match the displayed text.
- XLS users can freeze and unfreeze worksheet panes, edit metadata at the workbook root, and replay both changes from a batch dump.
- XLS users can merge and unmerge cells, set column number formats and mark text with a quote prefix.
- XLS users can group rows and columns and mark groups as collapsed. Column autofit in XLS and XLSB now measures formatted cell text.
- XLS users can set print areas, repeating rows and columns, headers, footers, tab colors and worksheet protection with optional legacy passwords.
- XLS users can set cell borders and diagonal lines with palette colors, rotate or stack text, and choose the reading order.
- XLS cells retain formatting after insertion and support subscript and superscript. Worksheets expose hidden gridlines and headings and support zoom and direction changes.
- XLS users can add a formatted value or formula at a specified address or in the first free cell of a row.
- XLS cells support reading, adding, editing and removing rich-text runs with bold, italic, font, size, palette color, subscript and superscript formatting.
- In XLSX, XLSB and XLS, `table` finds declared tables and read-only blocks inferred from headers. `table[N]`, `table[last()]` and `listobject` select only declared tables. Use `detectedtable` for inferred blocks only.
- DOCX, PPTX and XLSX charts support appending series, setting bubble sizes and assigning secondary axes. Series formatting also works in XLSB.
- DOCX, PPTX, XLSX and XLSB charts support editing axis scales, ticks, labels, gridlines, visibility and crossings. Select the second value axis with `axis[@role=value2]`.
- DOCX, XLSX, PPTX and XLSB charts support editing title, legend and label fonts, fills, gradients, borders, built-in styles, rounded corners and 3D views.
- XLSB worksheets can read, write and edit separate odd-page, even-page and first-page headers and footers, including page selection, scaling and margin alignment.
- Pages, Keynote and Numbers can edit title, author, keywords and description in package metadata and generate a new document identifier for a copy while preserving the IWA contents.
- XLSB `PageSetup` reads, authors and edits page order, black-and-white and draft printing, copies, print resolution and the first page number; authored print options precede margins as [MS-XLSB] orders them, and edits check only changed values so a stored setup outside the authoring domain writes back unchanged.
- DOCX footnotes and endnotes support direct bold, italic, underline, font, size and color edits on plain notes, written to both ordinary and complex-script slots so a later text replacement keeps them. Notes with fields, links, content controls, tracked changes or text beside the reference mark, notes parts with compatibility markup, escaped namespace declarations or another owner, and ambiguous note identifiers are refused, as is a color change on a run painted by a Word 2010 text fill or outline.
- XLSX edits can set font, alignment, fill, border, protection, quote-prefix and number-format properties on a worksheet created in the same edit through the matching `NewSheet` methods; equal formats on new and existing worksheets share one cell format.
- XLSX edits can add, replace and remove hyperlinks on a worksheet created in the same edit through `NewSheet::put_hyperlink` and `NewSheet::remove_hyperlink`; the worksheet gets a relationships part only for external links.
- Source-backed XLSX hyperlink edits can add, retarget and remove external links. New links receive unused relationship IDs and removed links drop their relationships.
- Both XLSX hyperlink editors preserve unrelated `mc:AlternateContent` and return `Error::Unsupported` for branch-dependent links, even when namespace declarations use character references.
- XLSB worksheet settings edits can change the paper size, scale, orientation, fit-to-page, margins and print options of an existing worksheet through `Edit::set_page_setup`, keeping unchanged records byte-identical.
- PPTX edits set `highlightClick`, `history` and `endSnd` on a shape's click or hover action and embed, replace or remove its WAV sound, and action settings read them back.
- PPTX edits write hover actions on shapes and text runs, and removing or replacing a click or hover action removes the hyperlink or slide relationship it no longer uses.
- XLSX tolerance reports include the number of shared formulas replaced by cached values or blank cells.
- Pages exposes floating text and tables through `Package::page_drawables()` and `Package::page_text_blocks()`. Plain text and Markdown include those objects even when the body is disabled. Read-only `/drawing[N]` paths expose page numbers and table dimensions in Rust and Python.
- Numbers reads controls and display formats in later row tiles and reads a stored decimal alongside a pop-up menu.
- Numbers recognizes automatic display formats on saved formula results and distinguishes the active format from a retained Text or Number setting.
- Markdown export supports Numbers worksheets and PPTX tables. Pages, Keynote and PowerPoint tables retain blank cells and empty grids. Merged cells use HTML row and column spans.
- Pages Markdown export keeps footnote and endnote references in the body and places their definitions at the end.
- Pages and Keynote cells expose their formula expressions through the read-only `formula` property.
- `PresentationView::slide_texts()` returns one string per slide, including Keynote tables and speaker notes. Python includes Keynote tables in `Slide.text()`.
- The CLI, Rust and Python APIs can export Excel workbooks to ODS when conversion and ODS support are enabled.
- Python conversion reports identify worksheet objects by sheet and source index. They expose XLSB validation warnings and PivotTable losses, including rule counts and cache limits.
- XLSB workbook nodes expose the leftmost tab through `firstSheet` and the calculation mode through `calc.mode`.
- Excel conversions preserve supported font changes in shared and inline strings, including bold and italic runs when converting between XLSB and either XLS or XLSX. XLSX and XLSB exchange mapped pronunciation guides and their cell-specific visibility. The conversion report flags omitted readings.
- Numbers formula cells expose the typed saved result through `cachedValue`. Selectors that match `text` keep using the stored expression or numeric seconds.
- Insert or remove rows and columns in unrotated binary PowerPoint tables while retaining compatible merges, borders and gradient fills. New cells accept initial text and custom dimensions.
- In binary PowerPoint (PPT) files, the `name` property now renames top-level slide placeholders, tables and media frames. LibreOffice may drop or replace these names on import.
- ODP and FODP users can format table cells, resize rows and columns, set table alt text and toggle header and banding styles.
- In OpenDocument presentations, you can style text boxes, change fills and outline colors, move rotated shapes, read connector endpoints, and edit slide-show settings.
- OpenDocument Text supports editing body ruby at `/ruby[N]`, including pronunciation, inherited styles, position and alignment. Base replacements preserve embedded content by refusing edits that would remove it.
- XLSX worksheets support layout direction, gridline and heading visibility, page margins, repeating print rows and columns, and individual sheet protection restrictions.
  Changing a restriction preserves the sheet’s protection state, and sheet renames rewrite print titles like other defined names. Dumps do not include these settings yet.
- Binary Word (DOC) body runs now support single and double strikethrough, all caps, small caps, hidden text, highlighting, outline, shadow, emboss and imprint edits.
  DOC edits verify effects across paragraph moves, text changes and run splits. Replay keeps paired effects in order and moves the saved caret consistently when a requested effect was already in place.
- Keynote exports text from nested shapes and slide tables. Pages exports body tables, text boxes, footnotes, headers and footers to plain text, streamed text and Markdown. Pages Markdown preserves merged cells. Python’s `Document.tables()` exposes readable Pages tables in body order.
- Keynote and Pages omit tables from these projections when their cell lists share segments with another table or use more than eight segment references in total. When no table qualifies, the reader skips the table catalog and cell data. Empty tables stay empty, and surrounding text and other readable tables keep their order. Both formats validate text references and report exhausted resource limits.
- DOCX tables support width, indent, cell spacing, row and column band sizes, caption and description edits. Cells support text direction edits.
  Table dimensions retain exact units and accept trailing zeros in percentages. DOCX edits check large values and compatibility changes before publication. Atomic batches check the final header and footer values even when metadata edits intervene. Dumps check font and language values against the replay reader and XML token limits.
- Binary Word (DOC) supports alignment, indents, spacing, keep options and page breaks before ordinary body paragraphs with one text piece and a private formatting run.
  DOC dumps carry custom and inherited fonts in the optional `docFonts` field. Dumps reject missing font records. Replay preserves inherited script fonts and accepts per-script font assignments alongside paragraph styles and character formatting. Atomic replay batches paragraph inserts with their formatting and reports invalid fonts at the originating command. JSON batches reject fractional twips. Style overrides respect the requested underline, and paragraph and character edits keep the document size current for later edits.
- PowerPoint 4.0 and 95 readers expose master text, placeholders and basic character formatting. They read symbol fonts and multilingual text, preserve multibyte characters across compatible runs and reject malformed runs. Windows font character sets take precedence over the document code page when they specify a script. Markdown includes speaker notes, PPTX preserves font runs and uses less memory for small exports, and ODP carries slide and notes text.
- Dual-format presentations use the PowerPoint 97 document when present and fall back to the PowerPoint 95 copy when it is absent.
- Opening and editing RTF files with embedded pictures is faster, including when the hexadecimal image data is split into runs of different lengths.
- Tables directly in the DOCX document body support horizontal alignment, fixed or autofit layout, and default cell padding. Individual cells support vertical alignment and padding on all four sides. Use `document::Edit::set_table_layout_at` in `litchi-docx` or the unified `set` operation.
  DOCX batch dumps preserve these layout settings, including signed 64-bit padding values in twips, and skip formatting reads for plain cells.
- XLS edits and batch dumps now support the workbook date system and font and number format changes on stored BIFF8 worksheet cells, including in workbooks with chart sheets or padded Excel 97 shared string indexes. An incomplete index no longer blocks comments, auto-filters or defined names. Dumps preserve custom default fonts and built-in date formats, and warn when a font name, color or number format cannot be replayed.
- ODT text extraction supports XML with a UTF-8 byte order mark. Plain text and Markdown now include list and outline labels. Markdown retains table headers, row groups, repeated rows and cells, horizontal and vertical merges, and explicit cell spacing. Separate paragraphs in a cell keep their line breaks. Captions and endnotes follow the complete host paragraph. ODT to DOCX conversion preserves list numbering across inline notes and shares definitions for matching starts. Sequences Word cannot reproduce use literal labels.
- ODT text, Markdown and Word conversion retain nested frame text, table cells and cached fixed dates. Empty cells use supported date, decimal and percentage styles with English, German and French number separators. Decimal and percentage styles accept Unicode space separators before percent signs. Only percentage styles scale the value.
- XLSX edits and batch dumps support iterative calculation and full precision, including in Strict workbooks with Excel extension markers. Standalone settings replay before cell edits, including formulas and fills. Changes to calculation mode, iteration and precision share one workbook patch. Dumps warn when they omit settings to fit replay limits.
- XLSX edits can change six accent colours and both hyperlink colours in an existing workbook theme. Dumps warn when they skip the palette without loading the theme XML.
- XLSX workbook edits and batch dumps support the date system, leftmost tab, calculation mode, application name, reported page, word and character counts, and editing time.
- `litchi_spreadsheet_drawing::shape::read_ignoring_invalid_run_flags` lets editors inspect shapes with malformed bold, italic or underline values. The default shape reader remains strict.
- XLSX and XLSB edits can move notes, reorder conditional rules, select existing styles, format shapes and chart series, adjust axes, and change picture titles. Picture `anchorMode` can be set only at creation, and series `smooth` is read-only. XLSX also supports sheet visibility and linked data bar colors and axis position.
- XLSX and XLSB sheets now support editing `header`, `footer` and `orientation`. Conversion between them carries repeating page text and reports landscape print-size differences.
- With the corresponding OpenDocument features enabled, `litchi-convert` reports `Reason::IndependentSourceVerificationUnavailable` for strict ODS imports and strict conversions to or from ODP.
- Strict Excel to ODS export preserves existing loss findings and checks the original XLSX package and XML before publication. It rejects conflicting Unicode paths and malformed or unverified extra fields in either ZIP header. It accepts a [limited single-sheet subset](docs/guide/converting.md) with default column widths and disables printed headers and footers for those exports. Strict XLS and XLSB exports to ODS are refused. These checks also apply when output verification is disabled.
- Binary PowerPoint supports replacing an outline-backed slide title, setting a solid slide background and moving top-level drawing objects in the stacking order. The `zorder` property counts from one at the back.
- Binary PowerPoint exposes slide layouts, master text styles, animation and build records, and embedded chart series. You can reassign compatible layouts and masters, duplicate self-contained slides, attach or detach notes pages, add transitions, insert or remove rows and columns in plain tables, and merge empty neighboring cells.
- PPT-to-PPTX conversion recognizes blank layouts, keeps centered title and subtitle placeholders, and carries supported click-triggered entrance and exit effects into the timing tree. Conversion reports unsupported builds and approximate animation mappings.
- `litchi_xls::SourceBackedWorksheet::visit_cell_hyperlinks` visits readable links without loading the entire Workbook stream. XLS cell queries index links on demand and skip malformed links.
- XLS supports editing single-cell links and tooltips, PNG picture replacement, note visibility, linear chart scales, inline validation choices and the order of single-rule classic conditional formats. Pivot tables expose source and cache details.
- XLS to XLSB conversion can retain drawings, images, charts, note visibility and conditional formatting styles. XLS reads render formula text on demand.
- XLS can change plain chart titles, set picture `anchorMode` without moving the picture, and move a note to another cell on the same sheet with `anchoredTo` while preserving its text runs.
- `litchi_xls::Worksheet::stored_cell_views` visits stored positions without expanding packed blank ranges. XLS cell queries borrow eager cells and shared formulas render on demand.
- Binary Word sections support editing page-number starts and formats, reading direction, right-side gutters and column separators. DOCX-to-DOC conversion stores restarts from 0 through 32766 and defaults an omitted format to decimal. LibreOffice can render some stored page formats differently on DOC import, including `decimalZero` (`07` in DOCX, `7` in DOC). Word conversion preserves hyperlink bases and representable custom timestamps.
- When a DOC section setting appears more than once in a request, the last value wins. Section edits check the original text, formatting pages and section records against the declared WordDocument length, including attached glossaries. Mixed edits can apply paragraph or character formatting before or after changing a section. The editor checks the final stream before publication.
- `litchi_pptx::source::Slide::strict_shape_counts` returns the number of direct auto shapes and the total number of shapes, including group descendants.
- Binary PowerPoint edits now support shape fills, outlines and rotation, picture cropping, brightness and contrast, text and table cell formatting, paragraph margins and indents, row values, hyperlinks, notes, slide timing, metadata and print settings.
  In `litchi-ppt`, `Presentation::shared_shape_text_runs` shares decoded runs across queries and `ShapeEnum::paragraph_text` preserves leading blank paragraphs for addressing. Damaged character formatting blocks text edits but still allows paragraph navigation and changes to a shape’s appearance, name and position.
  Replacing multiple paragraphs now creates one saved revision, including for selections with blank paragraphs or mixed formatting. Unselected paragraphs keep their text and formatting. Rust callers can build these edits with `ShapeTextReplacement::for_paragraphs`. You can also fill an empty shape or comment and format text saved by LibreOffice. Changing a paragraph level keeps explicitly requested formatting.
  Reapplying a uniform value preserves the original bytes. The staging limit counts the final text once per shape, along with the selected paragraph indices. Keyword lists count like joined text. Attached connectors accept line formatting but reject changes to their position, size, rotation and flips.
  Links over dynamic fields are rejected. Group links and tooltips, table cell text direction, placeholder and media names, and table names and descriptions are read-only because LibreOffice discards those edits.
- XLSB worksheets expose `SourceBackedWorksheet::visit_cached_values` for sequential reads of stored cells and cached formula results. DOCX indexed blocks expose their owning container through `IndexedBlock::into_container`.
- Generated-input fuzz targets exercise OPC packages, compound workbooks, OpenDocument spreadsheet grids, and RTF groups from open through publication.
- Fuzz targets build ZIP packages and compound files whose headers, sector chains, directory links and stream sizes disagree, and generate package XML, OpenDocument XML, RTF groups, spreadsheet repeat counts and BIFF cell ranges at and just above their limits.
- Added fuzz coverage for Office editing and conversion, encrypted packages, spreadsheet formulas, OpenDocument round trips, iWork framing, and embedded equations.
- Raw-input fuzz targets read arbitrary bytes as encrypted OOXML packages, VBA projects, OpenDocument spreadsheets and presentations, IWA snappy streams, DrawingML themes, OLE equation objects and facade documents under tight limits. Signature-checked parse targets start from small seed documents.
- XLS cell edits support `protection.locked` and `protection.hidden`. Changing one flag preserves the other. When a cell has no stored format, protection edits use the row format, column format or Normal style, in that order. Protection edits refuse an unresolved parent style. Combine both flags in one native format edit.
- Convert between DOC, DOCX, ODT and RTF in Rust, the CLI and Python, including flat OpenDocument text and templates. Word export supports large tables, styled RTF fields, physical right-to-left alignment and consecutive manual page breaks. DOCX keeps revision boundaries across styled spans and retains page and column breaks within changed text. DOC headers preserve decimal page numbers. DOCX keeps picture accessibility text and RTF latent styles through optional `litchi_docx::compose::CompositionResources`.
- Strict ODT and RTF export to DOC and DOCX now reopens the generated document before saving it. `UnverifiedRendering` flags unsupported source combinations. `OutputNotEquivalent` refuses publication when effective properties differ or cannot be resolved, including differences in tab intervals, paragraph marks, list indentation and page layout.
- RTF imports preserve colour table positions and distinguish automatic text colour from an explicit selection of entry zero. ODT character styles retain enclosing span properties and distinguish literal font families from font-face names.
- RTF import detects escaped text before tables, late paragraph changes and group-local formatting resets. Clearing `TabStops` restores its original value and it again supports Rust constant patterns. RTF import respects Unicode fallback group boundaries and the `\pagebb0` reset. An `AmbiguousUnicodeFallback` finding warns when a skipped control may affect text visibility in another reader. Pictures with missing or nonpositive goals use intrinsic raster dimensions when available. Word export respects source cell padding, field-only header and footer alignment, page-number restarts and explicit border clearing. Binary Word export uses cached results for unsupported nested fields and adjusts note anchors to the resulting text. RTF name and aggregate limits report decoded content sizes and exclude syntax terminators. The RTF depth limit includes the root in its 32 groups.
- Binary PowerPoint edits can resize the slide canvas, mirror shapes and pictures, and flip text placeholders vertically. PPT-to-PPTX conversion preserves the original embedded Microsoft Graph object and its picture preview when a plot cannot be written as a native chart.
- DOCX section nodes expose page setup. Floating shapes, picture placement and crop, embedded OLE descriptors, and content-control type and lock are available through the unified API.
- DOCX revision nodes expose IDs and can accept or reject main-story text, paragraph marks, rows, cells, numbering with recoverable history, previous formatting and paired inline moves. Review works with Track Changes enabled and honors enforced document protection.
- DOCX edits support paragraph borders and shading, content-control locks, text in empty paragraphs, and individual runs in smart tags, insertions and custom XML.
- XLS conversion writes anchored pictures, shapes, chart sheets, embedded charts and visual conditional formats to SpreadsheetML. Export to `.xlsm` to preserve VBA. `litchi_convert::format_for_extension("xlsm")` now returns `Some(FileFormat::Xlsx)`.
- XLSX and XLSB sheets read and set `freeze`, `zoom`, `tabColor`, `protect`, `printArea` and `autoFilter`; merged ranges, pivot tables, sparklines and slicers are queryable nodes; cells expose `link`, `tooltip` and `richtext`. XLSX defined names and XLSX and XLSB table settings are editable, XLSB exposes rich-text runs, font, fill, border and protection keys and edits chart titles, legends and axis bounds, and XLSX workbook dumps include hyperlinks.
- Password-encrypted XLSB workbooks (agile and standard) open through `litchi_xlsb::Package::open_with_password` and `Locked::unlock`, and are published only through re-encryption (`Package::to_encrypted`, `SaveOptions::reencrypt`).
- Markdown export supports CommonMark hard breaks with `LineBreakStyle::Hard`, `litchi markdown FILE --hard-breaks` and Python’s `File.to_markdown(hard_breaks=True)`. LF and CRLF in a cell each produce one `<br>` in both pipe and HTML tables. Break-aware APIs include `litchi_doc::parts::text::{plain_text_breaks, display_text_breaks}`, `litchi_markdown::escape::{paragraph, heading, trim_block_breaks}`, `litchi_pptx::parts::SlideText` and the slide readers’ `text_with_line_breaks`, `litchi_odp::codec::slide_texts_with_line_breaks`, and RTF `Tree::field_line_breaks` and `Tree::note_line_breaks`.
- Excel 4.0 worksheets and Excel 5.0/95 workbooks can be upgraded to a new, editable BIFF8 XLS with a typed fidelity report in Rust, the CLI and Python.
- Binary Word exposes pictures, tracked revisions, legacy form fields, comment anchors and additional formatting through the unified API. Embedded bitmaps can be replaced and tracked insertions and deletions accepted or rejected; embedded-object previews read their `progId` and refuse replacement.
- Word 97–2003 DOC metadata edits support `set_print_driver` for printer, port, driver and product names. `remove("/metadata/print")` erases all three active printer records. Older copies from fast saves may remain.
- DOC paragraph edits retain picture and field anchors, keep the runs of unchanged words, write every change to a paragraph in one update, continue the preceding run’s formatting for typed text and report adjusted proofing and smart-tag ranges with the edit (`Patch::advisory_adjustments`).
- XLS, XLSX, XLSB and ODS export worksheets as bounded Markdown tables with formatted values, hidden-tab headings and merged-cell spans.
- Excel cell displays and the `TEXT` function share en-US number formatting. ODS cell displays expose the producer’s stored text, and ODS cells keep one paragraph per line through edits.
- Conversion output fidelity checks are enabled by default. Use Rust's `ConversionOptions::new().verify_output(false)`, CLI `--no-verify-output` or Python `verify_output=False` to skip them.
  For DOC to DOCX, disabling verification also skips the read-back that can reject unreadable output. PPT shapes are checked before equation edits in both modes.
- PPTX to PPT conversion writes slide masters and layouts as native masters, effects as PowerPoint 2002 timing trees, table styles, merged cells and edge borders, charts as Microsoft Graph objects with a preview picture, and solid, gradient and picture slide backgrounds.
- PPTX nodes read effects at `/slide[N]/animation[K]`, sections and master and layout header/footer flags, add preset shapes, remove grouped shapes and the final slide. PowerPoint 95 and 4.0 files support read-only slide, shape and notes navigation, and PPT files with repeated OfficeArt properties or dangling notes references open with a recorded defect.
- PPT and PPTX presentation nodes expose list styles, paragraph indentation, shape fills and outlines, table cell spans, picture crops, slide transitions and direct backgrounds.
- PPTX edits support shape names and alternative text, rotation and flips, outlines, wrapping and autofit, picture corrections, theme colors and fonts, and run formatting. Set paragraph spacing and numbering on shapes. Runs accept independent Latin and East Asian typefaces with `font.latin` and `font.ea`. Python’s `PptxRunProps` accepts RGB highlights. `Edit::set_text_run_hyperlink` links a run selected by its position among text runs, and `TextProperties::with_kind_position` counts a run position among runs of the same kind.
- PPTX tables support styles, grid widths, uniform row heights, interior dividers, cell-edge borders and vertical text. Tables can move and resize in the same edit. Grid sizing accepts physical units and works with an inherited frame origin. Cell wrapping and diagonal borders remain read-only. OLE frames in markup-compatibility branches report a capability gap.
- Binary PPT edits support top-level frame positioning and sizing, character formatting on shapes and paragraphs, and slide advance timing and transition effects.
- BIFF8 XLS cell edits replace packed cells, inline strings and independent formulas while retaining shared-string formatting and phonetic data.
- XLS supports defined-name and sheet-visibility writes, chart, series, axis, table, pivot and merged-range queries, and worksheet freeze and protection properties.

- `litchi-convert` features `odt`, `rtf`, `ods` and `odp` recognize OpenDocument and RTF
  sources and targets within their family. With `odt`, DOC and DOCX files convert to OpenDocument Text.
  Pairs awaiting an adapter return `Unsupported::NotImplemented`. `Unsupported::TargetVariant` refuses flat
  and template OpenDocument targets, and `LeafError::{Odf, Rtf}` carry those crates' errors.
- `litchi_docx::compose::SectionProps::document_grid` (`DocumentGrid`) keeps the document grid type of DOC and DOCX sections, and DOC list levels keep their level placeholders in the composition model.
- `litchi_odraw` `Meta::file_data`, `File::file_data` and
  `File::file_data_within` restore a metafile BLIP as a standalone file:
  inflated, with a placeable header for WMF and a file header for PICT.
- Document Markdown places inline content it used to refuse: DOC hyperlinks, footnotes, endnotes and pictures, RTF hyperlinks, footnotes and endnotes, and DOCX VML pictures, proofing and comment markers, smart tags, custom XML, tracked changes, field results and page or column breaks. DOC and DOCX field instructions no longer appear in the text; a field without a result shows the button text of `MACROBUTTON` and `GOTOBUTTON` and the character of `SYMBOL`, and `EQ` is refused. DOCX `HYPERLINK` fields become links, other RTF fields show their results in body paragraphs, table cells and notes (a result spanning lines, such as a table of contents, as paragraphs), and the images of one export share a 64 MiB budget, past which they become `![alt]` placeholders. `OpaqueInline::{children, children_with_relationships}`, `OpaqueRunContent::legacy_picture` and `object::LegacyPicture` (`litchi_docx`) and `Tree::{paragraph_text_ranges, notes_with_placement}` (`litchi_rtf`) expose the placement data.
- The `litchi-convert` feature `ods` writes XLS, XLSX and XLSB as ODS with OpenFormula statistical functions, dotted defined names, Excel comparison settings and common number formats, including scaled and engineering displays.
  ODS keeps pre-epoch serials numeric, writes explicit styles for row defaults and carries column formatting through the last row. Conversion reports unsupported Excel errors, macro sheet kinds and format approximations. Limit errors identify the attribute count (`litchi_convert::LimitKind::XmlAttributes`) or uncompressed member size (`litchi_convert::LimitKind::EntryBytes`) and the effective ceiling.
- DOC exposes table list labels through `Paragraph::list_label` and nested
  cell content through `Cell::paragraphs_including_nested`. Markdown renders
  the visible numbers and bullets.
- `LegacyNumbering::word2_sequence_format` and
  `LegacyNumbering::word2_sequence_number` expose the WinWord 2 sequence
  properties. DOC resolves decimal body and outline labels, including
  continuation of the first two outline levels after a pause. It records
  uncertain WinWord 2 and Mac Word 4/5 sequences as
  `word6::Word2Defect::UnresolvedSequenceNumbering`.
- XLS to XLSX conversion preserves worksheet PivotTables, local and external cache sources, saved rows, supported calculated fields, value sorting and combined axes. Local caches with oversized records refresh on load. Over-budget external caches, cache definitions and views produce per-view drop findings. Omitted styles and selections have separate findings. XLS exposes `Reader::pivot_cache_source`, `PivotCacheSource`, `Package::legacy_pivot_table_count`, `Worksheet::{source_pivot_table_count, unreadable_pivot_cache_links}`, `PivotCache::{calculated_items, row_shared_indices, has_saved_records}`, `PivotCacheField::{formula_expression, formula_records}` and `ConsolidationBuiltInName::code`. XLSX exposes `authoring::{PivotParts, write_to_with_pivots}` and `TableLayout`. `pivot::cache::SharedItemTypes` describes inline values. XLS reads continued pivot layouts and calculated cache records, and reports missing invalid rows and missing terminal EOFs on complete caches as `WorkbookDefect::PivotCacheRecordsMissing` and `WorkbookDefect::PivotCacheEofMissing`.
- `litchi_doc` reads Word 6.0/95 auto-numbering: paragraph levels and
  descriptors (`ParagraphProperties::legacy_numbering`, `LegacyNumbering`)
  and section outline numbering (`Section::outline_numbering`,
  `OutlineNumbering`); `ListLabelResolver` shows their labels, so DOC to
  Markdown keeps Word 6.0/95 numbers and bullets
  (`word6::Defect::AutoNumbering`).
- `litchi_doc::ListTableDefect` (`Defect::ListTable`): list tables with a
  multi-character bullet, a placeholder for a deeper level, a start value
  above 32767 or an undefined linked style are read instead of discarded;
  a label counting from such a start is refused with
  `ListLabelError::StartOutOfRange`, and DOC to DOCX conversion reports it
  as a degraded numbering finding. A list label that fails to resolve no
  longer advances the counters.
- `litchi_doc::ListLabelResolver` (`Document::list_label_resolver`,
  `Document::elements_with_list_labels` returning `LabeledElement`s) resolves
  the list label Word displays per paragraph, with typed `ListLabelError`s;
  unreadable list tables are recorded as `AuxiliaryTableDefect::ListTables`.
- `litchi_xls::PivotAxis::RowAndData`, `ColumnAndData` and `PageAndData`:
  an XLS PivotTable field on the row, column or page axis that is also
  summarized as a data field (`SXAxis` 0x9, 0xA or 0xC) now reads, instead of
  the sheet's PivotTables being left out as unreadable. Edits keep the
  field's stored axis bits. `PivotAxis::placement` and `PivotAxis::is_data`
  split a value into its row, column or page placement and its data bit.
  A field with the data bit and no data item naming it is unreadable, and
  `Builder::add_pivot_table` refuses such a field and any axis value the
  reader would refuse.
- `litchi_doc::Document::image_description` reads a picture's alternative
  text (`wzDescription`) from its OfficeArt shape, inline or floating.
- `litchi_doc::Run::displayed_text` and
  `litchi_doc::Document::body_paragraph_displayed_texts` give text as Word
  displays it: a symbol run shows its symbol character and the current page
  number special character shows nothing.
- `litchi_doc::Document::text_boxes_at` returns the text boxes a floating
  anchor shows, including those inside an anchored group.
- `litchi_ops::error::Remedy`, returned by `Error::remedy`, gives the
  recovery an error's suggestion describes as data: a conversion of a
  read-only document, or whether an option raises an exceeded bound.
- `litchi_xls::Error::ReaderLimit` reports a workbook that holds more of
  something than a fixed reader bound (external sheets and cached cells,
  scenario, table-feature and defined-name continuation bytes, PivotTable
  fields, items and views); `litchi::open` classifies it as `limit_exceeded`.
- `litchi_xls::EXCEL_DEFAULT_PASSWORD`: with the `encryption` feature,
  `litchi::open` opens an XLS workbook encrypted with Excel's default password
  without one, as Excel and LibreOffice do, recording
  `WorkbookDefect::DefaultPassword`; another password keeps it locked.
- `litchi_xls::Layout::is_dialog_sheet` reports a dialog sheet's
  `WsBool.fDialog` flag; such sheets read as worksheets.
- `litchi_xls::package::Error::BuilderOutput`: `Builder::build` refuses a
  workbook that would reopen only through a reader repair, naming the
  builder input concerned (for example `"PivotTable"` or `"comment"`) and the
  repair; `litchi::open` classifies it as `invalid_argument`.
- `litchi_convert::Reason::UnreadableStream` names the property-set stream a
  conversion could not read and the `litchi_convert::PropertyGroup` (core,
  extended or custom) it dropped (in Python, `ReasonKind.UnreadableStream`
  with `ConversionReason.stream` and `ConversionReason.dropped`).
  `unreadable_property_set` on the DOC, XLS and PPT packages names an
  unreadable summary-information stream, and `readable_metadata` projects the
  stream that stays readable; `readable_metadata` is also on the OLE
  property-set reader traits.
- `litchi_ppt::shapes::shape_enum::GroupShape::child_bounds` returns a
  group's child coordinate space and `LineShape::endpoints` a line's
  endpoints, the native inputs of group member positions in slide
  coordinates.
- Excel 5.0/95 (`.xls` with a `Book` stream) workbooks and Excel 4.0 (bare
  BIFF4) worksheets open through `litchi_xls::Package` and `litchi::open` and
  read like any XLS (sheets, cell values with formula cached results, number
  formats and dates, fonts and cell formats, merged cells, row heights, column
  widths, notes, view, page and protection settings), with
  `Package::legacy_version` and `Defect::Biff5` and `Defect::Biff4` report
  entries described by the new `litchi_xls::biff5` and `litchi_xls::biff4`
  modules. They are read-only: the unified API returns
  `unsupported_capability` for an edit, a save writes the original bytes
  unchanged, and `File::export` converts them to XLSX; a `litchi_xls` edit
  returns the new `Error::ReadOnly`. XOR-obfuscated files are refused with
  `Error::UnsupportedEncryption(EncryptionKind::LegacyXor)`, and Excel 4.0
  workbooks, chart and macro sheets and Excel 2.x/3.0 files with
  `Error::UnsupportedBiffVersion`.
- Word 6.0 and Word 95 `.doc` documents open through `litchi_doc::Package` and
  `litchi::open` and read like any DOC (text, paragraphs, runs, styles, tables,
  sections, headers, notes, comments, fields, metafile pictures), with
  `Document::word_version`, `Document::word6_omissions` and
  `Defect::Word6` report entries. They are read-only: the unified API returns
  `unsupported_capability` for an edit, a save writes the original bytes
  unchanged, and `File::export` converts them to DOCX; a `litchi_doc` edit
  returns the new `Error::ReadOnly`. Far East and 16-bit-character Word 6.0/95
  documents are refused with the new `Error::UnsupportedLegacyDocument`.
- Word for Windows 2.0 `.doc` files, which are not compound files, open the
  same way and are read-only on the same terms; `Document::word_version`
  returns `word6::Version::Word2`, and what is particular to Word 2.0 is
  reported as `Defect::Word2` entries with a `word6::Word2Defect` class.
  `litchi_doc::is_flat_word_file` recognises such a file, and
  `Package::is_flat_file` and `Package::source_len` describe the package.
  Raw part access, dump and validation refuse them with
  `unsupported_capability`.
- Word for Macintosh 4/5 `.doc` files, also flat files, open the same way and
  are read-only on the same terms; `Document::word_version` returns
  `word6::Version::MacWord`. Their font names come from the file's font
  table, their page size and margins from the document properties, and
  their title, subject, keywords and authors from the summary strings, and
  text without a stored size is 12 points, the format's default;
  properties whose Macintosh layout is not established (borders, shading,
  frame positions, and the whole property group of a fast-saved piece) and
  tables the reader does not interpret are recorded as
  the new `Word2Defect::UnverifiedProperty` and `Word2Defect::UnreadTable`,
  and a font number the file does not name as `Word2Defect::UnknownFont`.
- Word for DOS `.doc` files (not compound files) are detected by their header
  structure and open through `litchi_doc::Package` and `litchi::open`: text in
  the file's MS-DOS code page, character and paragraph formatting, divisions
  with their page layout, running heads as headers and footers, footnotes and
  the summary sheet as metadata, with `litchi_doc::write` (`Header`, `Version`,
  `Defect`, `Omission`) and `Defect::Write` report entries. They are read-only
  like Word 6.0/95 documents and convert to DOCX only; `Document::legacy_version`
  returns the new `LegacyVersion`, which `Error::ReadOnly` now carries, and
  Windows Write files are refused with the new `Error::UnsupportedWriteVersion`.
- `litchi_ppt::powerpoint95::Presentation` reads PowerPoint 95 presentations:
  the version, the slides in order with their title, body and text-box text
  and their notes, and the document properties. `File` opens them read-only
  (text, Markdown, metadata, the presentation view and the text view; node
  reads and edits are refused with `unsupported_capability`, and an unedited
  save writes the exact source), and conversion to PPTX carries each
  slide's text, positions and notes with typed findings for the rest.
- `litchi_ppt::powerpoint40` reads PowerPoint 4.0 presentations (the `PP40`
  stream, Windows and Macintosh) through `powerpoint95::Presentation`, now
  with `is_powerpoint40`, `from_bytes_if_powerpoint40` and
  `from_ole_file_if_powerpoint40`; `Version::is_powerpoint40` tells the
  releases apart and `Version::name` returns `"PowerPoint 4.0"`, and undecodable pages record
  `PowerPoint40Defect` (`Defect::PowerPoint40`). `File` opens them read-only
  like PowerPoint 95 presentations and converts them to PPTX.
- `litchi_doc::Error::UnsupportedStructure` with `litchi_doc::UnsupportedStructure`
  reports a well-formed DOC structure the source-backed editor does not carry
  through an edit.
- `litchi_doc` reports the new repairs as `StyleDefect` variants
  (`BaseStyle`, `NextStyle`, `FixedStyleId`, `PropertyCount`,
  `TruncatedPropertySet`, `PropertySetPadding`, `TrailingPropertyBytes`),
  `StylesheetDefect::EmptyStyleName`, and `AuxiliaryTableDefect::SavedSelection`
  and `TableCharacterCache`; fast-saved piece tables are refused with
  `body_text::Refusal::PropertyModifiers`.
- Typed DOCX compose options through `litchi_docx::compose::Options` and
  `write_with_options`, including caller-selected XML attribute budgets.
- Rust `File::convert_to` and `File::export`, Python `File.convert_to` and
  `File.export`, and `litchi convert` support DOC ↔ DOCX, all six pairwise
  XLS/XLSX/XLSB directions, and PPT ↔ PPTX under `conversion`, with typed
  fidelity reports and caller-selected loss and limit policies.
- Typed XLSB worksheet page and print settings through
  `litchi_xlsb::PageSetup` and `litchi_xlsb::Margins`, including page margins,
  scale, orientation, fit-to-page counts and print flags. The types are also
  re-exported by `litchi::xlsb`.
- Typed XLSB column spans through `litchi_xlsb::builder::ColumnSpan` and
  `Worksheet::set_column_span` or `set_column_span_with`, including supported
  column default cell styles.
- PPT shape-text edits change the length of multi-run text, re-encode
  `TextBytesAtom` text as `TextCharsAtom`, fill empty text bodies and give
  text boxes and AutoShapes a new `ClientTextbox`; formatting, interaction,
  bookmark and field positions follow the minimal edit of the text, and a
  range the edit would cut is a typed refusal. Reading and editing tolerate
  records after `EndDocumentAtom`, OfficeArt array properties without
  complex bytes, simple properties repeated with the same value and group
  children anchored by a host `ClientAnchor` (read as POI reads them, not
  recorded), and an out-of-range text margin or an unreadable Current User
  stream (recorded as `ShapeDefect::OutOfRangeTextMargin` and
  `PersistDefect::UnreadableCurrentUser`).
- RTF `File::set("/metadata", ..)` and `litchi_rtf::Package::edit_info` write
  the `\info` group by exact source splicing, and a paragraph text set on
  Word-style RTF bodies splices the paragraph's own source segment.
- `PropertySetReader::metadata_with_report`, `SharedPropertySetReader::metadata_with_report`
  and `SummaryProperties::tolerance_report` record a metadata stream that is
  not a readable property set (`StreamDefect::UnreadableSummaryInformation`,
  `StreamDefect::UnreadableDocumentSummaryInformation`).

- Unified API: `litchi::open`, `open_bytes`, `open_with`, `open_bytes_with`
  and `create` return one `File` for 21 formats (DOC, DOCX, RTF, ODT, OTH,
  ODM, PPT, PPTX, ODP, XLS, XLSX, XLSB, ODS, ODG, ODC, ODI, ODB, ODF, Pages,
  Keynote and Numbers), implemented in the new `litchi-ops` crate.
- Generic reads include `text`, `metadata`, paths, selector queries, views,
  `capabilities` and `tolerance_report`. Family views cover Pages documents,
  Keynote presentations, Numbers workbooks and ODS worksheets, including
  cached formula values.
- The unified API imports CSV and TSV into existing Numbers tables, edits
  document and section endnotes in Pages, and adds speaker notes to Keynote
  slides that have none. Numbers imports reject inferred numbers and formula
  literals whose shortest binary64 display would change the decimal value.
  Disable inference to preserve numeric fields as text.
- Bounded family text sinks through `File::text_to` and lazy paragraph, table,
  slide and worksheet iterators.
- Bounded view options for documents, presentations and workbooks, with
  worksheet ranges where the format supports them.
- Immutable edits: `set`, `add`, `remove`, `move_to` and `swap`;
  transactions with exact inverse patches; atomic and best-effort batches.
- Atomic saves: `save`, `save_as`, `save_with`, `to_bytes` and `write_to`.
- Edited XLSX snapshots honor `ConversionLimits::max_xml_attributes` during
  conversion and `SaveOptions::xlsx_xml_attribute_limit` during same-format
  publication. Python `File.save` and `save_as` expose the corresponding
  `xlsx_xml_attribute_limit` keyword.
- Find and replace, template merge, field and formula-cache refresh, CSV/TSV
  import, raw part access with XPath edits, and package validation.
- Typed errors with stable codes and suggestions; `OpenOptions` for limits,
  lazy or eager reading and cancellation.
- The `litchi` command line (`litchi-cli`).
- Python `File` API in `litchi-py` with the same operations and typed
  exceptions, as a strictly typed package: `enum.Enum` classes for closed
  vocabularies, `Path` and `Selector` values, `TypedDict` result shapes,
  typed result classes, a generic `Commit[T]`, and element kinds and
  property keys generated from the registry; checked with `mypy --strict`,
  pyright and `mypy.stubtest`.
- Explicit typed facade modules for Word, RTF, Excel, PowerPoint, OpenDocument
  and Apple iWork leaves, including ODF object packages and the canonical
  `litchi_rtf::Error` for RTF builders.
- Text workbooks (`sheet-text`): CSV, TSV, PRN, SYLK, DIF and fixed-width.
- Formula evaluation (`eval`) and caller-supplied-transport web functions
  (`web-functions`).
- Equation conversion between OMML, MTEF, MathML and LaTeX (`equation`).
- A bounded cross-format Office conversion fuzz target (`convert_office`) for
  the supported Word, spreadsheet and presentation family routes.
- Runnable benchmark workloads include matched facade/leaf and independent
  Calamine comparisons. See [benchmarks](docs/benchmarks.md).
- Font embedding, subsetting and discovery (`fonts`, `font-subset`,
  `font-discovery`, `automatic-fonts`).
- Opening encrypted files (`encryption`) and verifying and creating
  signatures (`sign`).
- VBA project inspection (`vba-inspection`).
- User guide under `docs/`, feature checklists for every format, examples,
  fuzz targets and a licensed test corpus.
- `litchi_core::text_output::SheetTextLayout` (`Automatic`, `Dense`,
  `Sparse`), set with `TextOutputOptions::with_sheet_layout`: the sparse
  layout writes one line per non-empty cell, its sheet-qualified reference,
  a tab and its text, with backslash, tab, line feed and carriage return
  escaped (`push_sparse_cell_reference`, `push_sparse_cell_text`); the
  default `Automatic` stays dense while the used ranges fit `max_cells` and
  is sparse beyond, so XLS, XLSX and XLSB text of a huge but sparse used
  range no longer fails with `limit_exceeded`. The streamed text of the
  other workbook views follows the layout too; ODS `File::text` stays dense
  and Numbers keeps its table text.
- `litchi_xls::ExternalLinkLimits` and `ExternalLinkLimitKind` make the XLS
  external-link bounds (supporting books, sheets of one linked workbook,
  cached cells, external names and their bytes, DDE/OLE values) options with
  the former fixed values as defaults, through
  `litchi_ops::OpenOptions::xls_external_link_limits`,
  `litchi_xls::OpenOptions::external_link_limits`,
  `SourceBackedOptions::external_link_limits` and
  `validation::Limits::with_external_link_limits`; a workbook past one fails
  with `Remedy::RaiseLimit` naming the setter. Cell, visibility and comment
  edits and conversions of the workbook keep the bounds it was opened with,
  and `litchi_convert::Options::xls_external_link_limits` selects them for a
  conversion from bytes; `File::validate` of an XLS workbook applies them
  as well. On the path route they apply when the records are first read. In
  Python `open` and
  `open_bytes` take `xls_max_external_sheets` and `xls_max_cached_cells`; the
  command line takes `--xls-max-external-sheets` and `--xls-max-cached-cells`.
- `litchi_ops::error::LimitOption`, returned by `Error::limit_option`, names
  the option that raises a `Remedy::RaiseLimit` bound. An XLSX save past the
  XML attribute audit now suggests `SaveOptions::xlsx_xml_attribute_limit`
  (`RaiseLimit`), whose largest value is
  `SaveOptions::MAX_XLSX_XML_ATTRIBUTE_LIMIT`; the command line takes
  `--xml-attribute-limit`.
- `litchi_ops::ExternalLinkLimits` and `litchi_ops::ExternalLinkLimitKind`
  (feature `xls`) re-export the `litchi_xls` types that
  `OpenOptions::xls_external_link_limits` and `LimitOption::XlsExternalLink`
  take.
- XLS users can hide axes and set their crossings, ticks, labels, number formats, logarithmic scale, lines and gridlines on existing charts, along with borders, hidden cells and the format of all series at once, and add or remove the legend.

### Changed

- Edits to XLSX and XLSB files check unrelated formulas faster. XLSX also keeps unaffected two-input what-if table results and clears stale results in UTF-16 worksheets.
- XLS edits use less memory when clearing cached formula results, and best-effort batches update existing numeric and Boolean cells faster when you supply unquoted JSON numbers and booleans.
- Large PPTX and XLSX files dump faster. Near the undo history limit, PPTX dumps can keep more tables by setting slide names during creation.
- ODP decks with transitions, comments and linked speaker notes replay faster, and dumps keep more slide content near the undo history limit.
- Best-effort batches share undo history across consecutive PPTX shape edits and DOC paragraph additions and formatting. Each missing shape keeps its own error. Formatting an empty shape reports a change only when its bytes change.
- Adding slides to a PPTX file no longer slows down with the content of the slides already in it, so batches and dumps that build large decks replay faster.
- PPTX batches replay text boxes and append formatted runs to a paragraph faster, using less undo history.
- **CLI behaviour changed.** In XLSX, XLSB, XLS, ODS and Numbers, `--prop value=3` now writes a number. Use `--prop type=string` or a cell already formatted as Text to keep the original digits.
- The release CLI is smaller because document formats share sorting code for short lists of properties and cell types.
- In DOC files, `/body/*` and `body > *` include the final section, as in DOCX, so formatting or replacing text through them is refused. Select the paragraphs with `/body > p` instead.
- The `name` of an XLSX, DOCX or PPTX chart series that refers to a cell is the text the file stores for that cell. It was the reference itself, which `nameRef` still gives.
- The iWork schema generator now groups projections and checks by subject while preserving generated types and public names.
- The CLI is smaller because compound file readers and the Office Open XML, OpenDocument and RTF writers share more compiled code.
- **Breaking:** In the Rust API, `litchi_xlsb::cell_values::Scalar` has the new variants `Error` and `Rich`, `litchi_xls::writer::book::FormatRule` has the new variant `IconSet`, and `litchi_xls::sheet_features::edit::FormatRule` has the new variant `ComparedIconSet`. Add these cases to exhaustive matches.
- `formula` of ODS and FODS cells accepts the syntax of Excel, such as `SUM(A2,Sheet2!A4)`, and stores it in the OpenFormula syntax. Before, no program could calculate such a formula. Formulas of validations and conditional formats read and take `,` between arguments, too, and no longer hang on a reference in brackets with a sheet name.
- DOCX, PPTX, XLSX and XLSB share OPC patches for replaying and undoing package edits.
- Shared XML character checks, name validation, entity decoding and attribute escaping across Office and OpenDocument formats.
- ODT, ODS and ODP streaming writers now share code for tracking output bytes, reporting failures and writing plain text.
- DOC dumps with many formatted paragraphs and runs replay faster in atomic batches.
- Moved `litchi_iwa_protos::{package_metadata_codec, package_metadata_media_codec, archive_codec}` to `litchi_iwa_codecs::{package::metadata, package::media, archive}`, respectively.
- Moved `litchi_iwa_protos::{numbers_table_cell_storage_codec, numbers_table_cell_dependency_codec, numbers_table_cell_control_codec, numbers_table_cell_pop_up_menu_codec, numbers_table_cell_number_format_codec, numbers_table_cell_percentage_format_codec, numbers_table_cell_currency_format_codec, numbers_table_cell_fraction_format_codec, numbers_table_cell_scientific_format_codec, numbers_table_cell_text_format_codec, numbers_table_cell_date_time_format_codec, numbers_table_cell_duration_format_codec}` to `litchi_iwa_codecs::table::cells::{storage, dependency, control, pop_up_menu, number_format, percentage_format, currency_format, fraction_format, scientific_format, text_format, date_time_format, duration_format}`. The `table_cell_control_codec` alias uses `table::cells::control`. Moved `litchi_iwa_protos::{table_dimension_codec, numbers_formula_codec, numbers_table_cell_custom_format_codec}` to `litchi_iwa_codecs::{table::dimension, table::formula, numbers::custom_format}`.
- The iWork formats share ZIP and archive checks, image rewrite memory estimates, table comment handling and protobuf field decoding.
- Moved `litchi_iwa_protos::{table_appearance_codec, group_node_category_codec, numbers_table_header_settings_codec, table_info_codec, table_merge_formula_codec, table_model_discovery_codec, numbers_table_physical_sort_codec, numbers_table_sort_order_codec, numbers_table_title_codec}` to `litchi_iwa_codecs::table::{appearance, group_node_category, header_settings, info, merge_formula, model_discovery, physical_sort, sort_order, title}`. For `table_header_settings_codec` and `table_sort_order_codec`, use `litchi_iwa_codecs::table::{header_settings, sort_order}`. Replace both `table_physical_sort_codec` and `keynote_table_physical_sort_codec` with `litchi_iwa_codecs::table::physical_sort`. Moved `litchi_iwa_protos::{numbers_names_codec, numbers_sheet_order_codec}` to `litchi_iwa_codecs::numbers::{names, sheet_order}` and `litchi_iwa_protos::text_storage_codec` to `litchi_iwa_codecs::text::storage`.
- Moved `litchi_iwa_protos::{pages_body_codec, pages_document_settings_codec, pages_drawable_order_codec, pages_footnote_codec, pages_footnote_graph_codec, pages_footnote_marker_codec, pages_header_footer_codec, pages_media_codec, pages_page_layout_codec, pages_section_codec, pages_section_background_codec}` to `litchi_iwa_codecs::pages::{body, document_settings, drawable_order, footnote, footnote_graph, footnote_marker, header_footer, media, page_layout, section, section_background}`, `litchi_iwa_protos::pages_movie_caption_codec` to `litchi_iwa_codecs::drawable::movie_caption`, and `litchi_iwa_protos::pages_hidden_state_codec` to `litchi_iwa_codecs::table::hidden_state`.
- Moved `litchi_iwa_protos::{keynote_build_creation_codec, keynote_document_codec, keynote_media_codec, keynote_media_creation_codec, keynote_media_lifecycle_codec, keynote_media_properties_codec, keynote_movie_caption_codec, keynote_movie_geometry_codec, keynote_placeholder_text_codec, keynote_shape_creation_codec, keynote_show_codec, keynote_slide_background_codec, keynote_slide_drawables_codec, keynote_slide_number_codec, keynote_slide_transition_codec, keynote_soundtrack_settings_codec, keynote_speaker_notes_codec, keynote_theme_codec}` to `litchi_iwa_codecs::keynote::{build_creation, document, media, media_creation, media_lifecycle, media_properties, movie_caption, movie_geometry, placeholder_text, shape_creation, show, slide_background, slide_drawables, slide_number, slide_transition, soundtrack_settings, speaker_notes, theme}`.
- Moved `litchi_iwa_protos::{chart_arrangement_codec, chart_data_codec, chart_grid_creation_codec, chart_metadata_codec}` to `litchi_iwa_codecs::chart::{arrangement, data, grid_creation, metadata}` and `litchi_iwa_protos::{keynote_chart_axis_title_codec, keynote_chart_axis_value_settings_codec, keynote_chart_caption_codec, keynote_chart_caption_graph_codec, keynote_chart_legend_codec, keynote_chart_title_codec}` to `litchi_iwa_codecs::chart::{axis_title, axis_value_settings, caption, caption_graph, legend, title}`. The shared `litchi_iwa_protos::chart_caption_codec` path also moves to `litchi_iwa_codecs::chart::caption`.
- Moved `litchi_iwa_protos::{annotation_author_codec, comment_storage_codec}` to `litchi_iwa_codecs::text::{annotation_author, comment_storage}`, `litchi_iwa_protos::{drawable_parent_codec, drawable_container_codec, image_adjustments_codec, movie_playback_codec, shape_properties_codec, shape_style_codec}` to `litchi_iwa_codecs::drawable::{parent, container, image_adjustments, movie_playback, shape_properties, shape_style}`, `litchi_iwa_protos::chart_style_codec` to `litchi_iwa_codecs::chart::style` and `litchi_iwa_protos::{theme_codec, theme_presets_codec}` to `litchi_iwa_codecs::theme::{archive, presets}`.
- Moved `litchi_iwa_protos::hyperlink_codec` to `litchi_iwa_codecs::text::hyperlink` and `litchi_iwa_protos::number_attachment_codec` to `litchi_iwa_codecs::text::number_attachment`.
- Reading and searching large PPTX tables takes time in proportion to the number of cells, and so do batches that set the text, fill, paragraphs or runs of many cells.
- PPTX batches apply shape fills, additions, removals and paragraph formatting faster. Gradient and shadow edits preserve PowerPoint’s scaling, rotation and alignment settings, and paint warnings identify the source slide.
- **Breaking:** Rust date APIs use `jiff` types in place of `chrono` types. In `litchi-core`, `Timestamp::Utc`, `utc()` and `From` use `jiff::Timestamp`; `Timestamp::Unzoned`, `unzoned()` and `From` use `jiff::civil::DateTime`; `naive()` returns `Option<jiff::civil::DateTime>`; and the new `Timestamp::Extended` holds leap seconds, local years outside −9999 to 9999 and UTC instants outside `jiff::Timestamp` (from 9999-12-30T22:00:01Z on, for example), for which `utc()` and `unzoned()` return `None` and `clock()` returns every field; `naive()` returns `None` only for leap seconds and years outside −9999 to 9999. In `litchi-odf-common`, `datatype::Date` uses `jiff::civil::Date` (years −9999 to 9999 only), `datatype::DateTime` uses `litchi_core::metadata::OffsetDateTime`, `datatype::Duration` uses `jiff::SignedDuration`, and `DurationValue::to_chrono()` is now `to_signed_duration()`. In `litchi-odt`, `DateValue::Date` and `DateValue::DateTime` follow those types and the new `DateValue::ExtendedDate` holds wider years. In `litchi-ole-common`, the `Metadata` times and `FileTime::{date_time, from_date_time}` use `jiff::Timestamp`, and `Metadata::edit_time` and `FileTime::{duration, from_duration}` use `jiff::SignedDuration`. In `litchi-ooxml-common`, `custom::Value::Time` and the conversions into `Value`, `W3c` and `DateTime` use `jiff::Timestamp`, and the new `Value::ExtendedTime` holds leap seconds and later instants.
- Debug builds of this repository are faster and smaller: they keep only file names and lines for backtraces, and generated iWork sources are reused. A `release-fast` profile and an opt-in sccache setup are described in `docs/development.md`; the `profiling` profile now keeps line tables only.
- Spreadsheet `ENCODEURL`, DOCX, OPC and ODT integer parsing, and Markdown superscript and subscript conversion now build with fewer dependencies.
- Narrow builds pull in fewer dependencies, and packaged iWork schemas build without a local `protoc` installation.
- **Breaking:** `litchi_convert::Options::image_limits` now needs the `images` feature (included in `word`, `sheet` and `slide`), and `equation_limits` needs `equations` (included in `word` and `slide`; add it to sheet-only builds). `litchi-imgconv` codecs can be selected one by one, and `extra-formats` no longer enables parallel processing; add `rayon` for it.
- **Breaking:** With only OpenDocument format features enabled, `litchi` and `litchi-ops` now refuse encrypted reads and writes, signing and verification at runtime. Enable `odf-encryption` for encrypted packages and `odf-sign` for signatures (or use `encryption` and `sign`). OpenDocument crates still enable both by default. DOC-only builds no longer pull in OOXML encryption.
- **Breaking:** raw iWork messages in `litchi-iwa-protos` now implement `buffa::Message` instead of `prost::Message`. Import `litchi_iwa_protos::Message` and use `decode_from_slice` to read a byte slice.
- `litchi markdown` now renders embedded DOC and DOCX equations as LaTeX and skips their preview images by default when conversion succeeds. Use `--keep-equation-previews` to include both.
- The release CLI is smaller because property setters share value checks and spelling suggestions across formats.
- Batch edits use less memory for undo, and ODT documents replay compatible paragraph and run additions faster.
- Metafile text rendering on Linux finds fonts the way fontconfig does: directory includes load only `.conf` files whose names start with a digit, and relative includes resolve against `FONTCONFIG_PATH`. This follows fontconfig-parser 0.5.9, which also drops a duplicate roxmltree from the dependency tree.
- **Breaking:** Numbers cell comments and replies expose registered author identities and RGB colors alongside creation timestamps. Author equality now includes color and ignores document-local author keys.
- **Breaking:** `litchi_imgconv::convert` and `litchi::images::convert` now enable only BMP, GIF, JPEG, PNG, TIFF and WebP for bitmap conversions by default. AVIF output and decoding of ICO, PNM, QOI, HDR, OpenEXR and the other dropped formats are no longer available unless you enable the `extra-formats` feature, for example `litchi-imgconv = { version = "0.1", features = ["extra-formats"] }` next to `litchi`.
- The release `litchi` CLI strips symbols. `cargo build-cli-small` builds for the host by default and drops unwind tables on x86-64 and AArch64 Linux with glibc or musl and a compatible linker. The `profiling` profile keeps symbols and debug information for the CLI and Python extension.
- The release `litchi` command-line binary is about 6 MB smaller and starts with fewer page faults: release builds use one codegen unit, and query compilation and ZIP/OPC package writing are compiled once rather than once per format or writer type.
- **Breaking:** `litchi_rtf::Picture` gains `metafile_mode` and is now `#[non_exhaustive]`. Replace struct literals with `Picture::new` and assign the fields you need. `computed_width` and `computed_height` return the drawn size in twips after cropping and scaling. For missing goals, these methods previously treated raw `\picw` and `\pich` values as twips. They now use the physical image size or return `None` if it is unknown.
- **Breaking:** `litchi_xlsb::PageSetup` (also `litchi::xlsb::PageSetup`)
  gains eight fields and is `#[non_exhaustive]`, so struct literals no longer
  compile. Start from `PageSetup::default()` or a setup read through
  `Features::page_setup` and assign the fields to set.
- A DOCX footnote or endnote color change is also refused when the run inherits a Word 2010 text fill or outline from its character style, its paragraph's style, a default style or the document defaults.
- Keynote `Effect::unknown` refuses the transition identifiers that now decode to named effects, returning `NonCanonicalEffect`. Use `Effect::from_identifier` for arbitrary identifiers.
- PPTX to PPT conversion computes each picture’s OfficeArt identifier once, including for equation previews.
- XLSB plain-text export scans stored cells in row order and preserves tabs for empty columns.
- DOCX Markdown export and list queries run faster on documents with many numbering definitions.
- ODS workbooks open faster from bytes by reusing validated XML tokens within a fixed memory budget.
- DOCX Markdown export uses less memory for tables and embedded images. Reading formatting properties is faster on documents with many namespace declarations.
- Opening XLS workbooks with many numbers, blank cells or shared string references uses less CPU.
- Iterating over large XLSX worksheets opened from bytes uses less memory for simple values, shared strings and cached numeric formulas. Worksheets ending in an error or string result skip redundant parsing.
  XLSX Markdown export reuses cell positions for style lookups.
- Repeated DOCX paragraph and table edits and XLSX cell and font changes reuse unchanged content while preserving per-command batch results, error positions and snapshot limits.
- iWork table text uses saved formula results when present and formats dates and durations in readable units. Pages and Keynote keep table text in document and slide order.
- Numbers can refresh literal text, numeric and Boolean results of `IF` after a condition changes. Edits that cannot keep a dependent result accurate are refused.
- ODS and FODS readers check document structure before loading cells and use less memory per cell. ODP and FODP readers avoid XML copies, and ODP text and Markdown extraction release completed slides.
  ODT and FODT filters and format iterators reuse each node's style and decode formatting groups only as needed. Reading the style name skips both groups. JSON serialization reuses preview text. Conversion borrows the original bytes of in-memory OpenDocument text, spreadsheet and presentation snapshots.
- DOCX Markdown export reuses namespace bindings for hyperlinks and releases images as it writes. Word conversion uses a compact XML index for DOCX input and output verification.
- Binary Word shares repeated formatting groups and scans text for native breaks in blocks.
- PowerPoint shape queries reuse click actions and master records, caching styles for up to 256 shape IDs at a time.
- RTF document views build paragraph runs on demand. XLS and XLSB Markdown export reuses formatted numbers and stores compact offsets into the worksheet text.
- Spreadsheet conversions use less memory by sharing strings, grouping formatted XLS blanks and releasing formula trees earlier. The XLSB builder accepts ordered cell streams and validates output without retaining a second grid.
- XLS readers keep numbers and shared-string indices in compact blocks and share repeated blank formats. Text, Markdown and conversion can walk cells without retaining expanded blocks.
- Byte comparisons, hexadecimal conversion and XOR now live in `litchi-simd`. The public `litchi_core::simd` paths and the `hex_fmt!` and `hex_fmt_lower!` macros remain available through re-exports.
- OpenDocument readers reuse verified namespace bindings and repeated attribute lists. Office XML readers borrow event data and skip unnecessary namespace scans. Spreadsheet writers avoid temporary strings when formatting cell references.
- XML escaping uses vector scans on supported x86-64, AArch64 and WebAssembly targets. XML validation skips a second attribute scan when it can prove the names are distinct, the count fits the limits and no `xml:space` value needs decoding.
- DOC readers decode single text pieces directly, build compact character-position indexes on demand and share repeated paragraph formatting.
- DOC Markdown compacts stray control characters in place across embedded images. DOC-to-DOCX conversion reuses source paragraphs already decoded for tables and copies ordinary text runs directly when they contain no anchors or control characters.
- Spreadsheet formula evaluation and YAML export build with fewer dependencies. Keynote edits and compressed RTF now use the same CRC32 library as ZIP archives.
- XML readers check for duplicate attributes in one pass and keep short name lists inline. OLE and OPC retain distinct `CheckedAttributes` types and `BytesStartExt` traits. Reading OOXML application properties skips the layout used for edits.
- ODF signature verification avoids copying package entries that need no transformation. Signing APIs and XML template macros remain available with default features disabled.
- Source-backed PPTX edits reuse validated slide data for text-box additions and plain text replacements. Slide text and Markdown extraction share markup processing.
- Batches of PPTX cell and run formatting reuse the slide data they already read when checking for unchanged values. Run formatting in long paragraphs reuses the text body parsed for planning, batches release planning data before staging, and slide scans size their shape table once. Namespace lookups no longer walk the whole part when the only other declarations are on extension elements that close earlier. Run position checks in long paragraphs take linear time. Shape-wide formatting compares against the text body parsed for planning, and formatting a whole paragraph or shape parses each run's property block once. Run edits resolve each element's namespace scope once, cell fill comparisons no longer read cell text, slide scans reserve shape records for dense shape trees by the start tags spelled like the shapes read, or by the density seen so far, keep only a small margin over the shapes read, and trim spare capacity before a scene would exceed the cache ceiling, and limit errors are built only when a limit is exceeded.
- DOCX text, paragraph queries and Markdown export reuse XML and namespace data. XLSB worksheets store ordinary cells more compactly. OOXML readers resolve ordinary relative paths with a single allocation.
- **Breaking** In `litchi_numbers_wire::formula_dependencies`, struct literals
  for `ExecutionRequirements` now require `max_depth`. Exhaustive matches on
  `LimitKind` must handle `Depth`.
- iWork reads reuse stored package data. Pages stops scanning for section
  boundaries at the last section start. Pages and Keynote stream text into
  Markdown, and Numbers formats numeric cells directly into the text buffer.
- Rasterizing an SVG that contains only shapes now skips system font loading.
- XLSX opens and reads small workbooks faster and applies sparse cell edits across rows with Excel view and layout metadata. XLSB cell edits copy less data.
- XLSX sparse edits preserve validated cell styles. Text stays inline when appending a shared string could resolve a dangling reference. Effective shared-string edits correct stale counts using resolved cell values.
- In-memory XLSX patches support replay and out-of-order undo of independent edits on different sheets, including edits that add new shared strings. Restoring a worksheet keeps unresolved cells empty. Replay and undo return `PatchConflict` if a required input string differs or an append would resolve a dangling reference.
- Repeated DOCX text extraction uses bounded ZIP reads for larger in-memory documents.
- ODT Markdown checks hyperlink, footnote and image placement together. XLSX-to-XLS conversion uses less peak memory.
- Improved DOC Markdown extraction, PPT slide text extraction, RTF control-word parsing, XLS formula reads with repeated numeric operands and ODF manifest and worksheet parsing.
- XLS reads keep long blank runs packed, reuse shared-formula literals and can read chart inventories from the workbook stream. Dense text export retains a tab for each column boundary, including gaps. Validation edits preserve untouched operands byte for byte and compile supplied formulas at the edited range. Visual thresholds require absolute references.
- Excel conversion distinguishes workbook, sheet-local and built-in names. XLS export resolves workbook aliases from the first sheet, supports forward references to local names and preserves supported external range definitions, scopes and caches. XLSX export can use ordinary hidden names for filter ranges and aliases for shadowed workbook names. XLS charts can refer to workbook names directly. Name volatility is read-only.
- XLSX name edits protect references in worksheet and macro-sheet cells and rules, aliases, print definitions, charts, table formulas, pivot sources and connection parameters. Changes to name identities are refused when query tables, slicer or timeline caches, or binary data models prevent verification.
- XLS to ODS conversion keeps sheet qualifiers on local names. Strict ODS conversion refuses workbook expressions that would bind differently under first-sheet shadowing and references to unsupported Excel built-in names. Permissive conversion reports the affected definitions or cells and keeps available cached results.
- XLSB export preserves built-in print areas, indexed XLS references to shadowed workbook names and name comments up to 255 UTF-16 code units. XLSB cell transfers check nested name dependencies. Excel conversions order supported conditional rules by worksheet priority. XLSB export reuses compiled inline choices and encoded validation rules. Conversion reports unsupported procedure references, unavailable external operands, unsupported sheet-local operands on XLSB routes and BIFF name encoding failures at affected definitions, cells or rules. For these formula losses, cells keep available cached results and missing caches produce dropped-formula findings.
- Disjoint XLS rules split where relative references wrap differently. Formula XML preserves carriage returns. Conversion reports unsupported list items containing literal commas and XLSB validations when readers can disagree on the origin of a relative reference.
- Strict ODT export to DOC and DOCX checks the master page selected by the first paragraph, falling back to `Standard`. It reports missing page dimensions, margins, writing direction, paragraph alignment, pair kerning, font family, size or language. It refuses trailing whitespace that could shift centred or right-aligned lines. Strict RTF export reports East Asian text without an explicit type size.
- Strict ODT export accepts a page margin shorthand alone or all four individual margins. Combining the two forms produces `ImplicitPageMargins`. Strict ODT and RTF export requires a visible Latin, Greek or Cyrillic letter in each paragraph, including table cells. Other paragraphs can depend on the reader's script defaults and produce `ImplicitLanguage`.
- Strict ODT and RTF export checks the original spelling of measurements, text styles and numeric controls before writing DOC or DOCX. It refuses ambiguous ODT lengths such as `+1in`, invalid colours, duplicate style property groups and overlong RTF parameters. Permissive conversion retains its existing interpretation.
- Strict DOC and DOCX export now reports `DuplicateStyleName` for repeated ODT styles in the same family and part, `UnterminatedColorEntry` for an RTF colour missing its final semicolon, and `InsufficientTextArea` when the page leaves less than one inch of text width or height after margins and gutter.
- Opening a complete RTF document beyond the 32-group nesting limit now returns `litchi_rtf::Error::LimitExceeded` with the observed and permitted depths. Update error handlers that previously matched `MalformedDocument` for this limit. The fragment lexer retains its malformed-source diagnostic.
- The RTF reader scans long runs of picture data faster and uses less temporary memory for tables with one paragraph per cell.
- The public DOC header and footer mask constant `litchi_doc::sprm_operations::SPRM_S_GPRF_IHDT` changed from `0x300E` to `0x3014` to avoid changing the page number format. Update stored opcode values if you use the numeric constant directly.
- PPT opens and text reads reuse parsed records. Presentations can borrow a contiguous document stream from sealed input when the retained buffer capacity is at most twice the document size. Retained in-memory PPT files share one deferred picture load across concurrent image queries. Native callers can opt in with `litchi_ppt::OpenOptions::defer_pictures`.
- Separate source-backed DOCX paragraph appends share unchanged XML and paragraph indexes. Atomic edits group consecutive appends, removals and moves. Native DOC edits reuse paragraph positions across text changes and appends.
- Format detection and opening skip the flat OpenDocument XML probe on inputs with ZIP, compound-file or RTF signatures.

- The `u32` values of the public `litchi_ppt::writer::spec::SlideLayoutType` enum now match [MS-PPT].
  `Blank` changed from `0x0D` to `0x10`, `VerticalTitleBody` from `0x10` to `0x11`,
  `VerticalTwoRows` from `0x11` to `0x12`, and `TwoColumnsRow` from `0x0C` to `0x0D`.
- DOC page and column breaks at a paragraph edge preserve its heading or list marker. Binary PowerPoint paragraph marks become spaces in slide titles and blank lines in body text. RTF bare CR and CRLF each render one line break. Packaged, source-backed and flat ODP presentations expose `slide_texts_with_line_breaks`, and Markdown shares the opened presentation’s tolerance report.
- **Breaking** Add `line_break_style: LineBreakStyle::Soft` or `..Default::default()` to exhaustive Rust `MarkdownOptions` literals. DOC text and Markdown now preserve manual line, page and column breaks. DOC table-cell node text retains line feeds (LF), and `litchi_doc::Cell::text` maps a stored `0x0C` to LF.
- DOC comment anchors resolve to the containing or preceding body paragraph. DOC-to-DOCX conversion keeps comment marks in the main story and reports relocated references.
- DOC, DOCX, RTF and ODT Markdown exports omit review comments and retain the selected text.
- DOC reads end a section-marked paragraph before a table on its own and recover table marks from malformed PAPX runs. Some files therefore get different `/body/p[N]` addresses, paragraph counts and table boundaries.
- PPT to PPTX conversion preserves source application and user-defined properties, print masters, literal and marked footer text, embedded OLE documents and previews, supported Microsoft Graph charts and freeform paths. PPTX slide notes can be read when the notes master contains a picture.
- `litchi_ppt::Presentation::live_document_ref` and `litchi_ppt::text_metachar::metachars_from_records` expose live presentation records and text field positions. `litchi_ppt::chart::graph_plot` and `litchi_ograph::chart::Ref::graph_plot` return `litchi_ograph::chart::Plot`. `litchi_odraw::image::File::owned_file_data_within` decodes an image within a byte limit, and `litchi_pptx::authoring::assemble` builds an OPC package. **Breaking for PPTX authoring struct literals and exhaustive matches.** Use struct defaults for new optional settings, set `Layout::hide_master_shapes`, construct shapes with `Shape::new`, and handle `ShapeKind::Chart` and `FieldKind::DateTimeFormat`.
- Legacy Word reads, Markdown exports and conversions reuse validated table bounds and repeated formatting. Text extraction reads character positions and piece descriptors in place. Opening a document skips absent comment and bookmark tables and still checks for incomplete bookmark sets. DOCX-to-DOC conversion applies equations and page setup in a single document edit.

- `litchi_convert::Error::UnknownSource` now says “the source is not a recognized document of a format this build converts”.
- DOCX, XLSX and PPTX readers spend less time and retain less buffer capacity
  when applying markup compatibility to large XML parts.
- XLS opens, text extraction and XLS writes (XLSX to XLS, BIFF2-5 opens) take much less time and memory on large sheets: the writer lays out rows and cells in one pass, worksheet cells are stored in arrival order, and formulas render into one buffer. Written bytes and extracted text are unchanged.
- **Breaking for callers handling missing DOC list labels.** Markdown repairs list bindings, preserves numbered nested cells, and displays reserved levels 9–11 as body text. Detached DOC `Paragraph::to_markdown` and `Table::to_markdown` return `unsupported_element` when numbering requires document context. Check `litchi_doc::Paragraph::needs_list_label_context()` or export the document.
- `File::tolerance_report()` exposes `Defect::ListLabel` and `ListTableDefect::PlaceholderPosition`. A repair without a paragraph position returns `ListLabelError::MissingParagraphPosition`. A one-byte `PlfLfo` discards the list tables. A two- or three-byte `PlfLfo` keeps the definitions with empty overrides and records `AuxiliaryTableDefect::ListOverrides`.
- DOC-to-DOCX conversion cancels numbering for list levels 9–12, including numbering inherited from paragraph styles. Reserved levels 9–11 produce a degraded numbering finding for `sprmPIlvl`.

- An XLS workbook opened from a path whose external links exceed a default
  bound of `ExternalLinkLimits` (such as more than 256 sheets of one linked
  workbook) no longer opens: the open fails with `limit_exceeded` naming
  the bound, as an open of its bytes does, instead of a later edit,
  conversion or read failing. To open such a trusted file, raise the bound with
  `OpenOptions::xls_external_link_limits`, the CLI's
  `--xls-max-external-sheets`/`--xls-max-cached-cells`, or Python's
  `open(path, xls_max_external_sheets=..., xls_max_cached_cells=...)`.
- DOC Markdown renders covered merged cells empty and flattens nested-table
  paragraphs into the enclosing cell in document order.
- The WinWord 2 numbered-run flag (`fNumRun`) now reports
  `Word2Defect::UnresolvedSequenceNumbering` (formerly
  `Word2Defect::CharacterFlag`). `litchi-convert` maps this defect to
  `word6::Defect::Omitted(word6::Omission::AutoNumbering)` and reports
  dropped numbering.
- **Breaking** — In pivot struct literals, set `PivotLayoutLine::displayed_item_count` to the displayed index count. Supply `PivotTable::data_layout`, `source_workbook`, `source_name` and `Field::auto_sort_data_field` where applicable, or use `None`. Update exhaustive `PivotValueFunction` matches for numeric count, product, standard deviations and variances. Use `PivotCacheSource::new` and `TableLayout::new` for these non-exhaustive structs. In XLSX cache `Field` literals, set `inline_value_types` or use `..Default::default()`.
- Crate versions are 0.1.0.
- Newly authored documents name litchi as their producer: new
  documents, builders, streaming writers and conversions write `litchi`
  as the OOXML `Application` (without `AppVersion`) and the OLE
  `SummaryInformation` application name, and `litchi/<version>` as the
  ODF `meta:generator` and the RTF `\generator`, from the new
  `litchi_core::producer` constants (the legacy writers use the new
  `SummaryProperties::to_authored_streams`). Fresh unencrypted DOC, XLS
  and PPT files now always carry property streams, fresh ODF packages
  always carry `meta.xml`, and converted PPTX decks carry
  `docProps/app.xml`. Opened documents keep the producer fields they
  already have. Because authored XLSX no longer claims to come from
  Microsoft Excel, LibreOffice imports its row heights exactly instead of
  rounding them down to 0.75pt.
- The `mathema` dependency moves to its current `main`; equation LaTeX
  output braces single-atom scripts (`\int_{0}^{1}`, `k^{2}`) and drops
  redundant groups around single-atom bases (`\mathrm{e}^{i\pi}`).
- **Breaking:** `litchi_doc::parts::pap::ParagraphProperties` gains
  `legacy_numbering` and `litchi_doc::section::Section` gains
  `outline_numbering`; struct literals add them (`..Default::default()`,
  `outline_numbering: None`).
- DOC Markdown writes list labels instead of refusing ordered lists: an arabic
  `N.`/`N)` label becomes an ordered-list marker with Word's number, nested only
  under Markdown list items; any other label (roman, letters, `1.2.3`, text) is
  escaped literal text before the paragraph. Legacy `sprmPAnld` on Word 97+
  paragraphs and `iLfo` `0xF801` are no list.
- **Breaking:** `litchi_xls::PivotAxis` (also `litchi::xls::PivotAxis`) has
  three more variants and is `#[non_exhaustive]`, so an exhaustive `match`
  no longer compiles. Match on `axis.placement()` and `axis.is_data()`, or
  add a wildcard arm.
- `litchi::open` opens a PowerPoint 4.0 presentation read-only instead of
  refusing it as `unsupported_format`; a `PP40` stream that does not frame is
  `corrupt_file`. `litchi_ppt::Package` still refuses it as
  `Error::UnsupportedVersion`.
- DOC: paragraph properties and table membership follow the paragraph
  mark (see Fixed), so in fast-saved documents tables can regroup: rows move
  into or out of a table and adjacent tables can merge or split. The
  `/body/tbl[n]` and `/body/p[n]` paths of the unified API shift in those
  files, which include some Word 97, Word 6.0/95 and Word for Windows 2.0
  files. Paragraph counts and text do not change.
- DOC: the Markdown export and the text, annotated, outline and stats views
  show a symbol (`sprmCSymbol`) as its symbol character, a private-use
  character of its symbol font, instead of its stored placeholder, and show
  nothing for the current page number special character. The Markdown export
  carries no control character other than tab and line feed: line, page and
  column breaks become a space, and field marks, note references and object
  anchors are dropped. `litchi_doc::Run::text`, `Paragraph::text` and
  `Document::text` still return the stored text.
- **Breaking:** `litchi_ole_common::property_set::SummaryProperties::to_streams`
  returns `litchi_ole_common::Error`. A property set that would not read
  back as written, or a stream read with content-changing repairs, is now
  refused as `Error::Refused` with `RefusalKind::UnsupportedContent`
  (`unsupported_capability` through the unified API) instead of a
  malformed-file error.
- **Breaking:** `litchi_doc::writer::WriteError` and `litchi_ppt::WriteError`
  have a new `Properties` variant: the fresh DOC and PPT writers report the
  property-set refusal of `SummaryProperties::to_streams` as
  `WriteError::Properties(litchi_ole_common::Error)` instead of
  `WriteError::InvalidData`, so the unified API classifies it as
  `unsupported_capability` instead of `corrupt_file` (DOC) or
  `invalid_argument` (PPT).
- A `limit_exceeded` suggestion names the open option that raises the
  bound (`OpenOptions::max_input_bytes`, `ooxml_limits`,
  `ooxml_encryption_limits`, `rtf_options`, `odf_options`,
  `pages_options`, `ppt_source_limits`, `DocOptions::source_limits`), or
  `batch::SourceLimits` and `calc::Options` for their bounds; a bound no
  open option raises, such as the OLE property-set bounds or an OOXML
  encryption bound already at its ceiling (the password-length bound by
  default), no longer suggests raising one.
- An XLS PivotCache field that stores cache items without `fAllAtoms`
  ([MS-XLS] 2.4.283 requires `catm` to be zero then) is unreadable again
  (the PivotCache is left out and reported); a field with `fAllAtoms` and
  no items, as Excel writes calculated fields, and a grouping field that
  stores only group items still read.
- XLS workbooks that Excel and LibreOffice open despite deviations now read
  with typed tolerance-report entries instead of being refused: repeated
  comment GUIDs and object ids, a 256th `COLINFO`, a late `DXF`, a stray
  defined-name shortcut key or an empty or NUL-holding name, unknown or
  misplaced formula attributes, a Guts outline level of 1, an inconsistent
  sheet selection, unreadable PivotTables and PivotCaches (left out),
  misplaced or splitless view records, a table without its style, unpaired
  surrogates in a number format, bytes after a font name, a count-only empty
  header or footer, a `BookExt` that does not frame, an empty note author, a
  long worksheet `Protect`, a hyperlink without a target (left out), a row
  height with the Excel 95 default-height bit, a data validation formula the
  rule does not use (left out), an external sheet name over 31 characters
  and an unscoped link given the scope -1/-1. Excel 5.0/95 workbooks move an
  active tab naming a hidden sheet to the first visible one.
- Worksheet text (`File::text` and `WorkbookView::write_text_to`) charges the
  dense grid of each used range before reading or allocating it, for XLS,
  XLSX and XLSB alike, and refuses a range past the `TextOutputOptions` cell
  limit with `limit_exceeded` naming the sheet and range; ODS text over its
  projection ceiling is `limit_exceeded` instead of `corrupt_file`. Text
  within the limits is unchanged.
- XLSX authoring and the converter audit generated XML at the auditor's
  ceilings, and `litchi::ConversionLimits::max_xml_attributes` defaults to
  1,000,000, so a converted sheet the reader accepts is written.
- XLS → XLSX/XLSB conversion keeps the first of two overlapping merged ranges
  and reports the later one as a dropped `Merges` finding, as Excel and
  LibreOffice merge them.
- **Breaking:** `litchi_doc::Package::metadata` returns a `Result`: it fails,
  naming the stream, when a summary-information stream cannot be read.
- `litchi_xls::sheet_features::Note::author` is an `Option<String>`: `None`
  for an Excel 4.0 or Excel 5.0/95 note, whose records have no author. Such a
  note reads without an author and converts to XLSX with an empty author.
- The XLS workbook writer leaves out `OBJPROTECT` for a protected sheet whose
  objects are not protected, so the written workbook reopens.
- The XLS workbook writer's `SELECTION` names the selected range that holds
  the active cell instead of always the first one.
- `litchi_doc::Error::UnsupportedVersion`, now raised only for Word 1.x/2.x
  and pre-release FIBs, says which releases are read instead of "predate the
  Word 97 binary format".
- `OleWriter` directory metadata set for one entry (or one root field) now
  replaces the value adopted from a source for that entry only; every other
  entry keeps its adopted class ID, state bits and timestamps.
- PPT shape-text refusals for metacharacter fields, bookmarks and
  interaction ranges are now `Refusal::TextRangeDependency { record }`,
  naming the record, instead of `Refusal::DependencyClosure`, and a
  `StyleTextPropAtom` whose runs cannot be framed is that refusal instead of
  a package `Corrupted` error; callers matching the old errors must match
  the new variant.
- PowerPoint 95 and PowerPoint 4.0 presentations are reported as
  `litchi_ppt::Error::UnsupportedVersion` (`unsupported_format`) instead of a
  corrupt file. PPT edits that publish through the shared record editor
  (shape text, slide order, equations, embedded objects and the other
  presentation editors) accept files with nested storages, republished with
  their directory metadata; font and picture-bullet edits still refuse them.
  Every presentation editor refuses a dual-format file with a
  `PP97_DUALSTORAGE` copy (`litchi_ppt::Error::DualFormat`,
  `slide_order::Refusal::DualFormatSource`), document-property edits
  included.
- `litchi_doc::Document::saved_selection` and `table_character_cache` return
  `Ok(None)` for an invalid record instead of an error, and the open records an
  `AuxiliaryTableDefect`. DOC body edits no longer refuse with
  `Refusal::PositionDependency { fib_index: 30 }`.
- DOC tracked insertions, accepted deletions and rejected insertions are
  refused as unsupported content when the document has a CP-indexed table the
  editor cannot shift, instead of leaving that table's positions stale.
- DOC style names that repeat another name or are empty are repaired under
  the default leniency, not only under `Leniency::TolerateStylesheetDefects`,
  because Word and LibreOffice open such files. Names are kept verbatim,
  styles are resolved by index, a name lookup prefers a style identifier and
  then the first style by index with that name, and each repair is recorded
  in the tolerance report.
- `.xls` Font, XF and XFCRC formatting repairs (`FormattingDefect` classes
  other than `FormatStringOverrun`) now apply under `Leniency::Strict` too and
  are still recorded. Their substitutes follow LibreOffice: an out-of-range
  font family reads from its low nibble and an undefined underline style as
  no underline.
- XLSB export computes each row's column spans from the cells in that row,
  speeding up large worksheet publication.
- **Breaking:** the workspace is split into one crate per format; the
  `litchi` crate re-exports them as feature-gated modules.
- **Breaking:** no formats are enabled by default; Markdown conversion needs
  the `markdown` feature.
- **Breaking:** Rust 1.95 is the minimum supported version.
- **Breaking:** format crates expose immutable packages edited through
  `edit()` and `commit()`.
- **Breaking:** readers take explicit, checked limits.
- **Breaking:** `litchi-py` requires Python 3.10 or later (`abi3-py310`).
- **Breaking:** `litchi-py` takes enum members for closed vocabularies
  (`FileFormat`, `ViewMode`, `BatchMode`, `ElementKind`, ...; text through
  each enum's `parse`), reports `LitchiError.code` as an `ErrorCode`, returns
  result classes instead of dicts for small records, and takes props as
  dicts only.
- **Breaking:** unified editing uses typed element kinds and scoped property
  keys; dynamic wire names must pass through `NewNode::wire`, `Key::wire` or
  `Props::from_wire`.
- **Breaking:** OOXML and OLE authoring models use checked color, gradient,
  section, font, and format values; callers must use their typed constructors
  and enums instead of raw wire strings or color integers.
- **Breaking:** OpenDocument authoring models use typed `Length`, `RGBColor`,
  and closed-vocabulary values. ODP transition values retain bounded unknown
  producer spellings, while gradient and opacity angles and hatch rotations
  retain their original lexical forms for source-preserving edits.
- Image conversion prefers SVG output and reports diagnostics.
- Source-backed XLS text reads share scalar cell decoding with cell
  projections, avoiding duplicate cell and formula model construction.
- XLSB authoring rejects column spans that refer to an unregistered cell style
  before writing the package.
- Equation conversion moved to `litchi-equation`.
- Formula web functions no longer make network requests themselves.
- `fonts` no longer implies subsetting and system font discovery.
- `soapberry-zip` reads within explicit archive limits and parallelizes only
  through an explicit session.
- `minified_xml!` moved to the new `xml-minifier-macros` crate.
- Dependency updates, including PyO3 0.30, zip 9 and buffa 0.9.2;
  `reqwest` and `rowan` removed; allsorts, flate2 and zlib-rs vendored.
- Release engineering: docs.rs metadata on every published crate, an
  ordered crate publish script with a pre-upload version check, MSRV and
  Python-binding CI, Python wheels on tags and a weekly fuzz run.
- The XLS external-link bounds report `litchi_xls::Error::Limit` with
  `LimitKind::ExternalLink` instead of `Error::ReaderLimit`; File text of a
  workbook whose used ranges exceed the cell budget is now sparse instead of
  a `limit_exceeded` error (force `SheetTextLayout::Dense` through
  `File::text_to` for the former refusal).

### Deprecated

- `soapberry-zip`'s `read_many_parallel`, `read_many_parallel_results`,
  `read_many_parallel_cached` and `read_all_parallel`; use a
  `ParallelReadSession`.
- The top-level `litchi_ops::keys::LINE_WIDTH` constant. PPT and PPTX shapes
  and placeholders read `lineWidth` as a length while charts keep a number;
  use `keys::shape::LINE_WIDTH`, `keys::placeholder::LINE_WIDTH` or
  `keys::chart::LINE_WIDTH`.

### Removed

- Removed obsolete document probes, duplicate examples, and benchmark examples superseded by maintained benchmarks.
- **Breaking:** the Rust `Document`, `Presentation` and `Workbook` openers and
  `sheet::open_*_workbook`; use `litchi::open` and the family views.
- **Breaking:** the `litchi::document`, `presentation`, `ooxml`, `odf`, `iwa`
  and `formula` modules, and the `litchi-ole`, `litchi-ooxml`, `litchi-iwa`
  and `litchi-formula` crates.
- **Breaking:** the old OpenDocument, RTF and iWork root types.
- **Breaking:** old feature names. Use `iwork` (or `pages`, `keynote` and
  `numbers`) for `iwa`, `equation` for `formula`, `images` for `imgconv`,
  `encryption` for `ooxml_encryption`, `eval` for `eval_engine`,
  `web-functions` for `eval_engine_web_functions`, and `all` for `full`.
  `ooxml` and `odf` now select the formats they name, and `ole` enables only
  the shared OLE structures; use `legacy` for DOC, PPT and XLS.

### Fixed

- Open XLS workbooks, and charts embedded in DOC files, whose window is marked very hidden but not hidden, as Excel writes for embedded objects.
- In XLSB, a new last cell of a row is no longer lost when a later edit removes or moves the next row.
- PPTX slides inherit title and body formatting, empty text boxes retain formatting, and dumps identify omitted text frames. Batches remove linked slides and apply repeated formatting to merged cells faster.
- ODP and ODS files with a byte order mark at the start of a part no longer fail when you add a slide with a title, add a comment, change layers or page layouts, or read the view settings of a workbook.
- Edit ODT, ODS and ODP files that contain versioned embedded documents. Writer charts now report `column` for upright columns and `bar` for horizontal bars.
- Wildcard queries now work in FODS spreadsheets and in ODS files with a UTF-8 byte-order mark. FODS supports editing and removing conditional formats and data validations.
- New Numbers tables accept text and formulas beyond row 256 and row heights beyond row 65,536. After removing all tables, you can add one using the workbook theme.
- DOC queries work after Word resaves a converted file, list objects in text boxes and report icon display correctly. If a tracked change blocks object removal, the error names the revision.
- RTF files with empty picture properties open correctly. Conversions between RTF, DOCX, ODT and DOC keep picture crops editable, retain the hidden areas and warn about omitted pictures.
- PPT batches fit more embedded WAVs. Replacing a sound frees unused samples, and dump replay preserves unnamed clips.
- XLSX sheet removal preserves unmarked UTF-16 custom XML. Removing the last chart or picture releases its empty drawing. Replacing a fill keeps extensions on surviving gradient stops.
- Listing the equations of a DOC with very many equations takes seconds instead of minutes.
- Converting DOCX, ODT and RTF to DOC keeps pictures in footnotes and endnotes, prevents duplicated table cells after pictures, and displays placeable WMF and supported Macintosh PICT images in Word.
- Moving or removing an RTF paragraph now moves or removes its pictures, notes, fields and equations across a deleted paragraph mark. Paragraph edits also work beside deleted marks after table rows.
- Flat presentations open with embedded documents, older OpenOffice packages and vertical Impress layouts are readable, and unknown statistics no longer block ODF property edits. With `--json`, `get`, `query` and `view` discard partial output on read errors.
- RTF conversion keeps pictures in headers, footers and table cells, preserves note pictures in DOCX and ODT, and warns about flattened text boxes, omitted pictures and equations.
- RTF paragraphs and tables stay editable beside tracked paragraph marks and grouped list labels, and removing several rows preserves the font of the next empty paragraph.
- PowerPoint ODP files stay editable with linked notes drawings, shape text keeps its first run’s style, and you can edit accessible labels on groups, connectors, charts and pictures. ODF metadata edits preserve Word’s unknown character count.
- RTF conversion keeps one copy of each Word picture. DOC preserves text after nested tables and writes large sets of equations faster. The CLI warns when conversion drops equations.
- XLSB edits clear affected what-if table results and dependent formulas’ cached values until Excel recalculates them. Calculated columns now follow row and column shifts.
- DOCX dumps preserve table styles, page layout and typography, including in large reports. Replay respects custom defaults and can append tables after existing text. Read-only documents reject batches before consuming their input.
- DOCX dumps run faster on tables with uneven rows and preserve column spans in large reports when whole tables fit the replay limits.
- ODT dumps run faster on long documents with comments, preserve notes and text boxes in indexed headings where possible, and identify skipped sections, fields and marks.
- Setting `src` in XLSX, XLSB, DOCX and PPTX updates the picture Office displays and keeps the preview when the SVG is unchanged. XLSX and PPTX dumps warn and use the PNG preview when the SVG would displace another picture.
- You can edit Excel XLSB files with shared running totals, shared formulas anchored inside their ranges, and rules or local names used across sheets. Removing a sheet identifies blocking formulas. Conversion reports unreadable sheets. XLSX exports report and keep saved values for formulas that need omitted tables, avoiding `#REF!` after recalculation.
- Editing an XLSX or XLSB table total now updates its column definition, and saving a macro-enabled Office document with an incompatible extension reports which extension to use.
- Best-effort replay uses less history for DOCX paragraphs and XLS cells. DOCX reports with lists or complex table cells, PPTX decks with repeated tables and some Excel pivot reports dump faster. PPTX dumps name the range of omitted slides.
- RTF edits follow reading order, so `--index` counts both paragraphs and tables. Edits preserve inherited fonts and tracked paragraph deletions after tables. Text views show leading cell text and tables in field results.
- XLSX and XLSB edits clear outdated formula results, including those from changed sheet ranges, and ask Excel to recalculate on open. XLSX batches warn when a sort uses a cell’s last saved result.
- DOCX uses less memory when removing pictures or accepting their tracked deletion. Atomic batches group consecutive picture paragraph removals. Replacing a picture removes the old image after its last use.
- ODT dumps preserve styled runs around fields, keep sections, headings and indexes in document order, and check document defaults faster on large files. Warnings identify skipped content and hidden text that replay can expose.
- XLS edits clear outdated formula results, including after date system and row visibility changes. `get` reports `evaluated=false` until a result is saved. Excel recalculates affected formulas on open in automatic mode.
- RTF files with Word equations now open and keep unrecognized math intact. Linked equations appear separately from their labels. Markdown renders supported body equations as LaTeX, and exports and text views report how many equations they omit and where the first appears.
- XLS conversions preserve deleted-sheet errors. XLSX reads and dumps recover shared formulas across gaps and worksheet edges, text views mark uncached formulas with `=`, and `validate` accepts Excel chart ranges while reporting malformed references in cells and names.
- Long batches of XLSX and XLSB cell formatting, XLSX column widths, XLS cell edits and DOCX copies and moves now use less undo history.
- XLSX sheet edits update 3-D ranges and request recalculation. Sheet paths accept spaces, and new XLSX names reject tabs and count UTF-16 units. Conversions between XLSX and XLSB and from XLSX to XLS preserve recalculation requests.
- Removing XLSX worksheets, spreadsheet charts or PPTX layouts now removes parts they used exclusively. XLSX sheet removal reads UTF-16 Power Query data. DOCX removes unused pictures, charts and embedded files when their enclosing content is deleted, and also unused notes when a tracked deletion is accepted.
- DOC conversions keep tracked text edits within Word’s limits and warn when changes are accepted. DOCX text and ODT Markdown omit deleted text. RTF exports preserve reviewer names and omit deleted comment ranges. RTF reads and conversions show current text, keep tables, pictures and equations in order beside deleted text and prevent deleted fields from being recalculated. RTF files with overlapping revisions or deleted comment references open and retain their changes through edits. Editing text or moving paragraphs beside a deleted field preserves its history, including next to a table. Word conversions keep the surviving paragraph’s formatting and handle multiple comments in one paragraph.
- Excel opens XLS patterns with automatic colours, XLSX replay preserves totals and column formats, and Word honours DOC row revision decisions. `create --from` protects the template from overwrite. Removing PowerPoint effects updates click timing. RTF names retain escaped characters, and extracted EMZ, WDP and HEIC pictures keep their extensions.
- RTF text views and Markdown now show tables between the surrounding paragraphs and keep blank paragraphs and line breaks beside tables.
- RTF files saved by Word with Unicode style names now open and keep their names and list labels through edits. Numbered paragraphs follow both list indents, and Markdown shows saved `QUOTE` field results.
- XLSX columns stay visible in Excel after you insert, group or unhide them without setting a width, or reset their width. Litchi now writes the default width of the sheet, and `get`, `query` and `dump` no longer report the standard width as one that was set.
- ODP and FODP slides accept new drawings before or after a hyperlink, including a link shared by several drawings, without extending the link to the new drawing.
- XLSX workbooks saved by Excel accept new sheets and sheet removals. The folder that Excel stores in the workbook no longer blocks them.
- ODS cell and sheet edits clear outdated results while preserving unrelated conditional sums, averages, matrix results and external references. Atomic cell batches report the failing command.
- DOCX respects custom default table fonts. PPTX recognizes renamed Office attachments and removes click-triggered effects and grouped zoom previews.
- PPTX single commands and batches can remove pictures, charts, SmartArt and embedded files without disturbing adjacent equations, embedded objects, zooms or shared media.
- DOCX conversions to DOC, RTF and ODT preserve table styles’ cell shading, borders, margins, vertical alignment, bold, italics, theme colours and font size. Strict conversion reports circular styles and row layout differences.
- `capabilities` and `schema` now recognize DOC structural edits and give more accurate reasons and error codes for refused operations across Word, Excel and PowerPoint formats.
- XLSX formulas, defined names and filtered chart ranges follow cells moved by `--shift up` or `--shift left`. Shifts preserve table headers, totals and at least one data row, check rules across worksheets and request recalculation on open.
- XLS edits keep what-if tables together and preserve results that ignore a changed input. Affected tables, `FORMULATEXT` results and their dependents are marked for recalculation when Excel opens the workbook.
- ODS row and column edits clear affected formula values and displayed text for recalculation, including references across sheets, named database ranges and short result ranges in `SUMIF`, `AVERAGEIF` and `LOOKUP`.
- DOCX uses the detected Office file type even when the name or type hints disagree, and keeps password-protected and rights-managed files in named packages. Replacing an attachment repairs its relationship, and validation accepts legacy Office objects.
- Shifting XLS cells, rows or columns now marks affected lookups, dynamic references, implicit intersections and their dependents for recalculation across sheets. This includes cells beyond the written result range of `SUMIF`, `AVERAGEIF` and `LOOKUP`. Unrelated `OFFSET` formulas keep their stored results.
- On PPTX slides with equations, embedded objects, zooms, 3D models or ink, you can now add, format, move, group and remove other drawings without changing those objects.
- DOC text, searches and Markdown omit tracked deletions. Revision queries list changes across all stories. Nearby edits in the body, headers, footers and notes preserve deleted text. Conversion reports flag omitted text box deletions. Dumps flag omitted history and preserve fully cleared cell borders. DOC table and cell borders now default to 1.5 pt for `thick`.
- ODF formulas open when the body of a MathML `lambda` is an interval with two endpoints.
- Word opens converted DOC files with text boxes. DOCX conversions to DOC and RTF preserve automatic note reference sizes, note paragraphs and symbols. DOC keeps notes attached to their text in and after nested tables, and RTF conversions retain symbol fonts inside notes. Strict conversion checks note symbols across tabs and line breaks and reports each lost reference separately from unused note definitions. DOC conversions keep paragraph mark formatting separate from footnote, endnote and comment references, even when a comment is the only reference. ODT tables share the space left after indentation among columns without widths. Conversion reports flag misplaced comments and replaced custom note marks.
- Excel now displays the tiles and rings of treemap and sunburst charts. Editing or replaying these charts in XLSX and XLSB repairs the numeric dimension used by earlier versions.
- ODG and ODC additions reject repeated properties and report invalid keys in input order. PPTX theme edits prefer the first master’s theme among competing links. Undoing slide removal after reopening restores unused SmartArt declarations.
- XLSX, XLSB, XLS and ODS cells set with `type=date` keep existing number formats or use a suitable default. Single-digit date fields are padded, and invalid seconds and numeric time zone offsets are rejected before writing.
- XLS formulas keep array expressions inside `AGGREGATE`, and XLS and XLSB accept seven or eight arguments for `ODDLYIELD`.
- ODS layout edits and page breaks preserve local XML prefixes without leaving empty break styles. LibreOffice Calc applies changed validation formulas from the first cell in the range, and damaged validation rules no longer block unrelated edits. Picture batches handle repeated rows and cells together, so dumps can retain more pictures for replay.
- PPTX and PPT conversions keep links, screen tips and slide actions on text boxes, placeholders, pictures, grouped shapes and table cell text. PPTX slides and links survive changes to XML namespace prefixes. Converting to PPT preserves drawing names and warns about missing destinations, omitted custom show members, lost drawing properties and clicks PowerPoint may discard on whole groups or tables.
- DOC paragraphs can be aligned, spaced and indented after their text has changed, including in files saved by earlier versions. When a list or another setting prevents a paragraph change, the error names the property and the reason.
- Changing a chart series color keeps marker-only scatter plots disconnected and colors the visible band on 3D line charts.
- XLSX sheets now place a new AutoFilter before an existing sort, so filter and display changes can be saved together.
- Adding shapes to older PPT files preserves document record order. PPT conversions keep WAV files with trailing data or streaming headers, retain intact sounds beside damaged ones and report inconsistent G.711 headers.
- Saved ODS patches for conditional formatting, validation, sheet and drawing edits can be loaded, applied and undone.
- `VLOOKUP` and `HLOOKUP` evaluate to `#N/A`, as in Excel, when the value is missing and the column or row number is too large. An error as the value to look for is then returned itself.
- `LCM` counts a blank cell of an area of several cells as 0, and `LOOKUP` returns an error given in place of its lookup vector, as in Excel.
- `SUMIF` and `AVERAGEIF` accept an area to add up that has another size than the area with the criteria. As in Excel, only its first cell counts.
- XLSX row and column edits are refused when a shape or picture links to a cell that moves, instead of leaving that link at the old cell.
- Resizing or hiding a repeated ODS row with standard prefixes keeps its drawings and comments together. Picture edits preserve crops with long image headers. ODS dumps keep cell formatting when pictures exceed the replay limit.
- Spreadsheet recalculation keeps space-separated numbers and numbers pasted with nonbreaking spaces as text. It also matches Excel on mixed values in conditional aggregates, blank lookup keys, error cells in statistical tests, array `TYPE` and decimal halves in `MROUND`.
- PPT and PPTX conversions preserve shared WAV files, hidden audio frames, click and hover sounds, and looping transition sounds. Conversion reports name each affected frame or control when a sound is omitted and list playback settings such as trim and volume that cannot be preserved.
- Row and column edits in XLS and XLSX now keep merged cells and references at the last row or column aligned with Excel, and undo restores the original XLS ranges.
- Removing a DOCX section break preserves inherited headers and footers. Batches edit fields and insert paragraphs faster, keep list numbering on replay and retain valid edits when the final section cannot be removed. Warnings identify blocked text boxes and distinct watermarks.
- Excel opens XLSB files with `IFERROR` and `CHOOSE` and recalculates `COLUMN`, `CELL` and `SUMPRODUCT` correctly. Litchi reads nested choices and Excel array formulas, and setting the same formula again repairs older files while preserving valid references.
- XLS, XLSX and XLSB check new and changed conditional formatting and validation formulas for errors that prevent Excel from opening a workbook. Unrelated edits preserve existing formulas. Conversions report omitted rules.

- Microsoft PowerPoint opens PPT files after a slide with speaker notes is removed. Removing a slide now also removes its notes page and the links that only those notes used. To repair a file from an older version, change anything on one of its slides.
- Deleting a PPT slide removes it from custom shows. Links follow slides through moves and copies, and a replacement slide cannot inherit a deleted slide’s incoming links. An atomic batch can remove or retarget those links in either order. Hyperlink selectors skip links that were already broken.
- DOC tables with cells merged across columns keep the text of these cells in Microsoft Word, and files with either order of the merge marks read alike.
- DOC edits change the paragraph that the path names when a section break stands directly before an earlier table. They removed, moved or formatted the paragraph behind it. Swapping two paragraphs leaves the breaks of their sections in place. Swapping or moving a paragraph next to a table puts it on the side of the table that the command names.
- DOC files list their list definitions in the order that Microsoft Word needs, so that it no longer repairs documents with lists from other programs.
- RTF conversions write list restarts, right-to-left text and right-to-left tables in the form that Microsoft Word reads. Word no longer refuses RTF files with restarted lists.
- Documents with dates in nanoseconds, as LibreOffice writes them, convert to DOCX files that Microsoft Word opens.
- Conversions to DOC and RTF no longer fail for distances that these formats do not hold. The report names what was left out.
- Conversions between DOCX, DOC, RTF and ODT keep list indents and label formatting, table borders, cell margins and shading, highlights, strikethrough, small caps, emphasis marks, text borders, line numbering and the text formatting of DOCX table styles. A property the target cannot hold is reported by name, with the number of places that lost it.
- Microsoft PowerPoint opens PPT files with embedded WAV sounds that Litchi creates or converts. It refused such files; create or convert them again.
- Word field refresh reports invalid sequence resets and counter overflow as unsupported, preserving cached results for fields it cannot calculate.
- Excel shows `chartFill` and `plotFill` set on XLS charts that had the default look, and opens XLS charts after an axis bound was set to `-0`.
- Damaged XLSB pivot groups no longer block unrelated cell edits or conversions, and large neighbouring pivots no longer prevent adding an XLSX pivot in a free area.
- XLSX and XLSB pivot lookups now load only the requested view. Queries limit memory used by repeated field labels and still list pivots whose labels exceed the limit or whose caches cannot be unpacked.
- Microsoft PowerPoint opens PPT files that Litchi edits, and PPT and PPTX files that it creates or converts from each other, also after the last slide is removed. It refused files that older versions edited, created or converted. To repair such a PPT file, change anything on one of its slides with this version (a change of the document properties alone is not enough), and convert files again that an older version converted. `litchi validate` accepts ordinary PPT files, and with `--json` it warns about files that need this repair, `add` takes `hidden` on PPT slides, and PPT text can use any `font`. Removing a slide or frame now releases unused objects, charts, sounds and hyperlinks. A later slide edit can repair orphaned entries left by older versions.
- PPT paragraphs show the line breaks at their start and end, and these can be selected, also when a break is all of the last paragraph.
- Undoing a stored PPT patch restores every changed record exactly, also after an edit with several changes, such as removing a frame and hiding the slide. Such an undo could be refused. In files that hold a PowerPoint 95 and a PowerPoint 97 presentation, the undo restores the text but not the PowerPoint 95 streams. Older versions of Litchi refuse to undo patches stored by this version.
- Excel shows changed theme colors and fonts of XLSX files that Excel saved. Before, it kept its built-in theme and wrote that back on saving. To repair a file, change a theme value again.
- XLSB files refuse a merge that touches a table. Excel could not open files with such a merge.
- Excel calculates common statistical formulas in ODS files, including `BETA.DIST` with a computed cumulative argument. ODS print titles follow sheet, row and column edits, and setting or clearing them replaces broken definitions.
- Excel opens ODS files that have named ranges, and shows their charts, shapes, hidden rows and cell fonts. An edit repairs files whose named ranges come before the sheets. Conversions to ODS keep cell notes, and a named range can be on a sheet whose name has spaces.
- Excel opens XLSX files with a pivot table whose source column holds both dates and numbers. Files that earlier versions wrote with such a column did not open.
- XLSX pivot tables show the same results as Excel after a refresh when the source has logical values, errors or text among its numbers.
- Microsoft Word shows the numbers and bullets of ODT lists that `listStyle` makes. Editing a list in a file from an earlier version repairs that file.
- Microsoft Word shows double strikethrough in RTF files, superscript note marks and the text defaults of new DOCX files, and new DOCX shapes, text boxes and pictures above the earlier ones. ODT tables without column widths fill the text width in DOCX, and new ODT links are blue and underlined.
- New DOC files have default tab stops every half inch, so Word shows the gap after list numbers and at tabs. In a DOC created by an older version, set `defaultTabStop` to `36pt`.
- Text, links, fields and pictures that Litchi puts into a DOC paragraph no longer end the paragraph in Word, also after find and replace. In documents with headers, notes, comments or text boxes, Word shows the last body paragraph with its own formatting. DOC files edited with an older version show extra paragraphs in Word; the next change of text or formatting with this version repairs them.
- Real Excel shows every note of an XLSB file converted from XLSX, XLSB or XLS, and conversions between the Excel formats keep whether a note is always shown. Between XLSX and XLSB they also keep its place and size.
- Conversions to XLSB keep color scales, data bars, more icon sets and the colors, bold, italic, underline and strikethrough of conditional formats, and conversions from XLSB no longer drop them. The conversion report names rules that lose a part.
- Excel applies the formula rules of conditional formats that litchi writes to XLS. It ignored them before, because the formula referred to cells in a way that Excel accepts only in cells. A rule with a union or an intersection of ranges, which makes a file that Excel does not open, is refused; conversions to XLS leave it out and report it.
- Excel calculates the formulas that litchi writes to XLS cells. Formulas that use a cell as a value, such as `A1+B1`, `A1%` or `IF(A1>0,B1,B2)`, showed `#VALUE!` as soon as Excel calculated them again. In a file from an earlier version, set the formula of such a cell again, also to the same text, to repair it. Whole columns and rows, as in `SUM(A:A)`, work too, and functions that only macro sheets can call are refused.
- Formulas that calculate over whole ranges, such as `LOOKUP(2,1/(A1:A5<4),B1:B5)`, `MATCH(TRUE,INDEX(A1:A5>2,0),0)` and the array formula `{=SUM(IF(A1:A5>2,B1:B5))}`, give the same results in Excel after a conversion to XLS as before it. They showed `#VALUE!` or a wrong number. The same formulas work in XLS cells, in validations and in the rules of conditional formats, which may nest functions up to 64 levels deep (`IF` and `CHOOSE` up to 38, the most Excel opens).
- XLS files open when an array formula uses `CHOOSE`. litchi took what Excel writes there for damage.
- Setting a chart series `name` to the text it already shows no longer replaces its reference to a header cell. Conversions to XLSB select only the active sheet, so an edit in Excel no longer changes every sheet, and a damaged style part no longer makes a conversion of an XLSX file run without end.
- XLSX and XLSB dumps warn about merged cells only when they leave some out, and the report of a conversion to XLS names conditional formats that lose theme colors, borders, number formats or font sizes.
- `validate` accepts XLS files with embedded charts, padding after the last record, or both an Excel 5 and an Excel 97 stream, as Excel writes them.
- Conditional formats with several areas keep their cells through XLSB, XLS and ODS conversions, moved XLSX tables keep column names and header cells equal, XLSX scatter and bubble charts take their X values from the first column of `dataRange`, LibreOffice reads formulas in ODS files that litchi creates, and editing an ODF 1.2 file that an older litchi rewrote makes LibreOffice open it again.
- An edit of an ODS or FODS sheet no longer joins equal neighbouring rows or cells with formulas. LibreOffice read the formula of joined rows and cells only once, showed the others empty or in the wrong place, and lost them when it saved the file.
- An RTF batch that adds a picture and then removes another one removes the picture it names, not the new one. A batch that removes more than 64 pictures no longer takes a wrong one.
- Removing an XLSX chart keeps the other members of its group, and chart ranges quote sheet names such as `A1` or `R1C1`.
- DOCX text, search results and dumps include characters of symbol fonts, and text edits replace them with the text around them. A command that sets the text of a single run keeps them, like its tabs and breaks.
- With `--unsupported warn`, large DOCX and RTF batches that skip properties run as one edit, and an item that fails still lists what it skipped.
- PPT shape shadows read eight bare digits as `AARRGGBB`. PPT fills, lines and table borders report translucent colors as unsupported.
- XLS data validations can be moved when their formula contains `#REF!`, and keep the cells the formula names.
- XLSX drawings that start with a byte order mark can be edited.
- ODS and FODS Markdown shows the description or title of embedded objects.
- Pages, Keynote and Numbers files with charts of mixed font sizes can be read in full.
- DOC sections accept up to 44 columns and vertical margins up to 1583.25 pt. Conversion to DOC reduces larger values and reports it.
- ODF files whose manifest states no version, or only on its root entry, keep it that way when litchi rewrites the package. litchi stated version 1.3, and LibreOffice then refused files of another version.
- DOCX `add` returns the path of the new element even when display equations, tracked changes, or wrapped paragraphs precede it.
- DOCX, XLSX and PPTX charts now keep extended-chart title and axis formatting and name ignored options. Settings such as `holeSize` on a bar chart can now fail by default. Use `--unsupported warn` to apply the remaining settings.
- XLS conversions now index shared strings correctly. Text and formatting edits repair placeholder indexes in older Litchi workbooks.
- DOCX, PPTX, XLSX and XLSB edits preserve shared parts when another relationship uses different letter case or points to the part from the package root.
- XLSB accepts the first custom number format in a workbook, validates new format codes and follows Excel’s icon order. Conversions to XLSB retain more conditional formats and long validation lists, and the CLI counts losses by sheet and content type.
- ODS and FODS preserve significant spaces, tabs and line breaks in cells, formatted runs and comments.
- New XLSB workbooks, including conversions from XLSX and XLS, now store conditional formats, data validations, hyperlinks and page settings in the order Excel expects. XLSX dumps warn when they skip page fitting, even with only one page count.
- XLSB preserves relative references in validation rules and keeps reference unions and intersections during conversion. Deeply nested and very long spreadsheet formulas now calculate and convert, or return a limit error, without overflowing the stack.
- `litchi_sheet::formula::Expr` now implements `Drop`, so that very long formulas are freed without overflowing the stack. Code that moves operands out of an `Expr` by pattern must borrow, clone or `std::mem::replace` them instead.
- More XLSB edits, such as merges, sparklines, pictures, slicers and timelines, keep worksheet records in Excel order and preserve sheet and hyperlink identifiers. XLSX sheets with page fitting enabled and no page counts now report `fitToPage=1x1`.
- Large XLSX dumps with row heights and formatted cells replay without extra undo history. Batches stream long runs of cell values and group picture and shape edits. Pictures added to Strict drawings remain editable. Dumps warn about data bars that use the positive color for negative values even when a tab or line break precedes the rule ID.
- Spreadsheet formula and ODS column labels now handle the full zero-based `u32` range without overflow.
- Hiding, outlining or best-fitting an XLS column that has no stored width no longer makes it narrower.
- XLS batches can write more than about 1 MB of text in a row, so dumps of text-heavy sheets replay. A cell accepts 32,767 characters in every script.
- The library keeps DOCX and PPTX edits if the source file is overwritten, even after signature removal. CLI edits of DOCX and PPTX files check for source changes before replacing the destination.
- DOCX picture crops outside 0 to 100 percent, as Word stores them, can be set back from the value a read reports. Adding a picture with both an alignment and an offset on the same axis is refused, and a picture whose layout cannot be edited is reported as unsupported, not as an invalid value.
- RTF hyperlinks, `INCLUDEPICTURE` and other fields no longer show hexadecimal picture data as their text, including in DOCX and ODT conversions.
- DOCX Markdown export reads self-closing `w:hyperlink` elements. With `--keep-empty`, it retains hyperlinks without runs in table cells.
- WMF text rendering accounts for internal leading in positive font heights.
- XLS preserves written parentheses and numeric literals. XLSB applies signs before percent and evaluates powers left to right. Reapplying a displayed XLS or XLSB formula preserves its tokens and cached result. PPTX additions keep line breaks and table widths, and dumps flag omitted notes. RTF style paths accept spaces. ODF errors distinguish missing passwords from unsupported encryption.
- Keynote edits report the correct nesting depth for deeply grouped fields, and Numbers formula names can be read when a caller sets a low input limit.
- Edits preserve automatic chart titles, ODS row visibility and merged PPTX table spans. PPTX connectors reject missing target IDs, RTF styles reject symbol fonts, spreadsheet cell errors explain how to proceed, and new XLSB workbooks use bottom alignment.
- ODP find and replace matches displayed spaces at CDATA boundaries. ODP and ODT edits keep XML valid when joined text contains `]]>`.
- ODP hyperlinks retain their visible text, repeated spaces, tabs and line breaks in Impress and PowerPoint after formatting or a URL change. Find and replace skips hidden ruby text and preserves nonbreaking spaces, spaces after explicit controls and formatting across linked spans. Edits preserve local namespace bindings and accept spacing around XML attributes. Changing a split link updates each URL while preserving its tooltip and identifiers. Edits that would discard objects inside a link are refused. New tables match the size of their rows and columns. Reapplying a font weight leaves ODP files unchanged when other scripts have no override.
- ODP edits protect rotated positions, shared styles and older manifests. Pages rejects empty table names, DOC checks extreme margins, and DOCX accepts null picture alt text and rejects conflicting tab keys. Multi-step XLSX batches preserve unread corrupt parts byte for byte.
- Chart queries now read text X values and direct color mappings. Chart edits accept OfficeCLI formatting aliases and preserve existing title formatting when adding text. Reported chart formatting omits false bold flags and writes `legendFont` colors without `#`.
- PPTX batches accept `"alt": null` when adding a picture, and repeated XLSX best-effort batches report snapshot limits consistently.
- DOCX cells accept formatting after closed fields and alignment or direction changes beside equations. Replacing a carriage return between proofing marks keeps the run formatting, and new drawings receive unique IDs.
- DOCX Markdown export preserves nested targets and links across paragraphs, accepts proofing marks and target frames, and shows cached text for bare or `MERGEFORMAT`-only `HYPERLINK` fields. Hyperlink node operations refuse nested links.
- MATCH, VLOOKUP and HLOOKUP now default to approximate matching on sorted data. MATCH accepts descending order, booleans and numeric text, and COUNTIF compares plain and wildcard text with the same case folding.
- DOCX Markdown keeps unnumbered paragraph styles and literal labels, supplies decimal numbers for undefined list levels and renders Heading 7–9 as level-six headings.
- DOCX Markdown preserves nesting and numbering across empty bullets, removes note separator tabs, protects indented prose and groups consecutive paragraphs of the same code style in one fence.
- Markdown export keeps visible DOCX code and list markers, and places spaces outside bold, italic and strikethrough delimiters.
- Exact MATCH, VLOOKUP and HLOOKUP searches and wildcard mode in XMATCH and XLOOKUP now honor Excel text wildcards and tilde escapes. COUNTIF and SUMIF criteria also recognize `~~` as a literal tilde.
- XLSX cell edits preserve sparkline date ranges on the same worksheet.
- XLSX `Edit::put_hyperlink` and `Edit::remove_hyperlink` can target worksheets created in the same edit. `Edit::sheet` selects only source worksheets. Hyperlink patches reflect sheet renames.
- When several styles of the same type are marked as default in a DOCX `stylesWithEffects` part, `get_default` now returns the last one in document order.
- PPTX edits and slide copies avoid case-insensitive part name collisions for pictures, sounds, themes, charts and embedded objects. XLSX charts and numbered OPC parts, including signatures, follow the same rule.
- MATCH, XMATCH, VLOOKUP and HLOOKUP return #N/A when nothing matches, every lookup function returns an error lookup value instead of matching it (XLOOKUP gives its `if_not_found` value when one is supplied), and XLOOKUP and XMATCH return #VALUE! for an undefined match or search mode or mismatched ranges.
- Exact lookups ignore case without expanding characters such as ß and distinguish numbers from numeric text. VLOOKUP and HLOOKUP accept numeric text and booleans as indices. Undefined lookup arrays return `#NAME?`, MATCH returns `#N/A` for two-dimensional ranges, and MATCH, XMATCH, VLOOKUP and HLOOKUP report invalid arguments before lookup value errors.
- Legacy Office exports to OOXML preserve Word section direction, Excel print gridlines and headings, and PowerPoint master bullet percentages, fonts and colours. Reports identify omitted absolute bullet sizes and print settings. Strict exports stop before writing when these settings would be lost.
- RTF and DOCX conversions keep highlights, character shading and paragraph fills separate and leave disabled shading unpainted. Reports locate invalid RTF colour selectors by story, cell or enclosing table and identify note references moved out of cells. Signed zero selects automatic colour.
- Source-backed edits that create a relationships part now give it a content-type Override when the package has no Default for `.rels` parts, so the edited package stays valid.
- XLOOKUP returns #N/A when nothing matches and no `if_not_found` value is given, and Pages body shape text edits report an oversized text storage as a limit error instead of invalid source.
- Pages page text fails with a limit error instead of skipping an oversized text box, and SUM converts typed text that XLOOKUP returns as its `if_not_found` value.
- Pages omits a disabled text body, keeps inline shapes and tables in reading order and discards stale page layout and preview data after body edits. Character styling rejects positions inside UTF-16 surrogate pairs and checks the result of overlapping edits.
- Keynote recognizes native transition names, keeps slide numbers on otherwise empty slides and handles table frames whose size differs from the grid.
- iWork line endpoints respect the saved path scale and rotation. Pages and Keynote keep paragraph breaks and literal cell punctuation during text extraction.
- Numbers preserves existing formula errors during unrelated edits, resolves sparse cells and controls by their row within a tile and keeps embedded line breaks in CSV output.
- Numbers opens tables with rejected formulas stored in separate text objects. Cell queries return the rejected input as error text and preserve valid cross-table formulas.
- Numbers can edit tables whose metadata locators share a prefix with another archive member.
- Numbers identifies chart dependencies that prevent cell edits in a valid workbook.
- iWork table merges use the native range encoding for single rows and columns. Removing the final merge preserves the owner identity and next formula index.
- Replacing plain text with a number in Numbers now selects the numeric format and keeps an explicit Text setting for later use. Cell comments work beyond the last stored column of a wide row.
- Creating a table in an iWork document now gives it the row storage needed for its own size, including tables that span more than 256 rows.
- iWork formula cells retain a saved error even when the app omits its message.
- Word table cells keep paragraph breaks and inherited XML prefixes. PowerPoint XML text keeps adjacent styled runs together and preserves explicit breaks. PPTX table cells retain spaces and empty paragraphs.
- DOCX text streaming includes text boxes in their anchor paragraphs. XLSX and XLSB plain text shows saved formula errors in both eager and source-backed reads.
- Converting XLS and XLSB files to XLSX preserves literal escape sequences in text cells and saved formula results.
- Conversions between XLS, XLSB and XLSX preserve explicit page numbers and multiline headers and footers. Missing print images produce a loss warning. Literal ampersands in text and font names no longer trigger a picture warning.
- XLS cell formulas follow Excel operator precedence and preserve intersections and unions. Formatting edits retain untouched theme colors, and worksheet view and palette errors are clearer.
- XLS conversion preserves array formulas that return references and avoids orphaned cells when a formula exceeds the XLS grid. Converting a workbook with hidden sheets keeps its initial visible tab.
- Excel conversions preserve manual calculation and the leftmost tab independently of the active sheet. Conflicting XLS worksheet modes produce a loss finding.
- Direct exports from Excel 4.0 and 5.0/95 report omitted charts, defined names and formulas reduced to cached results. Strict conversion refuses these losses.
- XLSX exports report unresolved shared formulas even when a damaged group has a usable cached result.
- The Python extension builds directly with Cargo on macOS.
- XLSX cell queries and text exports normalize raw XML line endings in simple shared strings, formatted text and CDATA. Encoded carriage returns stay intact. Text edits preserve carriage returns and literal spreadsheet escapes. Cache refresh handles escaped control characters and simple arithmetic exported by Numbers as single-cell array formulas.
- Spreadsheet formulas keep their saved results when array calculations or inputs to `SUM` cannot be evaluated. This includes formulas that read secondary values from an XLSX spill range or what-if table. `SUM` counts booleans and numeric text supplied directly and ignores them in referenced cells.
- Spreadsheet `IF` propagates errors in the condition and recognizes `TRUE` and `FALSE` in text regardless of case.
- Excel refresh preserves saved results for unresolved names and unavailable functions. It handles Unicode formula text, blank references, nested subtotals and single-cell arrays exported by Numbers. A small cell read limit also bounds memory use for large range references.
- Excel formulas use the correct coordinates for `ATAN2`, recognize date and clock text, and preserve early calendar dates and decimal comparison boundaries. `FORMULATEXT` keeps spill operators and lambda parameters.
- Excel statistics distinguish direct arguments from referenced text and keep the first mode in a tie. `PPMT` uses the full payment schedule, `MIRR` counts the initial cash flow at period zero, and paired sums keep their input positions aligned. Legacy `CONCATENATE` selects the intersecting cell. `LOOKUP` keeps exact matches. XLS workbooks with UK regional settings use pounds in `DOLLAR`.
- Excel math functions coerce scalar inputs and preserve worksheet errors. Decimal rounding handles ties and extreme digit counts. Text searches and criteria recognize escaped wildcards. Long substring counts and joins stay bounded.
- Numbers reads decimal cells without an intermediate rounding step. Setting a formula now rejects numeric literals that would silently change on save.
- iWork table edits reject integers that would change when written to a cell or a Numbers formula cache.
- Excel recalculation reports use the correct sheet names when a chart sheet precedes a worksheet.
- In packaged ODT files, a single `replace_paragraph_at` call or a batch of these replacements preserves surrounding XML, including scripts, sections and date fields. Mixed transactions can still lose markup such as hyperlinks when they rebuild the body from the paragraph model. Replacement checks the XML encoding and refuses documents that use character references in namespace declarations for ODF paragraphs, lists, tables, note citations or the text body, even in excluded or removed subtrees.
- Editing paragraphs in a flat ODT file with a UTF-8 byte order mark now preserves multibyte text without panicking. ODT and flat ODT readers preserve section boundaries and script contents and recognize document type declarations after the mark. Paragraph and run queries preserve a leading U+FEFF in the text and the requested number of spaces.
- Streamed XLSB cells report the same grid bounds errors as worksheet drafts and reject oversized style indices and formula metadata on scalar values.
- Compressed RTF preserves overlapping text across dictionary wraps. Unix document and picture readers reject named pipes without waiting for a writer. Stream readers still accept piped process descriptors. PPT slide insertion explains refusals, and PPTX comments and XLSX conversion findings have a stable order.
- ODP edits and saves use the opened file even after a path replacement. ODS export keeps case-distinct names, prefers user declarations in exact collisions with Excel built-ins and reports the original source positions. OPC and OOXML attribute wildcard imports work together again. Evaluator documentation builds with default features, and XML asset checks ignore the checkout name.
- XLSX and XLSB refuse appearance edits and note moves through shared parts or links Calc cannot display, including directory case mismatches, literal `./` segments and filename case changes in XLSB comment links.
- XLSB chart title, legend and axis limit edits accept single-owner path aliases and keep the worksheet's chart numbering when other charts are grouped or wrapped in alternate content.
- XLSX checks shared drawing and VML references in every owning sheet before renaming a defined name. Unrelated XLSB edits preserve malformed bold, italic and underline values in text runs and paragraph properties. Equivalent text, colors, numbers and XML booleans keep their original spelling.
- XLSX and XLSB edits verify chart links, enforce staging limits and refuse unsupported chart intervals. XLSX note moves preserve extension attributes. Conversion between the Excel formats reports alternate print content. XLSX to XLSB conversion also reports lost first-page numbering.
- XLSX name edits protect chart text links, consolidation sources including fallback content, and table names, and accept HTML line breaks in VML notes. XLSB to XLSX conversion reports dropped worksheet drawings.
- XLSX to XLSB conversion preserves the scroll position of frozen panes and reports dropped split panes. XLSB named-range queries exclude internal formula bindings.
- Hexadecimal decoding and OOXML font obfuscation now produce the correct bytes on x86-64 builds with SSE4.1 or AVX2 enabled. Default x86-64 builds were unaffected. Invalid hex input now reports the first invalid digit on every target.
- Binary PowerPoint can again insert blank slides, transfer slides and replace speaker notes when unrelated records appear in a different order. Visibility, advance and transition edits accept timing records written after the drawing or color scheme. Background edits still reject a property table that precedes its shape, which could leave the inherited color visible. Newly written slides place timing and header or footer records before the drawing.
- Binary PowerPoint title changes require an exclusive first outline body. The placeholder slot, layout, master, outline references and text headers must agree. Inline title assignments return `unsupported_property`, so `--unsupported warn` can still apply other slide properties. Stacking restrictions are listed for every object with writable `zorder`.
- Binary PowerPoint title and speaker note edits reject text that readers would truncate. Byte text allows 65,534 bytes. Unicode text, including newly inserted notes, allows 32,767 UTF-16 code units.
- Binary PowerPoint background edits require a rectangle with a direct RGB color or a valid scheme reference. They compare the requested color with the visible fill. A matching local color can override a different master background, regardless of the case of the hex digits. An explicit title-master background takes precedence over the main master’s fill, even when the color scheme comes from the main master.
- Binary PowerPoint accepts blank slide insertions and slide transfers when existing pages have unrelated identifier conflicts. It still rejects a new slide that would reuse a live drawing or shape ID, take a notes page's persist ID, or use a shape ID range its drawing does not own.
- Binary PowerPoint wildcard queries skip animation extensions. Duplicating a slide or adding a notes page checks all live drawing and shape identifiers. Slide insertion includes the supplied property values in its staging limit. Strict PPT-to-PPTX conversion reports cover direction and three-slot layout substitutions.
- Single-cell XLS lookups reuse hyperlink locations found during worksheet validation, avoiding a second scan of large sheets.
- XLS text views use less memory on large sheets. Picture `anchorMode` changes accept mixed case, and invalid hyperlink schemes are reported before checks for unsupported moniker fields.
- DOCX-to-DOC conversion preserves the even-page setting and checks each section’s header and footer slots individually. It reports unsupported page-number formats and invalid starts. Strict conversion refuses these settings.
- Binary Word stores header and footer flags separately from the section’s page-number format.
- For supported custom property types, Word conversion reports reserved names that cannot be transferred as ordinary values. The application hyperlink base takes precedence over a conflicting custom property. Strict conversion refuses the conflict.
- DOC-to-DOCX conversion can preserve different underline patterns within one run. Strict conversion refuses a character style selection that follows a direct underline setting or a formatting reset in the same group of modifiers. Consecutive character styles can still lose an inherited underline without a finding. Ordinary conversion can render underlines differently from the source. Conversion also reports unresolved legacy font-size changes and retains the last known size until a later absolute size overrides it.
- DOC-to-DOCX conversion verifies embedded pictures directly in the output package, avoiding a second copy of their image data.
- Removing a locally formatted PPTX shape restores patch serialization when the remaining changes can be replayed. A refusal now names the text setter the caller used.
- PPTX text and bounds edits can follow local formatting, run, paragraph and transition changes. Valid text changes outside the durable patch format, including those on compatibility-processed slides, can still be saved and undone locally.
- PPTX edits validate combined changes against the original slide after removing embedded content. Serializing a source patch now identifies edits that cannot be replayed, while the edited presentation can still be saved.
- PPTX edits check connector targets before removing shapes and preserve legacy control identifiers when adding text boxes or replaying patches.
- PPTX shape additions reserve IDs and references hidden by XML character references. Historical patches can replay safe IDs chosen under the earlier namespace rules.
- Plain PPTX shape transfers preserve inherited namespaces. Transfers involving compatibility markup, referenced namespace declarations or shape extensions retain the original behavior.
- PPTX text-box patches accept the earlier whitespace attribute and gaps in historical replacement IDs. Duplicate IDs and additions after the shape-tree extension list are rejected.
- Cross-presentation slide copy refuses plans whose inverse cannot restore the original ZIP bytes.
- PPTX shape additions reserve the shape-tree ID, keep extension lists last and emit schema-valid text. Command and batch text edits now agree with direct edits on slides containing alternate content or line breaks.
- Removing a PPTX slide inserted by an earlier commit produces a reversible patch that survives serialization.
- Size and checksum mismatches found while reading a ZIP member through a positional reader keep their own error kind instead of surfacing as I/O errors, so callers report them as corrupt input.
- XLSB `visit_cached_values` delivers cells only from completed rows. A limit reached mid-row now returns an error before any callback can see a provisional value.
- Sequential XLSB reads validate tables and external links even on formula-free worksheets. A single worksheet can now hold a million cells under the default scan limits. Explicit binary-index limits still apply.
- Sequential XLSB reads now check worksheet features, scenarios, comments and formula references like grid reads. They report worksheet repairs once and return the same error when PivotTable formula context is unavailable.
- XLSB grids and sequential reads reject truncated cells, inconsistent row or formula lengths and misplaced shared or array formula definitions. Both report ignored trailing cell bytes and keep the last value at a repeated coordinate, including cells before the first row header.
- PPTX publication preserves C0 and C1 control characters in external hyperlink targets using URI percent escapes.
- The public RTF document header ends with a delimiting space, so body text that starts with a digit or a space survives a round trip. Callers that wrote their own space after `write_document_header` should remove it; it now becomes a leading space in the body.
- VBA projects can publish designer and name-map identifiers whose ASCII capitalization differs from the module directory.
- DOC rejects subdocument character counts that exceed the supported position range.
- Keynote media reads and edits accept small per-entry byte limits. Undo of chart title, axis title, value-axis, arrangement and data edits accepts the original length framing, including a source written with a wider length prefix than needed and edits that change a length-prefix width, and retains the preview count for chart axis edits. Chart title and axis edits that shorten a message publish canonical length framing instead of failing verification.
- PPTX additions verify the returned path against the inserted drawing’s ID and kind. Chart series and SmartArt nodes remain accessible when a slide uses character references in namespace declarations.
- PPTX additions apply names, formatting, crop and links to the newly inserted object. Native text boxes are inserted before the first shape-tree extension list. Shape transfers retain their original placement. Table edits reject ambiguous row and cell addresses. Column insertion keeps row extensions last and checks that every row can hold the new cell.
- Applying run formatting to an existing empty PPTX paragraph preserves its paragraph mark and patch replay. Unsupported combinations of local and structural changes are refused before publication.
- PPTX insertions apply one staging limit to the complete request, including explicit table row and column counts, table data and style, equation program IDs, geometry, text, formatting, names, alternative text, links and decoded images. A number, boolean or token used as text now counts the same as its text spelling. Edits count unchanged assignments too. Changing a hyperlink keeps an explicitly supplied tooltip. Equation edits reject competing sources, and speaker notes must be edited separately from slide properties.
- PPTX getters and queries omit zero rotation and false flips. Table dimensions keep their existing treatment of rows and cells in extensions. Unreadable optional formatting no longer hides the other properties of a table, cell, shape or picture.
- PPTX run formatting refuses ambiguous text positions when a foreign element shadows a text body, paragraph or run. Namespace references on later siblings no longer block edits to an earlier run.
- PPTX group edits reject a hyperlink or tooltip combined with a name, position or size change, including in warning mode. Warnings for skipped cell formatting retain the supplied spelling and order.
- PPTX formatting edits reject competing property blocks, including those hidden by a local namespace binding or a character reference. New typefaces and highlights use the namespace of the selected run properties.
- PPTX formatting edits to autofit, spacing, outlines, highlights, bullets, cell fills, borders and themes preserve vendor attributes, unknown children, embedded extensions and namespace declarations. If a formatting replacement would discard that content or unexpected text, the whole edit is refused. Text replacements replace the target's runs and do not make this guarantee for the replaced XML.
- PPTX formatting replacements accept ordinary gradient and pattern fills and outlines, and picture bullets, including a picture's compression state written with character references.
- PPTX picture replacement changes the displayed image, not an image inside an extension. Replacement text cannot be combined with character, paragraph, text frame, drawing or cell border formatting, including through `Edit::set_text_properties`. Text, paragraph, run, text structure and hyperlink edits are refused before any change when the slide declares a namespace with character references or types a value with `xsi:type`, which Office applications do not write. Formatting applied with `find`, with or without `replace` and including an empty replacement, is refused when a matching run's or field's original text holds comments, processing instructions or other markup; `TextProperties::with_plain_run_markup` requests the same check and is refused on targets other than runs and run spans. Splitting a run for a span repeats only recognized formatting, keeps comments and processing instructions, including nested ones, in the first part only in document order, and is refused when the run holds a non-empty extension list, an extension list with attributes, an identity or other content outside DrawingML; character data sections, empty extension lists, lists holding only comments or extension entries with only a `uri` and no content, picture effects in image fills, named effect containers and relationship references split normally, a leading byte order mark stays in the text, and a span that covers the whole run is formatted without a split. A link lookup for a missing paragraph or run fails promptly. Changing a run's link keeps the click's other attributes and children in their namespaces and declares a relationship prefix where needed, choosing one that is neither bound in scope nor spelled in the click, so readers find the new target and tooltip and qualified values keep their meaning; removing a link whose click holds an extension or other unknown content is refused, a click whose extension list is empty is removed, and removing a link that is already absent leaves the slide unchanged, even when text, comments or elements of other namespaces spell `hlinkClick`. A run's text or formatting and its link set in one command are refused when they would reach different runs. An element of another namespace that shares a property's name is preserved, never edited. Slide compaction keeps namespace declarations as spelled, and hyperlink edits no longer attach to a run inside a paragraph in another namespace. Plain text replacements read only the replaced text and their templates, so a property block in a foreign namespace no longer blocks them, and moved templates keep the namespace of every element and attribute: prefixes whose binding differs at the new position are declared again as spelled in the source, and an edit that would change a namespace is refused. Run formatting no longer checks paragraph properties it does not change. Replacing or clearing paragraph text, including together with formatting, takes its formatting from the first replaced run; text with several lines repeats that run's bookmark link on every line and is refused when the run holds a nonempty extension, an identity or other content that may occur only once. Lines end at line feeds and each drops one trailing carriage return; comments and processing instructions in the templates are kept once; formatting spaced with character references for whitespace repeats; and new paragraphs are refused when their paragraph properties hold an identity. Plain shape text with several lines keeps the template's comments and processing instructions in the first copy only, and is refused when the repeated markup holds an identity or the repeated paragraph, end-of-paragraph or run properties hold an extension with content; a run made for an empty paragraph from its end-of-paragraph properties leaves comments, processing instructions and extension lists with content to the end mark, and is refused when they hold an identity or bind the paragraph's namespace prefix to any namespace other than the paragraph's own, including the other DrawingML namespace; repeating the paragraph's own binding is accepted. Text with several lines also repeats extension entries with only a `uri` and no content. Run edits address runs, fields and line breaks by their position among a paragraph's run-like children. A replacement of one paragraph or run always checks its position, even after formatting on the same shape in one call, a colour replaces a fill that declares its own namespace, and new run properties are ordered among existing children. Legacy and newer formatting properties in one request resolve the same paragraph and run children.
- Apply extended PPTX formatting separately from text and hyperlink replacements. Replacing text or hyperlinks can discard vendor extensions in the replaced XML. Set picture names when inserting pictures.
- PPTX text edits and slide insertion and removal retain patch replay on slides with extension markup and manifests with unused namespace declarations. Root metadata stays available when an optional theme exceeds its XML limits.
- PPTX SmartArt paths keep their original node order when connection numbers contain Unicode whitespace or XML character references. Edits reject ambiguous point identities before changing the diagram.
- PPTX transform flags accept surrounding Unicode whitespace again. Table styles remain writable by name, and their native identifiers stay out of property listings and selector matches.
- Standalone PPTX shape XML preserves escaped namespace declarations. Existing cell colors, alignment and padding keep their original spelling and namespace rules, including errors for invalid RGB values. Reads preserve color display, percentage precision, theme validation and slide ID checks.
- Reapplying a reported PPTX property preserves the original XML, including cell color modifiers, system theme color bindings and earlier edits in the transaction. When the target's text holds a paragraph, run or property block bound to DrawingML through a character reference, a reported run or paragraph value is still written so those elements are not skipped, unless every paragraph read through those bindings already reports it; setting a numbering kind keeps a paragraph's existing scheme of that kind, such as `arabicParenR` for `numbered`, and `ParagraphFormat::keep_numbering_punctuation` requests the same; such declarations elsewhere on the slide keep reapplied values unchanged. SmartArt layout changes match equivalent model IDs and refuse to rebuild incomplete diagrams. Numbered lists retain their punctuation when replacing symbol bullets.
- PPTX picture removal keeps images used by other pictures, including when relationship IDs contain XML character references. Shape formatting reports the first paragraph and first text run, omitting mixed size, color, bold and italic values. Edits preserve language and font whitespace and handle apostrophes in drawing names and alternative text.
- Source-backed DOCX appends check XML publication limits at each item. A malformed later command preserves the first pending edit error.
- RTF pictures decode mixed-case hexadecimal payloads in chunks, including byte pairs split across whitespace and token boundaries.

- Byte-identical DOCX moves succeed under read-only protection. DOCX append and operation limits identify the failing item, and native DOC paragraph replacements preserve literal Windows-1252 text that resembles a byte-order mark.

- Reviewing the removal of a whole DOCX paragraph preserves the following paragraph's style, numbering and alignment. Joining paragraphs that both retain content keeps the first paragraph's formatting.
- DOCX visible text and Markdown no longer emit a tab for each paragraph tab-stop definition; tab characters in runs are kept.
- Corrected the public PPT slide layout values for two columns above a row, blank slides and vertical layouts. PPTX conversion now orders placeholder hints, omits unused layout masters and preserves PowerPoint animation timing.
- Removing a PPTX group child refits its ancestors. Remove the group to delete its last child.
- Frozen panes keep their row and column counts in XLSB edits, when converting between XLSX and XLSB, and when converting XLS to XLSX. XLSB supports transactional cell hyperlinks and exposes PivotTable ranges, sparkline sources and rich-run text.
- Workbook edits check defined-name dependencies, retain references when removing an XLSB print area, and support multi-range print areas. Excel conversions preserve explicitly declared names with reserved prefixes. Showing totals in an XLSX table preserves its last data row.

- DOC and DOCX to ODT writes Word's implied 10pt text size when the document sets no default, instead of leaving LibreOffice's 12pt. PPT to PPTX leaves a footer, date or slide number that a slide switches off out of that slide instead of writing a hidden copy, and the PPT random bars transition reads as `randomBar`, the token PPTX accepts.
- PPTX shape text edits preserve paragraph formatting and soft breaks. Edits to a shape inside alternate content return a typed refusal. Slide reads include compatibility-wrapped transitions, and malformed optional drawing attributes leave other properties readable.
- PPT shape text edits support empty placeholders, remove text actions whose ranges collapse or lie strictly inside the replaced text, and report removal of the PowerPoint 95 copy from dual-format files. Straight lines and straight connectors refuse text edits.
- BIFF8 XLS batches and the CLI can add defined names with sheet-qualified formulas. Hiding an active or first-visible tab moves the workbook view to a visible tab.
- XLS readers report a shared-string table that declares fewer references than entries. Cell edits retain existing string entries and their formatting.
- DOC to DOCX keeps compressed WMF, EMF and PICT pictures, decoding each
  BLIP once within `Limits::max_output_bytes`, the text of comments and
  custom-mark notes, line breaks in text boxes, and headers inherited from
  unconverted sections.
- XLS PivotTable edits return an error if a worksheet lacks its own EOF and an added view
  would be lost.
- An XLS workbook opened from a path is checked against its external-link
  bounds at open, so path and byte opens refuse the same workbooks.
- `litchi-ops` documentation builds without default features and with the
  `encryption` feature alone.
- DOC text edits list each paragraph-formatting page they append under the
  page's first text position, as the format requires.
- DOC list counters skip covered cells in merged ranges and row-end marks.
  Word 6/95 lists numbered down a table resume each column's counter in the
  next row.
- The DOC writer stores a list level's `rgbxchNums` in placeholder order, so a
  level text such as `(%3)` keeps its number.
- Python and command-line suggestions name their own API. An edit of a
  read-only legacy DOC, XLS or PPT file suggests
  `File.export or File.convert_to(FileFormat.Docx)` (or `Xlsx`, `Pptx`) in
  Python and `litchi convert INPUT OUTPUT.docx` on the command line instead
  of the Rust methods; the capability report's follow-up for those files
  names no API.
- Python keeps the suggestion of a `limit_exceeded` error whose bound is
  fixed, such as an XLS reader bound ("save a copy of the workbook with
  fewer of them"), and names `max_input_bytes` or `max_output_bytes` for a
  conversion bound of `File.convert_to` and `File.export`; only a bound that
  a Rust-only option raises still has no suggestion. A conversion whose
  snapshot exceeds `max_input_bytes` reports the conversion input bound.
- Python: `File.__exit__` and `Edit.__exit__` return None and are typed
  `-> None`, so a `return` inside `with litchi_py.open(...)` type-checks
  under mypy and pyright.
- OLE property sets: a `SummaryInformation`, `DocumentSummaryInformation`
  or user-defined section whose FMTID is stored byte-swapped, as Macintosh
  Word 6 writes it, is read as the standard section instead of being
  skipped, so the document's title, author, created and modified dates and
  other summary properties come from the property set itself, recorded as
  `StreamDefect::ByteSwappedFormatIdentifier` in the DOC, XLS and PPT
  tolerance reports; a rewrite stores the FMTID little-endian.
- Group member positions reported in slide coordinates: the unified query
  layer maps a PPT or PPTX group member's `x`, `y`, `width`, `height` (and a
  PPT connector's `length`) from the group's child coordinate space through
  every enclosing group, instead of reporting the raw child anchor. A PPTX
  geometry `set` on a group member maps the slide values back into the
  group, and is refused when the group has a zero-size box on that axis.
  Group rotation and flips are not composed.
- DOC: Word 6.0/95 associated strings (title, subject, keywords, comments,
  author, last author and template) are read instead of dropped, and an
  unreadable table is recorded as `word6::Defect::Table`. The
  `SummaryInformation` property set takes precedence; a field it leaves
  absent or empty, or every field when the file has none, comes from the
  associated strings in `Package::metadata`, views and DOCX conversion.
  When the property-set stream is present but unreadable,
  `Package::metadata` still fails, and `Package::readable_metadata` and
  conversion take the summary fields from the associated strings. The
  comments of a Word 6.0/95 or Word for Windows 2.0 file's associated
  strings become the metadata description.
- DOC: legacy Word table strings decode in the table character set
  (`chseTables`) as LibreOffice maps it: 0x0100 is Mac Roman; 0 is the code
  page of the document language, or Windows-1252 for a language stamp below
  999; another value names a Windows character set. This covers bookmark
  names, revision authors and associated strings in Word 6.0/95, Word for
  Windows 2.0 and Word for Macintosh 4/5 files, and style names and comment
  authors in Word for Windows 2.0 and Word for Macintosh 4/5 files, where
  style names were read as Windows-1252 and bookmark names, comment and
  revision authors in the language code page. Word 6.0/95 style
  names and comment authors stay Windows-1252, as LibreOffice reads them.
- The XLS workbook writer records `Finding::PropertiesNotWritten` when the
  document properties convert but their property-set streams cannot be
  written, instead of leaving them out silently.
- PPT: a group member whose shape atom leaves its child flag unset is read
  as the member it is, recorded as `ShapeDefect::MemberWithoutChildFlag`; the
  external-object list reads past a media record that is neither a media nor
  a path atom, a PowerPoint 9 hyperlink extension naming an undefined
  hyperlink and an OLE object without storage, recorded as the new
  `ExternalObjectDefect`, instead of failing `ole_objects`,
  `external_media` and `hyperlinks` as a whole; the text of a presentation
  without slide text is empty instead of a placeholder sentence, and a slide
  whose text cannot be read fails the presentation's text instead of being
  left out; native group anchors are written in place, so groups converted
  from PPTX keep their position and size; 16-byte client anchors, including
  the frame of a replaced equation, are read and written left, top, right,
  bottom, as PowerPoint writes them and LibreOffice reads them, so the
  shapes PowerPoint anchors that way keep their position.
- PPTX: notes of a slide with many attributes read instead of hitting the
  per-attribute limit; a slide holding a graphic frame of an unmodeled kind,
  an `mc:AlternateContent` shape or an unknown shape element reads its other
  shapes and views, keeping that shape opaque.
- Conversion: PPT animations that do not decode are dropped with a finding
  instead of failing the conversion.
- Capabilities: Save is reported unsupported on the unsigned handle of a
  read-only legacy compound file (PowerPoint 95, Excel 5.0/95 or Word
  6.0/95), whose signature removal would rewrite it.
- The non-simple property-set editor refuses a `CONTENTS` stream that
  would not read back as written and a source `CONTENTS` read with
  content-changing repairs, as the simple editor does, instead of writing
  output that no longer holds the original bytes.
- `SummaryProperties::stage_changes` stages nothing when a replacement is
  refused, instead of leaving the replacements before it staged.
- A DOC or PPT file whose summary-information stream is present but not a
  property set lists `UnreadableSummaryInformation` or
  `UnreadableDocumentSummaryInformation` in its tolerance report, as XLS
  does.
- DOC paragraphs, tables and conversion read revision marks whose author
  index `SttbfRMark` does not hold (with an empty author), character styles
  that carry paragraph SPRMs, and comment stories that begin with a `PAGE`
  field; each repair is recorded in the tolerance report.
- DOCX element views and Markdown read past body-level `bookmarkStart` and
  `bookmarkEnd` markers.
- DOC to DOCX conversion carries text boxes into the DOCX body as flattened
  text, showing field results without field instructions, instead of
  dropping them, and writes custom properties whose values hold line breaks.
- DOC to DOCX conversion writes tabs and line ends in run text as `w:tab`
  and `w:br` instead of literal characters that readers show as spaces.
- RTF: in a body without `\pard`, a paragraph-property splice that restores
  later paragraphs with a `\pard` replay repeats the controls before the
  first text, on both sides of any header table, bookmark, field or other
  group there (and refuses one the reader does not model), a replay never
  repeats document, section or header controls, and the whole-body layout
  rewrite refuses a body whose first text follows paragraph controls it
  would reset.
- Compound files LibreOffice opens no longer fail to open in litchi when one
  stream's own sector chain cycles or points outside the file: the stream is
  recorded as unreadable, reading it fails with a typed error naming it, and
  rewrites that need it are refused. A DOC, XLS or PPT file whose
  summary-information stream is unreadable opens; its metadata query fails,
  typed, naming the stream, instead of returning empty metadata, metadata
  writes are refused, and a conversion succeeds, carries the properties of
  the other stream and records a finding naming the stream and the property
  group dropped. An over-long or
  out-of-range MiniFAT chain that no stream uses and a classic Mac root entry
  name are repaired and recorded; a cyclic MiniFAT is reported as a cycle.
- DOC: a table cell's text leaves out page and section break characters,
  which Word ignores inside a table; one reached the first cell of a table
  that follows a section break.
- DOC to DOCX conversion carries a picture's alternative text into the
  picture's `descr`, and records an Images finding when it cannot be read; a
  floating drawing's anchor inside a text box is reported under Shapes.
- DOC to DOCX conversion writes the current page number special character
  of a header or footer as a PAGE field, as Word displays it, instead of
  dropping it.
- DOC: a body text replacement of a paragraph whose text is a special
  character, such as a symbol or a custom note mark, is refused as
  structural content instead of drawing the new text as that symbol, also
  through `litchi_doc::source_backed` and for an empty paragraph whose mark
  is such a character. An inserted paragraph does not copy that formatting
  from its neighbour's mark.
- DOC: a paragraph takes its properties from its paragraph mark, so a
  fast-saved document whose paragraph text and mark lie in different pieces
  reads the mark's alignment, indents, style and table membership; a
  paragraph the reader joins across a section mark keeps the properties of
  its first part. DOC Markdown now sees list properties carried by the
  paragraph mark, so a document with numbered lists litchi cannot number is
  refused (`unsupported_element`) instead of losing the numbers.
- DOC to Markdown no longer refuses a paragraph whose list format override is
  0, which marks a paragraph outside any list; it converts as a plain
  paragraph.
- DOC: a line height of 0 without the multiple-line flag reads as at least
  0 (single spacing) instead of exactly 0.
- DOC to DOCX conversion gives each style a unique name: a repeated style
  name is numbered, and the conversion report records it.
- RTF: a paragraph-layout set (spacing, indents, keep settings, frames)
  splices the paragraph's own controls and restores what later paragraphs
  inherited, instead of rewriting the body; the rewrite now runs only on
  plain-text or single-paragraph bodies and must read back unchanged.
  Alignment and layout restores copy a `\defpap`, style or right-to-left
  default with a `\pard` replay, treat Cocoa `\qnatural` as an alignment,
  place the control after a section break or the paragraph's own nested
  `\pard`, and also before the paragraph's text when it would follow it.
- PPT: removing the signature of a PowerPoint 95 presentation is refused
  as a read-only edit instead of saving the signed bytes unchanged;
  `ExOleLinkAtom` update modes are read as the `ObjectUpdateEnum` values
  PowerPoint writes (1 always, 3 on call) and every `ExOleObjAtom` subtype
  MS-PPT lists is read, so their embedded objects no longer fail; bytes a
  container's child records skip and children read cut short are reported as
  `RecordFramingDefect`, as at the top level.
- RTF: an alignment set on a paragraph whose alignment later paragraphs
  inherit copies the alignment in effect to the next paragraph instead of
  rewriting the body, so untouched paragraphs keep their properties;
  alignment-only sets no longer fall back to the whole-body layout rewrite,
  and refuse right-to-left or style-aligned inheritors without an alignment
  control.
- RTF: a text set on several paragraphs, an alignment set, or a text and
  alignment set splices each paragraph's own source segment, so producer
  bodies that write `\pard\plain` before every paragraph accept it and
  untouched paragraphs keep their bytes and paragraph properties; a new
  `\info` group in a header without tables goes before the first `\pard`,
  `\plain` or `\sectd`.
- PPT edits of dual-format presentations are refused with `Error::DualFormat`
  on every write path, document-property sets included; a file holding only
  a `PP40` stream is named PowerPoint 4.0 instead of an unrecognized file; a
  top-level record length that overruns the document stream is read as a
  framing overrun instead of failing the open with a source limit. The skip
  ends only at a record that fits the stream, and every skip and every
  top-level record read cut short is reported (`RecordFramingDefect`).
  PowerPoint 95 text its code page cannot decode reads as U+FFFD and is
  reported (`PowerPoint95Defect::MalformedText`).
- Legacy `.xls` files with common real-world metadata deviations (web
  publishing, page breaks, views, selections, panes, scenarios, protection,
  sheet identifiers, hyperlinks, cached formula strings) now open. Each value
  substitution is listed in the workbook's tolerance report; record layouts
  that Excel writes and the reader previously misread are read without one.
  Excel 5.0/95 workbooks are refused as an unsupported format instead of a
  corrupt file.
- The `.xls` WebPub writer now emits the pad byte [MS-XLS] 2.5.278 requires
  after each string whose option byte and characters have an odd length.
  WebPub records that earlier versions wrote without it still read exactly,
  recorded as `WorkbookDefect::WebPubStringPadding`.
- An `.xls` HeaderFooter record keyed to a custom view (a nonzero
  `guidSView`) is no longer read as the sheet's own header and footer.
- DOC text edits give the text they write the paragraph properties of the
  paragraph it joins, so LibreOffice keeps the paragraph, list and table
  structure of an edited file.
- DOC files whose FIB pairs a Word pointer count with a `cswNew` or `nFibNew`
  value MS-DOC does not list are no longer reported as protected: protection
  is read from the DOP and the range-protection tables.
- RTF: an `\info` group created by `File::set("/metadata", ..)` goes after
  every header table, a paragraph text set never writes into a run that a
  hidden character or paragraph style hides, and `\hsv` whitespace over its
  limit is a typed limit error.
- RTF: a paragraph text set splices only that paragraph, so untouched
  paragraphs keep their source bytes; the whole-body rewrite refuses bodies
  with formatting controls it would drop (a `\v0` undoing a hidden style lost
  its effect). Fixed RTF reader bounds no longer suggest raising open options.
- Compound files litchi writes pad their directory with unused entries that
  carry `NOSTREAM` sibling and child IDs, and a storage or stream deleted and
  created again in an edited file no longer keeps the old entry's class ID,
  state bits or timestamps.
- RTF opens Word producer syntax it refused (starred `\pn`, per-section
  `\pnseclvl`, fields in legacy text boxes, out-of-range parameters and more)
  as recorded `ToleranceReport` repairs, and reads grouped `\info` statistics
  and starred `\info` text.
- Compound files whose final sector is short now open.
- DOC files open when a style names a missing base or next style, a fixed
  slot carries another style identifier, or a style record's formatting sets
  are miscounted, cut short, oddly padded or followed by extra bytes; each
  repair is recorded in the tolerance report.
- DOC body edits no longer fail on the saved selection: Word's 44-byte window
  state record is read, an invalid selection reads as absent and is reset once
  text moves, and a valid one follows the edit like a cursor. Edits also open
  past a stale table-character cache, a malformed modeled CP table and
  paragraphs without a full style index, and fast-saved piece tables are
  refused as unsupported content instead of a corrupt file.
- Compound files whose FAT sectors are not marked `FATSECT`, or that carry
  sectors past the end of the FAT, now open, with each repair recorded.
  Edits of files whose directory entries hold a stream CLSID or a storage
  allocation no longer fail, and metadata and object edits keep empty and
  nested storages and their class IDs and timestamps instead of failing with
  "CFB storage path ... does not exist".
- A damaged compound file whose directory names a DOC, XLS or PPT host stream
  is reported as a corrupt file of that format, not as an unrecognized file.
- Setting a DOC, XLS or PPT metadata property no longer fails over unrelated
  property-set values producers write (thumbnails in other clipboard formats,
  `VT_LPWSTR` under a byte code page, missing code pages, nonnumeric revision
  numbers, `TRUE` PIDDSI flags): they are kept as read. All-zero and
  section-less streams, short section sizes and a PID 0 that is not a
  dictionary are read and recorded, and an unreadable metadata stream no
  longer fails a document open.
- Pictures referenced several times in a DOC file are extracted once.
- XLSX → XLS conversion retains anonymous comment text and cell coordinates.
  BIFF requires a non-empty author, so it writes one neutral space and reports
  `CommentAuthorNormalized` instead of dropping the note. `ConversionOnLoss::Fail`
  refuses this degraded conversion.
- DOC/DOCX conversion preserves per-section header and footer ownership,
  including inherited stories, header/footer tables and merged cells, and
  native inline or floating header/footer pictures. Body table-cell inline
  picture placement is retained. Payload bytes remain unchanged when the target
  accepts the source encoding. Floating body table-cell anchors may be
  approximated and reported. Native PNG/JPEG pictures remain interoperable.
  Floating DOC images now display in supported consumers. In supported native
  paths, Litchi preserves WMF payload bytes and geometry. External renderers
  may display those bytes differently.
- DOC writing stores oversized paragraph and table-row formatting through an
  indirect Data-stream property path when direct paragraph properties are too
  large.
- DOC → DOCX conversion forwards caller-selected
  `ConversionLimits::max_xml_attributes` to XML publication. Exceeding that
  ceiling returns `limit_exceeded` before publication.
- Legacy PPT output preserves ordered master-owned pictures in the shared
  native picture store, including validated BMP/DIB, PNG and JPEG data. Picture
  children inside supported slide groups retain their group placement. Supported
  animation targets on top-level emitted slide shapes are bound to those shapes.
  Other master groups and unsupported animation forms stay scoped to the
  conversion fidelity report.
- XLSX → XLSB → XLS conversion preserves supported worksheet formatting,
  column spans and print settings through the intermediate XLSB. Unsupported
  style subproperties and unmodeled print details remain fidelity findings.
- DOC section page-setup edits preserve existing column geometry when the
  column count is unchanged. Real count changes still write valid layout data.
- ODF text extraction preserves XML entities and character references (#33).
- ODF note citations and note bodies stay out of running text while surrounding
  text is preserved (#34).
- ODP speaker notes are exposed as slide notes instead of running text (#35).
- XLS eager and source-backed text projections enforce cumulative work and
  output limits while preserving path and in-memory text termination behavior.
- Caller-imposed RTF builder source limits surface through unified errors as
  `limit_exceeded` with the native cause retained.
- Numbers imports refresh dependents beside unchanged formulas and report
  limits reached during calculation or reopening. Formula rewrites account
  for new dependency tiles, range references and nesting, and preserve the
  order of cell and range tile references.
- Pages checks note placement before editing and counts intermediate note
  snapshots toward the transaction byte limit.
- Pages table queries report a corrupt table catalog consistently with the
  table view, while unrelated readable charts remain queryable.
- Office XML readers preserve predefined and numeric character references in
  OPC text extraction, DOCX font and source-backed text readers, XLSX
  query-table extension nodes, PPTX modern comments, and signature XML.

### Security

- Updated `serde_json` and the Calamine benchmark reader to fix vulnerabilities in JSON and spreadsheet parsing, and reduced unused dependency features.
- Passwords never pass through `OpenOptions`: an encrypted file stays
  `File::Locked` until `Locked::unlock`, and signed content cannot change
  without an explicit `unsign()`.
- Every reader is bounded by configurable limits (input size, archive
  expansion, ZIP members, relationship traversal, nesting depth, image
  decoding); exceeding one fails with `limit_exceeded`.
- Macros, ActiveX controls, OLE objects, DDE and external links, scripts and
  database connections are never executed or fetched.
- iWork package directories reject symbolic links and special files, and a
  source that changes while it is read is refused.
- XML attribute parsing avoids quadratic duplicate checks on hostile tags.

## [0.0.1] - 2025-10-19

### Added

- First release: reading DOC, DOCX, XLS, XLSX, XLSB, PPT, PPTX, ODT, ODS, ODP,
  Pages, Numbers and Keynote files with automatic format detection, converting
  MathType and Office Math equations to LaTeX, converting EMF, WMF and PICT
  pictures to raster images, and converting documents and presentations to
  Markdown.

[Keep a Changelog]: https://keepachangelog.com/en/1.1.0/
[Semantic Versioning]: https://semver.org/spec/v2.0.0.html
[Unreleased]: https://github.com/DevExzh/litchi/compare/928bf5e6c7accab381b4f13ebabb6e7155a5dd05...HEAD
[0.0.1]: https://github.com/DevExzh/litchi/tree/928bf5e6c7accab381b4f13ebabb6e7155a5dd05
