# Common documents and themes

The applications share several layers of the object graph. Open an
embedded message at the indicated field, then follow a reference only
when a field contains a `TSP.Reference`. This distinction matters
when an object ID has the same numeric value as an archive type.

| App | Document root | Embedded common document | Theme reference | Theme type |
| --- | --- | --- | --- | --- |
| Pages | 10000 | `TP.DocumentArchive#15` | `TP.DocumentArchive#6` | 10001 |
| Numbers | 1 | `TN.DocumentArchive#8` | `TN.DocumentArchive#6` | 12009 |
| Keynote | 1 | `KN.DocumentArchive#3` | `KN.ShowArchive#2` | 10 |

The theme belongs to the show in Keynote. Follow the document's
tag 2 to the show first. In all three applications the common
document is a `TSA.DocumentArchive` whose tag 1 embeds a
`TSK.DocumentArchive`.

## Shared document

A template identifier can include a collection, theme name and format.
For example, `Application/21_BasicWhite/Wide` identifies a wide
Keynote presentation, while a blank Pages document and a blank Numbers
workbook can both carry `Application/Blank/Traditional`. Use the
actual document root to identify the file family.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.DocumentArchive#1` | `super` | Native | Embedded document settings shared with other iWork applications. |
| `TSA.DocumentArchive#2` | `text_preset_display_items` | Layout | Items controlling the presentation of text presets. |
| `TSA.DocumentArchive#3` | `document_language` | Native | Document language. A value such as en can coexist with the locale en_US. |
| `TSA.DocumentArchive#4` | `calculation_engine` | Native | Calculation engine reference (4000) used by tables, charts and other formula owners. |
| `TSA.DocumentArchive#5` | `view_state` | Native | Bridge to the application's editor state via type 210. Can be absent. |
| `TSA.DocumentArchive#6` | `function_browser_state` | Native | Formula browser state reference (601). |
| `TSA.DocumentArchive#7` | `tables_custom_format_list` | Layout | Earlier table-specific custom format directory. |
| `TSA.DocumentArchive#8` | `needs_media_compatibility_upgrade` | Native | Media compatibility upgrade request. A regular save can record false explicitly. |
| `TSA.DocumentArchive#9` | `template_identifier` | Native | Template identifier. It may describe the starting template even after content has changed. |
| `TSA.DocumentArchive#10` | `shortcut_controller` | Layout | Reference to the shortcut controller. |
| `TSA.DocumentArchive#11` | `annotation_cache_deprecated` | Layout | Earlier annotation cache reference. |
| `TSA.DocumentArchive#12` | `custom_format_list` | Native | Custom format directory (222), including the identities used by table format lists. |
| `TSA.DocumentArchive#13` | `annotation_cache_deprecated_2` | Layout | Additional deprecated annotation cache. |
| `TSA.DocumentArchive#14` | `collaborative_media_compatibility_upgrade_did_fail` | Native | Failure flag for collaborative media upgrades. The saved examples explicitly store false. |
| `TSA.DocumentArchive#15` | `can_use_hevc` | Native | Document HEVC capability flag. An explicit false value does not establish the codec of a particular resource. |
| `TSA.DocumentArchive#16` | `is_content_source` | Native | Content source flag. The saved examples contain explicit false values. The activation rules remain unresolved. |

The locale determines presentation conventions, while individual
formats can contain their own locale or formatting symbols. Keep the
creation locale separate. The [formatting symbols](formats.md) include
the characters used to display decimal and grouping separators.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.DocumentArchive#4` | `locale_identifier` | Native | Locale identifier used by the document, for example en_US. |
| `TSK.DocumentArchive#8` | `activity_log_entries` | Layout | Activity log references. |
| `TSK.DocumentArchive#9` | `creation_locale_identifier` | Native | Locale saved at creation. |
| `TSK.DocumentArchive#10` | `prevent_image_conversion_on_open` | Native | The saved documents explicitly set this flag to prevent conversion of images on open. |
| `TSK.DocumentArchive#11` | `has_floating_locale` | Layout | Floating locale flag. |
| `TSK.DocumentArchive#12` | `has_user_defined_locale` | Native | Whether the locale was explicitly chosen for the document. |
| `TSK.DocumentArchive#14` | `collaboration_operation_history` | Layout | Collaboration history reference. |
| `TSK.DocumentArchive#15` | `should_measure_negatively_tracked_text_correctly` | Native | Text measurement compatibility flag for negative tracking. Both Boolean values occur in Pages. |
| `TSK.DocumentArchive#16` | `use_optimized_text_vertical_alignment` | Native | Optimized vertical alignment flag for text. Both Boolean values occur in Pages. |
| `TSK.DocumentArchive#17` | `formatting_symbols` | Native | Embedded snapshot of formatting symbols. |
| `TSK.DocumentArchive#18` | `should_allow_ligatures_in_minimally_tracked_text` | Native | Ligature compatibility flag for small tracking adjustments. Both Boolean values occur in Pages. |
| `TSK.DocumentArchive#199` | `activity_stream` | Layout | Activity stream reference. |

The [author registry](comments.md) is at field 7 of this same
`TSK.DocumentArchive`.

In the Pages examples, `basic.pages` has all three text compatibility
flags (15, 16 and 18) set to true. `chart-grid-authored-native.pages`,
saved in Pages after creation by Litchi, stores explicit false values
for all three. Preserve the individual settings. Their values alone
do not determine how far a line of text will extend.

### Function browser

One common sequence of recent function numbers is 15, 168, 88, 84,
30, 31 and 62. The corresponding [function names](formulas.md#function-identifiers)
are AVERAGE, SUM, MIN, MAX, COUNT, COUNTA and IF. These can appear
even in a document with no such formulas. To enumerate formulas a
table actually uses, follow its occupied cells and the formula list.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.FunctionBrowserStateArchive#1` | `recent_functions` | Native | Recent function identifiers in browser order. |
| `TSA.FunctionBrowserStateArchive#2` | `back_functions` | Layout | Function identifiers in the back-navigation history. |
| `TSA.FunctionBrowserStateArchive#3` | `forward_functions` | Layout | Function identifiers in the forward-navigation history. |
| `TSA.FunctionBrowserStateArchive#4` | `current_function` | Native | Current browser selection code. An explicit 0 can accompany a nonempty recent list. |

## Stylesheets and theme extensions

Each application's theme starts with an embedded `TSS.ThemeArchive`.
Several preset families are protobuf extensions. Dispatch on the pair
of enclosing message and extension number. For example, tag 110 of
this message introduces text presets, whose own tag 8 contains a list
of drop-cap style references.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.ThemeArchive#1` | `super` | Native | Common theme fields embedded in the Pages theme. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.ThemeArchive#1` | `legacy_stylesheet` | Layout | Compatibility stylesheet reference. |
| `TSS.ThemeArchive#3` | `theme_identifier` | Native | Theme identifier. Examples include Blank and 21_BasicWhite. |
| `TSS.ThemeArchive#4` | `document_stylesheet` | Native | Reference to the document stylesheet, type 401. |
| `TSS.ThemeArchive#5` | `old_uuids_for_preset_replacements` | Layout | Original preset identities when presets have been replaced. |
| `TSS.ThemeArchive#6` | `new_uuids_for_preset_replacements` | Layout | Replacement preset identities corresponding to the original identities. |
| `TSS.ThemeArchive#10` | `color_presets` | Native | Ordered color choices. The Basic White example has 30 colors. |
| `TSS.ThemeArchive#100` | `extension` | Native | Drawing presets. Fill and shadow values are embedded and style records use references. |
| `TSS.ThemeArchive#110` | `extension` | Native | Text style presets, including lists and drop caps. |
| `TSS.ThemeArchive#120` | `extension` | Native | Chart preset extension. Each entry points to a chart preset (5020). |
| `TSS.ThemeArchive#200` | `extension` | Native | Table style preset extension. Its references lead to type 6008. |
| `TSS.ThemeArchive#210` | `extension` | Native | Application presets for captions and imported SVG drawings. |

In `basic.key`, the theme's text presets include six drop caps.
The first references object 2651691, type 10024. Its embedded
`TSS.StyleArchive` has identifier `dropcap-style-0` and points
to stylesheet 2652388 through tag 5. The theme points to the same
stylesheet through tag 4. The payload supplies this reference even
when the message header does not list the tag-5 edge. A graph
constructed exclusively from archive headers misses it.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ThemePresetsArchive#1` | `gradient_fill_presets` | Native | Embedded gradient fills. |
| `TSD.ThemePresetsArchive#2` | `image_fill_presets` | Native | Embedded image fills. |
| `TSD.ThemePresetsArchive#3` | `shadow_presets` | Native | Embedded shadows. |
| `TSD.ThemePresetsArchive#4` | `line_style_presets` | Native | Line style references (2025). |
| `TSD.ThemePresetsArchive#5` | `shape_style_presets` | Native | Shape style references (2025). |
| `TSD.ThemePresetsArchive#6` | `textbox_style_presets` | Native | Text box shape style references (2025). |
| `TSD.ThemePresetsArchive#7` | `image_style_presets` | Native | Image media style references (3016). |
| `TSD.ThemePresetsArchive#8` | `movie_style_presets` | Native | Movie media style references (3016). |
| `TSD.ThemePresetsArchive#9` | `drawing_line_style_presets` | Native | Line style choices for drawing tools (2025). |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ThemePresetsArchive#1` | `list_style_presets` | Native | List styles (2023). |
| `TSWP.ThemePresetsArchive#2` | `text_style_presets` | Layout | Earlier text preset references. |
| `TSWP.ThemePresetsArchive#3` | `imported_text_style_presets` | Layout | Imported text style presets. |
| `TSWP.ThemePresetsArchive#4` | `toc_entry_style_presets` | Native | Table of contents entry styles (2026). |
| `TSWP.ThemePresetsArchive#5` | `toc_settings_presets` | Native | Table of contents settings (2051). |
| `TSWP.ThemePresetsArchive#6` | `character_style_presets` | Native | Character styles (2021). |
| `TSWP.ThemePresetsArchive#7` | `paragraph_style_presets` | Native | Paragraph styles (2022). |
| `TSWP.ThemePresetsArchive#8` | `dropcap_style_presets` | Native | Drop-cap styles (10024). |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.ThemePresetsArchive#1` | `caption_style_presets` | Native | Caption paragraph styles (2022). |
| `TSA.ThemePresetsArchive#2` | `svg_import_style_presets` | Native | Shape styles for SVG imports (2025). |

See [text styles](text.md), [drawing styles](drawing.md),
[table styles](table-styles.md) and [charts](charts.md) for the
records referenced by these galleries.

## Saved drawing tools

A document can contain drawing or annotation tool settings without any
user-created strokes. In `basic.key`, for example, type 3091 stores
the active tool code 0. The pen, pencil and crayon widths are 7, 2
and 9, with opacity 1, 0.5 and 1 respectively. The eraser width is
16 and the erase-whole-objects flag is false. These are settings for
the editor. The stroke on an existing object is part of its own style.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.FreehandDrawingToolkitUIState#1` | `current_color` | Native | Current color with its color-space identifier. |
| `TSD.FreehandDrawingToolkitUIState#2` | `most_recent_restorable_tool_type` | Native | Restorable tool. Pen 0, pencil 1, crayon 2, fill 3, eraser 4 and marquee selection 5. |
| `TSD.FreehandDrawingToolkitUIState#3` | `pen_tool_opacity` | Native | Pen opacity. |
| `TSD.FreehandDrawingToolkitUIState#4` | `pen_tool_unscaled_width` | Native | Unscaled pen width. |
| `TSD.FreehandDrawingToolkitUIState#5` | `pencil_tool_opacity` | Native | Pencil opacity. |
| `TSD.FreehandDrawingToolkitUIState#6` | `pencil_tool_unscaled_width` | Native | Unscaled pencil width. |
| `TSD.FreehandDrawingToolkitUIState#7` | `crayon_tool_opacity` | Native | Crayon opacity. |
| `TSD.FreehandDrawingToolkitUIState#8` | `crayon_tool_unscaled_width` | Native | Unscaled crayon width. |
| `TSD.FreehandDrawingToolkitUIState#9` | `fill_tool_opacity` | Native | Opacity for the fill tool. |
| `TSD.FreehandDrawingToolkitUIState#10` | `eraser_tool_scaled_width` | Native | Eraser width in scaled units. |
| `TSD.FreehandDrawingToolkitUIState#11` | `eraser_tool_erases_whole_objects` | Native | Whether the eraser removes whole objects. |
| `TSD.FreehandDrawingToolkitUIState#12` | `pen_tool_color` | Native | Pen color. |
| `TSD.FreehandDrawingToolkitUIState#13` | `pencil_tool_color` | Native | Pencil color. |
| `TSD.FreehandDrawingToolkitUIState#14` | `crayon_tool_color` | Native | Crayon color. |
| `TSD.FreehandDrawingToolkitUIState#15` | `fill_tool_color` | Native | Fill color. |

In Pages, editor tag 41 can also reference a separate type 258
annotation tool state. Its tool numbering is local to that message.
For example, code 1 means highlighter here and pencil in the
freehand drawing state.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.PencilAnnotationUIState#1` | `current_tool_type` | Native | Selected annotation tool. Pen 0 or highlighter 1. |
| `TSK.PencilAnnotationUIState#2` | `pen_tool_color` | Native | Annotation pen color. |
| `TSK.PencilAnnotationUIState#3` | `pen_tool_opacity` | Native | Annotation pen opacity. |
| `TSK.PencilAnnotationUIState#4` | `pen_tool_width` | Native | Annotation pen width. |
| `TSK.PencilAnnotationUIState#5` | `highlighter_tool_color` | Native | Highlighter color. |
| `TSK.PencilAnnotationUIState#6` | `highlighter_tool_opacity` | Native | Highlighter opacity. |
| `TSK.PencilAnnotationUIState#7` | `highlighter_tool_width` | Native | Highlighter width. |
