# Keynote

The visible presentation and its theme both use slide nodes (type 4) and
slides (type 5). Start with the document's show, then follow the slide tree.
Enumerating the type-5 messages also returns the layouts. A one-slide
presentation can easily have fifteen such messages.

## Finding a slide

1. Resolve `KN.DocumentArchive#2` in object 1 to the show (type 2).
2. Enter the embedded `KN.ShowArchive#3`. Follow the references at
   `KN.SlideTreeArchive#2` in their stored order.
3. Read the node for skip, hierarchy and preview state. Resolve
   `KN.SlideNodeArchive#2` to the live slide.
4. Resolve the slide's tag 17 to its layout. Get the layout's name
   from tag 10 of that slide. The node's template UUID is a separate
   identifier.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.DocumentArchive#2` | `show` | Native | Reference to the presentation's show. |
| `KN.DocumentArchive#3` | `super` | Native | Embedded common document state. |
| `KN.DocumentArchive#4` | `tables_custom_format_list` | Layout | Document-level custom number formats used by tables. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.ShowArchive#1` | `uiState` | Layout | Saved interface state. |
| `KN.ShowArchive#2` | `theme` | Native | Theme reference (10), including the gallery of slide layouts. |
| `KN.ShowArchive#3` | `slideTree` | Native | Embedded navigator structure. Use it to enumerate the presentation. |
| `KN.ShowArchive#4` | `size` | Native | Canvas dimensions in points as two 32-bit floats, width then height by tag. |
| `KN.ShowArchive#5` | `stylesheet` | Native | Presentation stylesheet (401). |
| `KN.ShowArchive#6` | `slideNumbersVisible` | Layout | Optional show-wide slide number flag. It can be absent even with numbers visible. |
| `KN.ShowArchive#7` | `recording` | Layout | Reference to a recorded presentation. |
| `KN.ShowArchive#8` | `loop_presentation` | Native | Enables restarting the show at its end. |
| `KN.ShowArchive#9` | `mode` | Native | Playback mode. 0 is normal, 1 is automatic and 2 advances through links only. |
| `KN.ShowArchive#10` | `autoplay_transition_delay` | Native | Default autoplay transition delay in seconds, as a double. |
| `KN.ShowArchive#11` | `autoplay_build_delay` | Native | Default autoplay build delay in seconds, as a double. |
| `KN.ShowArchive#15` | `idle_timer_active` | Native | Enables idle restart. It is independent of looping at the end. |
| `KN.ShowArchive#16` | `idle_timer_delay` | Native | Idle restart interval in seconds. A 42-minute setting stores 2520. |
| `KN.ShowArchive#17` | `soundtrack` | Native | Soundtrack object (21). The reference can exist without any audio tracks. |
| `KN.ShowArchive#18` | `automatically_plays_upon_open` | Native | Starts playback on open when true. |
| `KN.ShowArchive#19` | `slideList` | Layout | Alternate reference to a slide list. Resolve its type separately from the embedded tree. |

A custom presentation size of 1234 by 777 occupies the following
ten bytes inside the size message.

```text
0d 00 40 9a 44  15 00 40 42 44
```

The keys `0d` and `15` denote tags 1 and 2 with wire type 5.
The outer tag 4 uses a length-delimited field. Do not derive canvas size
from the embedded preview image.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.SlideTreeArchive#1` | `rootSlideNode` | Layout | Optional root node for a hierarchical navigator. |
| `KN.SlideTreeArchive#2` | `slides` | Native | Ordered slide-node references. A skipped slide still occupies its position. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.SlideNodeArchive#1` | `children` | Layout | Child nodes for a nested group. |
| `KN.SlideNodeArchive#2` | `slide` | Native | Reference to the slide content (5). |
| `KN.SlideNodeArchive#3` | `database_thumbnail` | Layout | Earlier thumbnail object reference. |
| `KN.SlideNodeArchive#4` | `isSkipped` | Native | Skip during playback when true. Keep the slide in navigator order. |
| `KN.SlideNodeArchive#5` | `isCollapsed` | Layout | Collapsed hierarchy in the navigator. |
| `KN.SlideNodeArchive#6` | `hasBuilds` | Native | Summary of whether the slide has builds. |
| `KN.SlideNodeArchive#7` | `hasTransition` | Native | Active transition flag. A transition payload can exist even when false. |
| `KN.SlideNodeArchive#8` | `hasNote` | Native | Summary of whether the slide has notes. Resolve the note to get the text. |
| `KN.SlideNodeArchive#9` | `database_thumbnails` | Layout | Earlier collection of thumbnail objects. |
| `KN.SlideNodeArchive#10` | `thumbnailSizes` | Native | Thumbnail dimensions. A 267 by 200 preview can accompany a 1024 by 768 show. |
| `KN.SlideNodeArchive#11` | `uniqueIdentifier` | Layout | Textual node identity. |
| `KN.SlideNodeArchive#12` | `copyFromSlideIdentifier` | Layout | Identifier of the source slide when copied. |
| `KN.SlideNodeArchive#13` | `slideSpecificHyperlinkCount` | Layout | Stored count of links to specific slides. |
| `KN.SlideNodeArchive#14` | `thumbnailsAreDirty` | Native | Dirty flag for the cached thumbnail images. |
| `KN.SlideNodeArchive#15` | `build_event_count` | Native | Cached count of build events. |
| `KN.SlideNodeArchive#16` | `thumbnails` | Native | Thumbnail data references. Resolve them in the package data inventory. |
| `KN.SlideNodeArchive#17` | `isCollapsedInOutlineView` | Layout | Collapse state for the outline view. |
| `KN.SlideNodeArchive#18` | `isSlideNumberVisible` | Native | Per-node slide number visibility. It changes with the placeholder memberships. |
| `KN.SlideNodeArchive#19` | `hasBodyInOutlineView` | Layout | Presence of body content in the outline. |
| `KN.SlideNodeArchive#20` | `has_explicit_builds` | Native | Cached flag for explicit builds. |
| `KN.SlideNodeArchive#21` | `depth` | Native | Navigator depth. Top-level slides in the flat tree can have depth 1. |
| `KN.SlideNodeArchive#22` | `build_event_count_is_up_to_date` | Layout | Freshness of the cached build event count. |
| `KN.SlideNodeArchive#23` | `has_explicit_builds_is_up_to_date` | Layout | Freshness of the explicit-build flag. |
| `KN.SlideNodeArchive#24` | `slideSpecificHyperlinkMap` | Layout | Associations between target slide IDs and the source of each link. |
| `KN.SlideNodeArchive#25` | `digests_for_datas_needing_download_for_thumbnail` | Layout | Digests of data still needed to produce a thumbnail. |
| `KN.SlideNodeArchive#26` | `build_event_count_cache_version` | Native | Version of the build event count cache. |
| `KN.SlideNodeArchive#27` | `has_explicit_builds_cache_version` | Native | Version of the explicit-build cache. |
| `KN.SlideNodeArchive#28` | `background_is_no_fill_or_color_fill_with_alpha` | Native | Summary flag for an absent or translucent solid background fill. |
| `KN.SlideNodeArchive#29` | `template_slide_id` | Native | Template slide UUID carried by the node. |
| `KN.SlideNodeArchive#30` | `live_video_source_ids` | Layout | Live video source UUIDs used on the slide. |
| `KN.SlideNodeArchive#31` | `live_video_source_usage_entries` | Layout | Details of the slide's live video source usage. |

### Copies, skipped slides and deletion

Follow the ordered node references to identify each occurrence in a
presentation. In a Keynote 14.4 duplicate, the new node points to a new
live slide. The two nodes share `template_slide_id`, and both can omit
`uniqueIdentifier` and `copyFromSlideIdentifier`. Neither the template
UUID nor the title uniquely identifies an occurrence.

The duplicate has its own title, body and number placeholders, presenter
note, text storage, custom shapes, table drawable and table model.
Its table retains the formulas, results and formats. Deleting the copy
can retire those objects while the original slide still uses its layout.
Follow incoming references before dropping any shared object.

Setting `isSkipped` changes field 4 of the node. With slide numbers
enabled, the number placeholder and its visibility setting remain in
the file. The skipped slide can have a scripting slide number of −1
while occupying an ordinary position in the navigator. Recompute
playback numbering separately from the stored order.

## Layouts, content and layering

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.ThemeArchive#1` | `super` | Native | Embedded shared theme attributes. |
| `KN.ThemeArchive#2` | `templates` | Native | Gallery of layout nodes (4). Each node links a slide with layout content. |
| `KN.ThemeArchive#3` | `uuid` | Native | Theme UUID string. |
| `KN.ThemeArchive#4` | `classicThemeRecords` | Layout | Links to records for older themes. |
| `KN.ThemeArchive#5` | `default_template_slide_node` | Native | Default layout node. |
| `KN.ThemeArchive#6` | `default_template_slide_node_reference` | Native | Separate reference associated with the default layout node. |
| `KN.ThemeArchive#7` | `default_template_slide_node_is_our_best_guess` | Native | Indicates an inferred default template selection. |
| `KN.ThemeArchive#8` | `custom_effect_timing_curves` | Layout | Custom timing curves defined by the theme. |
| `KN.ThemeArchive#9` | `live_video_source_collection` | Native | Collection of available live video sources (185). |
| `KN.ThemeArchive#10` | `motion_background_style_presets` | Native | Motion background style presets (26). |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.SlideArchive#1` | `style` | Native | Slide style (9). A slide can share this object with its layout. Follow its slide properties for the background. |
| `KN.SlideArchive#2` | `builds` | Native | Build objects (8) applied to drawables. |
| `KN.SlideArchive#3` | `buildChunkArchives` | Layout | Inline build chunks from the older representation. |
| `KN.SlideArchive#4` | `transition` | Native | Transition description. Enter its attributes at tag 2. |
| `KN.SlideArchive#5` | `titlePlaceholder` | Native | Title placeholder (7). Retained when hidden. |
| `KN.SlideArchive#6` | `bodyPlaceholder` | Native | Body placeholder (7). Retained when hidden. |
| `KN.SlideArchive#7` | `owned_drawables` | Native | Owned drawables on this slide, including visible placeholders. |
| `KN.SlideArchive#10` | `name` | Native | Slide or layout name. Layouts such as Title and Blank store their names here. |
| `KN.SlideArchive#11` | `titlePlaceholderGeometry` | Layout | Saved geometry for the title placeholder. |
| `KN.SlideArchive#12` | `titlePlaceholderShapeStyleIndex` | Layout | Index of the title shape style. |
| `KN.SlideArchive#13` | `titlePlaceholderTextStyleIndex` | Layout | Index of the title text style. |
| `KN.SlideArchive#14` | `bodyPlaceholderGeometry` | Layout | Saved geometry for the body placeholder. |
| `KN.SlideArchive#15` | `bodyPlaceholderShapeStyleIndex` | Layout | Index of the body shape style. |
| `KN.SlideArchive#16` | `bodyPlaceholderTextStyleIndex` | Layout | Index of the body text style. |
| `KN.SlideArchive#17` | `template_slide` | Native | Layout slide reference from a live slide. |
| `KN.SlideArchive#18` | `staticGuides` | Layout | Static alignment guides stored directly on the slide. |
| `KN.SlideArchive#19` | `inDocument` | Native | In-document state of the slide. |
| `KN.SlideArchive#20` | `slideNumberPlaceholder` | Native | Slide-number placeholder (7). The reference alone does not imply visibility. |
| `KN.SlideArchive#21` | `slideNumberPlaceholderGeometry` | Layout | Saved geometry of the number placeholder. |
| `KN.SlideArchive#22` | `slideNumberPlaceholderShapeStyleIndex` | Layout | Style index for its shape. |
| `KN.SlideArchive#23` | `slideNumberPlaceholderTextStyleIndex` | Layout | Style index for its text. |
| `KN.SlideArchive#24` | `titleLayoutProperties` | Layout | Text layout overrides for the title. |
| `KN.SlideArchive#25` | `bodyLayoutProperties` | Layout | Text layout overrides for the body. |
| `KN.SlideArchive#26` | `slideNumberLayoutProperties` | Layout | Text layout overrides for the slide number. |
| `KN.SlideArchive#27` | `note` | Native | Presenter note reference (15). Empty notes may still have a storage object. |
| `KN.SlideArchive#28` | `sage_tag_to_info_map` | Native | Maps tags to slide objects. An object can occur here and in the drawable lists. |
| `KN.SlideArchive#29` | `classicStylesheetRecord` | Native | Reference to the older stylesheet record. |
| `KN.SlideArchive#30` | `objectPlaceholder` | Native | Generic object placeholder on a layout. |
| `KN.SlideArchive#31` | `bodyParagraphStyles` | Native | Paragraph styles for body text levels. |
| `KN.SlideArchive#34` | `deprecated_objectPlaceholderVisibleForExport` | Layout | Legacy object-placeholder export visibility flag. |
| `KN.SlideArchive#35` | `bodyListStyles` | Native | List styles for body text levels. |
| `KN.SlideArchive#36` | `userDefinedGuideStorage` | Native | User guide storage (3047), possibly empty. |
| `KN.SlideArchive#37` | `thumbnailTextForTitlePlaceholder` | Native | Cached title string for thumbnail use. |
| `KN.SlideArchive#38` | `thumbnailTextForBodyPlaceholder` | Native | Cached body string for thumbnail use. |
| `KN.SlideArchive#39` | `info_using_object_placeholder_geometry` | Layout | Single object using the geometry of the layout's object placeholder. |
| `KN.SlideArchive#40` | `info_using_object_placeholder_geometry_matches_object_placeholder_geometry` | Layout | Indicates whether that object's geometry still matches its placeholder. |
| `KN.SlideArchive#41` | `slide_objects_layer_with_template` | Native | Controls layering of slide objects with the template. |
| `KN.SlideArchive#42` | `drawables_z_order` | Native | Stacking order of drawables. Follow the references in order for layout. |
| `KN.SlideArchive#43` | `buildChunks` | Native | Ordered references to build chunks (153). |
| `KN.SlideArchive#44` | `infos_using_object_placeholder_geometry` | Native | Objects adopting placeholder geometry. These can include charts or tables. |
| `KN.SlideArchive#45` | `instructional_text_map` | Native | Instructional text associated with objects. An empty embedded map is valid. |

### Reading the background through a layout

In Keynote 14.4 the Title and Blank layouts in Basic White have different
styles, even though both backgrounds appear white. Here are the two
references in the slide payload. Each byte sequence includes the outer
field key, length and nested `TSP.Reference`.

| Layout | Style (tag 1, type 9) | Template slide (tag 17, type 5) |
| --- | --- | --- |
| Title | `0a 04 08 95 c6 4a` → 1221397 | `8a 01 04 08 93 c6 4a` → 1221395 |
| Blank | `0a 04 08 b7 c9 4a` → 1221815 | `8a 01 04 08 b5 c9 4a` → 1221813 |

The template slide's tag 1 refers to the same style as the live slide.
Changing the base layout from Title to Blank selects the second pair.
Hiding the title on a Title slide keeps the first pair. The title's
membership in the drawable lists changes instead. The numbers in this
example are local to one presentation.

```sh
python3 -m tools.iwork decode KN.SlideArchive '0a 04 08 95 c6 4a 8a 01 04 08 93 c6 4a'
```

For these layouts in Basic White, Basic Black and Gradient, the slide
style has its own fill and no parent style. Follow style tag 11, then
tag 1 to the [fill](drawing.md). The first two themes use solid colors.
Gradient uses an **image** (fill tag 3) with scale-to-fit technique 4
and size 2048 by 1536. Its image tag 6 refers to data ID 8. The
[resource locator](media.md) is `gradient/gradient_10x7` and the stored
filename is empty. A theme name alone cannot identify the fill encoding.

The placeholders have their own style chain. In Gradient, the Title
layout's title and body styles, 19427 and 19432, share parent 18955.
To find the parent from a type 2025 text shape style, follow field 1
into the drawing style, then 1 into `TSS.StyleArchive` and 3 to the
parent. Title and body use different vertical alignments, bottom (2)
and top (0), even with a common parent.

## Placeholders and notes

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.PlaceholderArchive#1` | `super` | Native | Embedded shape information. Its owned storage contains the editable text. |
| `KN.PlaceholderArchive#2` | `kind` | Native | Placeholder role. 0 is generic, 1 slide number, 2 title, 3 body and 4 object. |

The slide keeps a role reference even when that placeholder is hidden.
For each role, match the referenced ID against the ownership and stacking
lists. A visible placeholder has one occurrence in each list. A hidden
one is absent from both. A membership in just one of the lists is
inconsistent.

| State | Role tags retained | Members of tags 7 and 42 in a title and body layout |
| --- | --- | --- |
| Title and body visible | 5, 6, 20 | Title and body |
| Hide title | 5, 6, 20 | Body |
| Hide body | 5, 6, 20 | Title |
| Hide both | 5, 6, 20 | Neither list needs to be present |
| Show numbers as well as title and body | 5, 6, 20 | Title, body and slide number |

With numbers enabled across a presentation, both the live slide and
the theme layouts can acquire memberships for their own number
placeholders. The corresponding nodes change tag 18 from false to true.
The show-wide tag 6 can remain absent in both states. A per-slide edit
has a smaller scope. Keep other nodes and their layouts unchanged.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.NoteArchive#1` | `containedStorage` | Native | Reference to presenter-note text storage (2001). |

To read the presenter's notes, follow slide tag 27 to a note, then
note tag 1 to its storage. Join the fragments in `TSWP.StorageArchive#3`.
A valid note object with no text fragments contributes an empty string.
The title and body use independent [text storages](text.md).

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.SlideStyleArchive#1` | `super` | Native | Common style record with identity and inheritance. |
| `KN.SlideStyleArchive#10` | `override_count` | Native | Number of style overrides. A local fill alone gives 1. A fill plus explicit title and body visibility gives 3. |
| `KN.SlideStyleArchive#11` | `slide_properties` | Native | Properties for this slide, including its background. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.SlideStylePropertiesArchive#1` | `fill` | Native | Background fill in the shared drawing format. |
| `KN.SlideStylePropertiesArchive#2` | `transition` | Layout | Transition contributed by the slide style. |
| `KN.SlideStylePropertiesArchive#3` | `transition_null` | Layout | Explicit null transition marker for inheritance. |
| `KN.SlideStylePropertiesArchive#4` | `titlePlaceholderVisibility` | Native | Style-level title visibility override. |
| `KN.SlideStylePropertiesArchive#5` | `bodyPlaceholderVisibility` | Native | Style-level body visibility override. |
| `KN.SlideStylePropertiesArchive#6` | `slideNumberPlaceholderVisibility` | Layout | Style-level number visibility override. |
| `KN.SlideStylePropertiesArchive#7` | `objectPlaceholderVisibility` | Layout | Style-level object placeholder visibility override. |

For example, object 118 of `test-data/iwork/keynote/chart-grid-replaced-native.key`
has count 3. Its field 11 contains a fill at tag 1 and two true values at
tags 4 and 5. A fill can have many nested parameters and still count once.

For animated fills, see [motion backgrounds](motion.md). Distinguish
the theme's preset gallery from the fill selected by the slide style.

## Transitions

The slide carries a transition even when the effect is `none`.
Check node tag 7 and resolve the actual effect. For a timed wipe, the
sequence of embedded fields is `SlideArchive#4`, `TransitionArchive#2`,
`TransitionAttributesArchive#8` and then the animation fields. A duration
of 2.5 seconds and a delay of 1.25 seconds are independent values.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.TransitionArchive#2` | `attributes` | Native | Transition attributes, including the nested animation description. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.TransitionAttributesArchive#1` | `database_animation_type` | Layout | Older representation of the animation type. |
| `KN.TransitionAttributesArchive#2` | `database_effect` | Layout | Older effect identifier. |
| `KN.TransitionAttributesArchive#3` | `database_duration` | Layout | Older duration as a double. |
| `KN.TransitionAttributesArchive#4` | `database_direction` | Layout | Older direction code. |
| `KN.TransitionAttributesArchive#5` | `database_delay` | Layout | Older delay stored as a 32-bit float. |
| `KN.TransitionAttributesArchive#6` | `database_is_automatic` | Layout | Older automatic advance flag. |
| `KN.TransitionAttributesArchive#7` | `database_color` | Layout | Older transition color. |
| `KN.TransitionAttributesArchive#8` | `animationAttributes` | Native | Animation attributes with the current effect, timing and direction. |
| `KN.TransitionAttributesArchive#9` | `custom_twist` | Native | Twist amount. Twist can use the binary32 value nearest 3.3. |
| `KN.TransitionAttributesArchive#10` | `custom_mosaic_size` | Layout | Size parameter for mosaic transitions. |
| `KN.TransitionAttributesArchive#11` | `custom_mosaic_type` | Layout | Mosaic variant selector. |
| `KN.TransitionAttributesArchive#12` | `custom_bounce` | Native | Bounce switch. Cube can store true and Scale can store false. |
| `KN.TransitionAttributesArchive#13` | `custom_magic_move_fade_unmatched_objects` | Native | Fade unmatched objects during Magic Move. A true setting is encoded as `68 01`. |
| `KN.TransitionAttributesArchive#15` | `custom_timing_curve` | Native | Transition timing curve. Magic Move can store 4 for ease in and ease out. |
| `KN.TransitionAttributesArchive#16` | `custom_text_delivery_type` | Native | Text delivery. Magic Move can store 1 to animate by object. |
| `KN.TransitionAttributesArchive#17` | `custom_motion_blur` | Layout | Motion blur switch for compatible effects. |
| `KN.TransitionAttributesArchive#18` | `custom_travel_distance` | Native | Travel distance for Fade and Move. The saved value 1.0 is a binary32 number. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.AnimationAttributesArchive#1` | `animation_type` | Native | Animation class string, for example Transition. |
| `KN.AnimationAttributesArchive#2` | `effect` | Native | Effect identifier. A wipe uses apple:wipe. The default can be none. |
| `KN.AnimationAttributesArchive#3` | `duration` | Native | Effect duration in seconds as a 64-bit float. |
| `KN.AnimationAttributesArchive#4` | `direction` | Layout | Effect-specific direction code. |
| `KN.AnimationAttributesArchive#5` | `delay` | Native | Delay in seconds as a 64-bit float. |
| `KN.AnimationAttributesArchive#6` | `is_automatic` | Native | Automatic start flag. True in a timed automatic transition. |
| `KN.AnimationAttributesArchive#7` | `color` | Native | Effect color. Fade Through Color can carry opaque black here (sRGB, 0, 0, 0, alpha 1). |
| `KN.AnimationAttributesArchive#8` | `custom_effect_timing_curve_1` | Layout | First custom timing path. |
| `KN.AnimationAttributesArchive#9` | `custom_effect_timing_curve_2` | Layout | Second custom timing path. |
| `KN.AnimationAttributesArchive#10` | `custom_effect_timing_curve_3` | Layout | Third custom timing path. |
| `KN.AnimationAttributesArchive#11` | `random_number_seed` | Native | Random seed retained with the animation. |
| `KN.AnimationAttributesArchive#12` | `custom_detail` | Layout | Effect-specific detail parameter. |
| `KN.AnimationAttributesArchive#13` | `custom_effect_timing_curve_theme_name_1` | Layout | First named timing curve from the theme. |
| `KN.AnimationAttributesArchive#14` | `custom_effect_timing_curve_theme_name_2` | Layout | Second named timing curve from the theme. |
| `KN.AnimationAttributesArchive#15` | `custom_effect_timing_curve_theme_name_3` | Layout | Third named timing curve from the theme. |
| `KN.AnimationAttributesArchive#16` | `writing_direction_is_rtl` | Native | Right-to-left writing direction for the animation. |

### Effect parameters

In `KN.TransitionArchive` the animation settings are one level deeper
than the effect-specific parameters. Enter field 2 (attributes), then
field 8 (animation) to read the effect name, duration and automatic
advance settings. Return to the enclosing field 2 to read the controls
in the next table. For example, the key `80 01` is field 16 in *both*
messages. It encodes writing direction inside the animation and text
delivery outside it.

| Effect | Fields of `KN.TransitionAttributesArchive` | Example bytes |
| --- | --- | --- |
| Cube, Flip, Object Flip, Revolving Door | 12, bounce on | `60 01` |
| Object Revolve, Scale | 12, bounce off | `60 00` |
| Magic Move | 13, fade unmatched objects. 15, ease in and out. 16, by object. | `68 01 78 04 80 01 01` |
| Twist | 9, twist amount about 3.3 | `4d 33 33 53 40` |
| Fade and Move | 18, travel distance 1.0 | `95 01 00 00 80 3f` |

These values describe saved settings. Other effect settings and absent
fields are possible. A missing switch does not establish an explicit
false value. To inspect the two field-16 values in a Magic Move record,
decode the full transition body.

```sh
python3 -m tools.iwork decode KN.TransitionArchive '1258424f0a0a5472616e736974696f6e12246170706c653a6d616769632d6d6f76652d696d706c6965642d6d6f74696f6e2d7061746819000000000000fc3f29000000606666e63f30015884caeb860780010068017804800101'
```

### Effect identifiers

Native Keynote 14.4 effect names map to the following case-sensitive strings
in `KN.AnimationAttributesArchive#2`. This table concerns slide transitions.
Object Cube and Cube, for example, have distinct identifiers. Keep an
unrecognized string intact even if a reader has no name for the effect.

The detached stream `slide-transitions.iwa` contains one slide object
per effect. Object 36381 carries Twist. To read the identifier and the
twist amount from their separate levels, inspect the transition field.

```sh
python3 -m tools.iwork inspect test-data/iwork/keynote/slide-transitions.iwa --app keynote --object 36381 --find 'transition#4'
```

| Effect | Identifier |
| --- | --- |
| No Transition Effect | `none` |
| Magic Move | `apple:magic-move-implied-motion-path` |
| Shimmer | `apple:ca-text-shimmer` |
| Sparkle | `apple:ca-text-sparkle` |
| Swing | `apple:ca-swing` |
| Object Cube | `apple:ca-cube` |
| Object Flip | `apple:ca-dissolve-and-flip` |
| Object Pop | `apple:ca-pop` |
| Object Push | `apple:ca-push` |
| Object Revolve | `apple:ca-revolve` |
| Object Zoom | `apple:ca-zoom` |
| Perspective | `apple:ca-isometric` |
| Clothesline | `apple:ClotheslinePush` |
| Confetti | `com.apple.iWork.Keynote.KLNConfetti` |
| Dissolve | `apple:dissolve` |
| Drop | `apple:bounce` |
| Droplet | `apple:droplet` |
| Fade Through Color | `com.apple.iWork.Keynote.BLTFadeThruColor` |
| Grid | `apple:apple-grid` |
| Iris | `apple:wipe-iris` |
| Move In | `apple:slide` |
| Push | `apple:push` |
| Reveal | `apple:reveal` |
| Switch | `apple:FlipThrough` |
| Wipe | `apple:wipe` |
| Blinds | `com.apple.iWork.Keynote.BLTBlinds` |
| Color Planes | `com.apple.iWork.Keynote.KLNColorPlanes` |
| Cube | `apple:3D-cube` |
| Doorway | `apple:doorway` |
| Fall | `apple:fall` |
| Flip | `apple:revolve` |
| Flop | `com.apple.iWork.Keynote.BUKFlop` |
| Mosaic | `com.apple.iWork.Keynote.BLTMosaicFlip` |
| Page Flip | `apple:pageflip` |
| Pivot | `apple:pivot` |
| Reflection | `com.apple.iWork.Keynote.BLTReflection` |
| Revolving Door | `com.apple.iWork.Keynote.BLTRevolvingDoor` |
| Scale | `apple:scale` |
| Swap | `com.apple.iWork.Keynote.KLNSwap` |
| Swoosh | `com.apple.iWork.Keynote.BLTSwoosh` |
| Twirl | `apple:twirl` |
| Twist | `com.apple.iWork.Keynote.BUKTwist` |
| Fade and Move | `apple:fade-and-move` |

Follow the show's slide nodes in presentation order. Master slides also
carry slide archives and can have transitions of their own. In a deck with
these settings, `KN.SlideNodeArchive#7` is true for each named effect and
false for `none`. Even the latter can carry `duration = 1.5` and
`delay = 0.3499999940395355`. A nominal 0.35 second delay can be rounded
to binary32 precision before storage in the binary64 field.

A manual transition may retain a nonzero delay. Consult tag 6 to decide
whether to start it automatically. Tag 4 may be absent even for an effect
such as Wipe. Leave the omitted direction at the effect's default. The
random seed at tag 11 can vary independently of the effect identifier.

## Builds

A build identifies the effect and its target. A build chunk describes
one step during playback. Several steps can share a build. Keep the
chunk order on the slide and the drawable order separate. The build's
object ID, its UUID and the local identifier of a step also have
different roles.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.BuildArchive#1` | `drawable` | Native | Reference to the animated drawable. |
| `KN.BuildArchive#2` | `delivery` | Native | Delivery setting for the build. |
| `KN.BuildArchive#3` | `duration` | Native | Duration value on the build itself. |
| `KN.BuildArchive#4` | `attributes` | Native | Build attributes including the animation descriptor. |
| `KN.BuildArchive#5` | `chunk_id_seed` | Native | Seed used for identifiers of build chunks. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.BuildChunkArchive#1` | `build` | Native | Reference to the build for this step. |
| `KN.BuildChunkArchive#2` | `index` | Layout | Older positional index. |
| `KN.BuildChunkArchive#3` | `delay` | Native | Delay for the step. |
| `KN.BuildChunkArchive#4` | `duration` | Native | Duration for the step. |
| `KN.BuildChunkArchive#5` | `automatic` | Native | Automatic start setting for the step. |
| `KN.BuildChunkArchive#6` | `referent` | Native | Referent flag stored separately from the automatic start flag. |
| `KN.BuildChunkArchive#7` | `build_chunk_identifier` | Native | Compound identity of the step. |
| `KN.BuildChunkArchive#8` | `build_id` | Native | Build UUID associated with the chunk. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.BuildChunkIdentifierArchive#1` | `build_id` | Native | UUID of the owning build. |
| `KN.BuildChunkIdentifierArchive#2` | `build_chunk_id` | Native | Integer identifier local to that build. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.BuildAttributesArchive#1` | `database_animationType` | Layout | Older animation class. |
| `KN.BuildAttributesArchive#2` | `database_effect` | Layout | Older effect selector. |
| `KN.BuildAttributesArchive#3` | `database_direction` | Layout | Older direction setting. |
| `KN.BuildAttributesArchive#4` | `eventTrigger` | Native | Event trigger for the build. |
| `KN.BuildAttributesArchive#5` | `database_delay` | Layout | Older delay value. |
| `KN.BuildAttributesArchive#6` | `delayAutomaticAfter` | Layout | Automatic delay relative to the preceding event's end. |
| `KN.BuildAttributesArchive#7` | `delayAutomaticWith` | Layout | Automatic delay relative to the preceding event's start. |
| `KN.BuildAttributesArchive#8` | `database_duration` | Layout | Older duration value. |
| `KN.BuildAttributesArchive#9` | `action_rotationAngle` | Layout | Rotation angle for an action build. |
| `KN.BuildAttributesArchive#10` | `action_rotationDirection` | Layout | Rotation direction. |
| `KN.BuildAttributesArchive#11` | `action_scaleSize` | Layout | Target size for a scaling action. |
| `KN.BuildAttributesArchive#12` | `action_colorAlpha` | Layout | Target alpha for a color action. |
| `KN.BuildAttributesArchive#13` | `action_acceleration` | Layout | Acceleration model of an action. |
| `KN.BuildAttributesArchive#14` | `curveStyle` | Layout | Motion curve style. |
| `KN.BuildAttributesArchive#15` | `motionPathString` | Layout | Motion path in text form. |
| `KN.BuildAttributesArchive#16` | `database_color` | Layout | Older color field. |
| `KN.BuildAttributesArchive#17` | `ChartRotation3D` | Native | Three-dimensional chart rotation setting. Presence alone does not identify the drawable as a chart. |
| `KN.BuildAttributesArchive#18` | `animationAttributes` | Native | Shared animation attributes. Read the effect string here. |
| `KN.BuildAttributesArchive#19` | `custom_bounce` | Layout | Effect-specific bounce setting. |
| `KN.BuildAttributesArchive#20` | `custom_textDelivery` | Layout | Text delivery unit. |
| `KN.BuildAttributesArchive#21` | `custom_deliveryOption` | Layout | Delivery variant for the selected build. |
| `KN.BuildAttributesArchive#22` | `action_motionPathSource` | Layout | Structured drawing path for a motion action. |
| `KN.BuildAttributesArchive#23` | `custom_action_decay` | Layout | Decay setting for repeated actions. |
| `KN.BuildAttributesArchive#24` | `custom_action_repeatCount` | Layout | Number of repeats. |
| `KN.BuildAttributesArchive#25` | `custom_action_scale` | Layout | Scale setting for an action. |
| `KN.BuildAttributesArchive#26` | `custom_action_jiggleIntensity` | Layout | Intensity for a jiggle effect. |
| `KN.BuildAttributesArchive#27` | `startOffset` | Layout | Offset at the start of the build. |
| `KN.BuildAttributesArchive#28` | `endOffset` | Layout | Offset at the end of the build. |
| `KN.BuildAttributesArchive#29` | `custom_motion_blur` | Layout | Motion blur setting. |
| `KN.BuildAttributesArchive#30` | `custom_include_endpoints` | Layout | Includes the path endpoints in the effect. |
| `KN.BuildAttributesArchive#33` | `custom_shine` | Layout | Shine setting for compatible effects. |
| `KN.BuildAttributesArchive#34` | `custom_scale_amount` | Layout | Amount of scaling. |
| `KN.BuildAttributesArchive#35` | `custom_travel_distance` | Layout | Travel distance parameter. |
| `KN.BuildAttributesArchive#36` | `custom_cursor` | Layout | Cursor option for effects with a cursor. |
| `KN.BuildAttributesArchive#37` | `custom_align_to_path` | Layout | Aligns the target with its motion path. |

## Tables on slides

Follow the live slide's owned objects and stacking order to the table
drawable (6000). It can be physically stored in
`Index/CalculationEngine.iwa`. Resolve its model and the row and column
buckets to get the displayed grid dimensions. See
[Measuring a grid](tables.md#measuring-a-grid) for the case where the
saved frame and grid differ. Use the same
[cell record decoder](cells.md) as for a Numbers sheet.

## Gallery labels, presentation text and selection

Layout authors can assign short tags to drawables and store separate
instructional text. A layout can use `Media` as a tag for an image, or
`Presentation Title` as the prompt associated with a title placeholder.
Follow the entry's object reference, then inspect the object's text and
the slide's visibility and ownership lists when extracting real content.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.SlideArchive.SageTagMapEntry#1` | `tag` | Native | Tag assigned to an object on this slide. |
| `KN.SlideArchive.SageTagMapEntry#2` | `info` | Native | Link to the tagged object. Targets include shapes, images and movies. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.SlideArchive.InstructionalTextMap#1` | `instructional_text_for_infos` | Native | Entries relating prompts to their objects. Empty maps are common. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.SlideArchive.InstructionalTextMap.InstructionalTextMapEntry#1` | `info` | Native | Reference to a placeholder (7) or text shape (2011). |
| `KN.SlideArchive.InstructionalTextMap.InstructionalTextMapEntry#2` | `instructional_text` | Native | Instruction or sample text shown by the template. |

### Editor state

In a saved desktop view, the type 210 bridge can lead to a type 3
`KN.UIStateArchive`. A concrete selection path passes through
types 219, 25 and 24 in that order. The empty initial marker does
not establish a unique message type. Type 25 identifies the active
slide node. Type 24 describes a selection on the editing canvas.
The selection can be empty even when a slide has visible content.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.UIStateArchive#4` | `canvasViewScale` | Native | Canvas scale field. This can hold 9 while the desktop scale at tag 13 is near 0.96. |
| `KN.UIStateArchive#5` | `canvasOffset` | Native | Offset in the saved canvas view. |
| `KN.UIStateArchive#11` | `desktop_ui_layout` | Native | Link to the desktop window layout, type 23. |
| `KN.UIStateArchive#12` | `desktop_slide_view_content_fits_window` | Native | Whether the slide content fits the desktop window automatically. |
| `KN.UIStateArchive#13` | `desktop_canvas_view_scale` | Native | Desktop canvas scale factor. |
| `KN.UIStateArchive#14` | `light_table_zoom_scale` | Native | Zoom factor for the light table. |
| `KN.UIStateArchive#15` | `chart_ui_state` | Native | State of chart editing controls. |
| `KN.UIStateArchive#16` | `show_slide_guides` | Native | Whether slide guides are shown. |
| `KN.UIStateArchive#17` | `show_template_guides` | Native | Whether guides on layout slides are shown. |
| `KN.UIStateArchive#18` | `shows_comments` | Native | Visibility of comments. |
| `KN.UIStateArchive#20` | `shows_ruler` | Native | Whether the ruler is displayed. |
| `KN.UIStateArchive#21` | `desktop_canvas_offset` | Native | Desktop canvas offset. |
| `KN.UIStateArchive#22` | `desktop_navigator_view_width` | Native | Width of the slide navigator. |
| `KN.UIStateArchive#23` | `desktop_outline_view_width` | Native | Width of the outline pane. |
| `KN.UIStateArchive#24` | `desktop_main_content_size` | Native | Main content area size in the desktop editor. |
| `KN.UIStateArchive#25` | `desktop_presenter_notes_view_height` | Native | Presenter notes pane height. A height can be saved while the pane is hidden. |
| `KN.UIStateArchive#26` | `desktop_main_window_origin` | Native | Desktop window origin. |
| `KN.UIStateArchive#27` | `light_table_hides_skipped_slides` | Native | Whether the light table hides skipped slides. The skip flag itself belongs to the slide node. |
| `KN.UIStateArchive#29` | `selection_path` | Native | Ordered selection path in the presentation. |
| `KN.UIStateArchive#31` | `desktop_outline_view_default_fixed` | Native | Desktop outline view default state flag. |
| `KN.UIStateArchive#32` | `desktop_element_list_view_width` | Native | Width of the object list. |
| `KN.UIStateArchive#34` | `shows_mobile_light_table` | Native | Mobile light table visibility. |
| `KN.UIStateArchive#35` | `mobile_light_table_zoom_scale` | Native | Mobile light table zoom factor. |
| `KN.UIStateArchive#36` | `mobile_light_table_hides_skipped_slides` | Native | Whether the mobile light table hides skipped slides. |
| `KN.UIStateArchive#37` | `freehand_drawing_toolkit_state` | Native | Reference to the drawing tools, type 3091. |
| `KN.UIStateArchive#39` | `comments_printing_toggle_enabled` | Native | Availability of the comments printing toggle. |
| `KN.UIStateArchive#40` | `shows_mobile_outline` | Native | Mobile outline visibility. |
| `KN.UIStateArchive#41` | `editing_disabled` | Native | Editing-disabled flag in this view. |
| `KN.UIStateArchive#42` | `desktop_activity_stream_view_width` | Native | Width of the desktop activity stream. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.DesktopUILayoutArchive#1` | `sidebar_visible` | Native | Visibility of the sidebar. |
| `KN.DesktopUILayoutArchive#2` | `sidebar_view_mode` | Native | Sidebar mode. Navigator 0 or outline 1. |
| `KN.DesktopUILayoutArchive#3` | `notes_visible` | Native | Visibility of presenter notes in the editor. |
| `KN.DesktopUILayoutArchive#5` | `light_table_visible` | Native | Whether the light table is shown. |
| `KN.DesktopUILayoutArchive#6` | `inspector_pane_visible` | Native | Visibility of the inspector pane. |
| `KN.DesktopUILayoutArchive#7` | `inspector_pane_view_mode` | Native | Inspector tab. Format 0, Animate 1 and Setup 2. |
| `KN.DesktopUILayoutArchive#8` | `showing_template_slides` | Native | Whether the editor is showing layout slides. |
| `KN.DesktopUILayoutArchive#9` | `inspector_pane_autohidden` | Native | Whether the inspector was hidden automatically. |
| `KN.DesktopUILayoutArchive#10` | `element_list_visible` | Native | Visibility of the object list. |
| `KN.DesktopUILayoutArchive#11` | `activity_stream_visible` | Native | Visibility of the activity stream. |
| `KN.DesktopUILayoutArchive#12` | `activity_stream_was_visible` | Native | Previous activity stream visibility. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.SlideCollectionSelectionArchive#1` | `slide_nodes` | Native | Selected slide nodes of type 4. |
| `KN.SlideCollectionSelectionArchive#2` | `slide_node_to_edit` | Native | Node being edited. Resolve its tag 2 to find the slide itself. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CanvasSelectionArchive#1` | `infos` | Layout | Selected drawable references. |
| `KN.CanvasSelectionArchive#2` | `database_action_ghost_indexes` | Layout | Older indexing of selection overlays for action builds. |
| `KN.CanvasSelectionArchive#3` | `action_ghost_indexes` | Layout | Index set for selected action overlays. |
| `KN.CanvasSelectionArchive#4` | `build_chunks` | Layout | References to selected build chunks. |
| `KN.CanvasSelectionArchive#5` | `non_interactive_infos` | Layout | Non-interactive drawables associated with the selection. |
| `KN.CanvasSelectionArchive#6` | `infos_for_action_ghost_indexes` | Layout | Drawable references corresponding to the selected action overlays. |

## Soundtrack and live video

A blank presentation can already refer to a type 21 soundtrack
with volume 1 and mode 0, with no media. The same presentation can
contain a default live video source called Default Camera. Look for
actual [media references](media.md) or an association with a slide
before reporting embedded content.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.Soundtrack#1` | `volume` | Native | Soundtrack volume. An empty soundtrack can have full volume. |
| `KN.Soundtrack#2` | `mode` | Native | Play once 0, loop 1 or do not play 2. |
| `KN.Soundtrack#3` | `movie_media` | Layout | Media data references in playback order. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.LiveVideoSourceCollection#1` | `sources` | Layout | Individual live video source references. |
| `KN.LiveVideoSourceCollection#2` | `default_source` | Native | Link to the default source, type 184. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.LiveVideoSource#1` | `name` | Native | Display name of the capture source. |
| `KN.LiveVideoSource#2` | `capture_device_description` | Layout | Description of a capture device. |
| `KN.LiveVideoSource#3` | `collaboration_command_usage_state` | Native | Collaboration bookkeeping for the source. |
| `KN.LiveVideoSource#4` | `poster_image_data` | Layout | Data reference to a poster image. |
| `KN.LiveVideoSource#5` | `symbol_abbreviation_text` | Layout | Abbreviation for the source's symbol. |
| `KN.LiveVideoSource#6` | `symbol_image_identifier` | Native | Symbol image identifier, zero in the default camera example. |
| `KN.LiveVideoSource#7` | `symbol_tint_color_identifier` | Native | Tint identifier for the symbol. |
| `KN.LiveVideoSource#8` | `is_default_source` | Native | Default source flag. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.LiveVideoSourceCollaborationCommandUsageState#1` | `single_collaboration_command_usage_token` | Layout | Identity of an individual collaboration command usage token. |
| `KN.LiveVideoSourceCollaborationCommandUsageState#2` | `has_multiple_collaboration_command_usage_tokens` | Native | Whether more than one token is associated with this source. |
