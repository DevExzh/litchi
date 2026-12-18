# Drawing objects and their appearance

Follow an object from the document, slide or sheet that owns it.
A type 2011 shape contains a `TSWP.ShapeInfoArchive`. Its tag 1
contains a `TSD.ShapeArchive`. That message's tag 1 in turn contains
the common `TSD.DrawableArchive`. An image needs only one step from
`TSD.ImageArchive#1` to the same drawable. No object lookup is needed
for any of these embedded messages.

## Placement

A Keynote text box requested at (100, 120) with size 300 × 60 and
rotation 15° can serialize as (100, 150), size 300 × 0 and angle 15.
The path in this case has a natural size of approximately 300 × 45.104.
A second box requested at (160, 220), size 240 × 50, stores (160, 245)
and 240 × 0. In both cases the stored vertical center is unchanged.
A zero height here still allows visible text. Interpret auto-sizing,
text layout, clipping and table dimensions before deriving visible bounds.

### Rotated page objects

For an ordinary floating shape in Pages 14.4, the origin is at the
upper left of the page and Y increases downwards. Position and size
describe the unrotated frame in points. Rotate around its center. A
positive angle turns the rightward direction toward the top of the page.
With `a` in radians and `(u, v)` measured from the center, the rotated
offset is

```text
x = u cos(a) + v sin(a)
y = v cos(a) - u sin(a)
```

Convert the stored degree value to radians before using these equations.
In `test-data/iwork/pages/floating-text.pages` the labeled shape at
(345, 180) is 180 × 100 points with a 30° angle. Its center is (435, 230).
The enclosing rectangle after rotation runs from (332.058, 141.699)
to (537.942, 318.301). A rounded position of (332, 142) in the app
describes that enclosing rectangle.

### Straight lines

The third object on the same page, 1732679, has an unrotated position of
(112.22045, 424), a width of 285.55911 and a height of zero. The path has a
move to (0, 0) followed by a line to (141.42136, 0). Its natural size is
285.55911 × 0. The last point of the path is in local coordinates and
can differ from the length. Both path flips are false.

For a horizontal local path of length `w` centered at `(cx, cy)`,
the half-vector after rotation is `(w cos(a) / 2, -w sin(a) / 2)`.
Subtract it from the center to get the start and add it to get the end.
The saved angle near 30° gives endpoints (131.349, 495.390) and
(378.651, 352.610). A horizontal path flip interchanges the ends.
To recover the angle from the directed segment before a flip, convert
`atan2(start_y - end_y, end_x - start_x)` to degrees and reduce
modulo 360. Allow for binary32 roundoff near multiples of 90°.

The same convention applies on Numbers sheets. For the first two
lines below the unrotated length is `sqrt(160² + 92²)`, approximately
184.56436 points. The scripting interface rounds the angles to 30°
and 210°. The saved floats retain the fractional part. Neither line
has a path flip.

| Start on sheet | End on sheet | Stored angle in degrees |
| --- | --- | --- |
| (0, 92) | (160, 0) | 29.89890 |
| (160, 0) | (0, 92) | 209.89890 |
| (0, 0) | (160, 0) | 0 |
| (10.71797, 40) | (149.28203, −40) | 30 |
| (80, 80) | (80, −80) | 90 |
| (80, −80) | (80, 80) | 270 |
| (10.71797, −40) | (149.28203, 40) | 330 |

These orientations leave the local Bézier path at `(0, 0) → (141.42136, 0)`.
The frame, natural width and angle determine the displayed endpoints.
Apply any sheet-to-page translation separately.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.GeometryArchive#1` | `position` | Native | Position in the containing canvas. Nested objects can have their own coordinate system. |
| `TSD.GeometryArchive#2` | `size` | Native | Stored size in canvas units. A text box can save zero height. A table can store an older size than its row and column dimensions. |
| `TSD.GeometryArchive#3` | `flags` | Native | Geometry flags. Auto-sized text boxes can carry 1. Ordinary images and lines can both carry 3, so flags do not identify a shape. |
| `TSD.GeometryArchive#4` | `angle` | Native | Rotation in degrees. For example, a 15° Keynote rotation stores 15 as a binary32 value. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.Point#1` | `x` | Native | Horizontal coordinate. The owning field determines the units. |
| `TSP.Point#2` | `y` | Native | Vertical coordinate. Canvas positions increase downward in the examples. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.Size#1` | `width` | Native | Width in the units of the owning property. |
| `TSP.Size#2` | `height` | Native | Height in the units of the owning property. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.DrawableArchive#1` | `geometry` | Native | Embedded geometry in the parent space. |
| `TSD.DrawableArchive#2` | `parent` | Native | Reference to the parent. A mask points back to its image. Attached text objects can point to a storage. |
| `TSD.DrawableArchive#3` | `exterior_text_wrap` | Native | Text flow around the object's exterior. |
| `TSD.DrawableArchive#4` | `hyperlink_url` | Native | Link URL associated with the object as a whole. |
| `TSD.DrawableArchive#5` | `locked` | Native | Object lock. Locking one text box leaves the other boxes on the same slide unlocked. |
| `TSD.DrawableArchive#7` | `aspect_ratio_locked` | Native | Aspect ratio constraint, separate from the object lock. |
| `TSD.DrawableArchive#8` | `accessibility_description` | Native | Accessibility description, separate from text inside a shape. |
| `TSD.DrawableArchive#9` | `pencil_annotations` | Layout | References to pencil annotations attached to this object. |
| `TSD.DrawableArchive#10` | `title` | Native | Reference to the title object, commonly type 3097. |
| `TSD.DrawableArchive#11` | `caption` | Native | Reference to the caption object. The target type can vary with the drawable. |
| `TSD.DrawableArchive#12` | `title_hidden` | Native | Suppression of the title. A retained reference alone does not establish visibility. |
| `TSD.DrawableArchive#13` | `caption_hidden` | Native | Suppression of the caption. |

Tag 6 is the [comment anchor](comments.md). A hyperlink or accessibility
description can be present without any text storage. An exterior wrap
tuple commonly reads `(4, 2, 1, 12, 0.5, false)` in field order. The
numeric type, direction and fit selectors lack an enum in the declarations.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ExteriorTextWrapArchive#1` | `type` | Native | Exterior text wrapping mode number. |
| `TSD.ExteriorTextWrapArchive#2` | `direction` | Native | Direction selector for surrounding text. |
| `TSD.ExteriorTextWrapArchive#3` | `fit_type` | Native | Fit selector for the wrap boundary. |
| `TSD.ExteriorTextWrapArchive#4` | `margin` | Native | Gap around the boundary in layout units. |
| `TSD.ExteriorTextWrapArchive#5` | `alpha_threshold` | Native | Alpha threshold for the wrap contour. |
| `TSD.ExteriorTextWrapArchive#6` | `is_html_wrap` | Native | Whether HTML wrapping behavior applies. |

## Shapes and groups

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ShapeInfoArchive#1` | `super` | Native | Shape with geometry, style and path. |
| `TSWP.ShapeInfoArchive#2` | `deprecated_storage` | Native | Older storage reference. It can repeat the same ID as tag 4. |
| `TSWP.ShapeInfoArchive#3` | `text_flow` | Layout | Linked text flow reference when storage is shared across frames. |
| `TSWP.ShapeInfoArchive#4` | `owned_storage` | Native | Owned text storage, commonly type 2001. Count a repeated legacy reference once. |
| `TSWP.ShapeInfoArchive#6` | `is_text_box` | Native | Text box flag. Text inside a shape alone does not establish this flag. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ShapeArchive#1` | `super` | Native | Shared drawable envelope. |
| `TSD.ShapeArchive#2` | `style` | Native | Reference to the shape style, type 2025. |
| `TSD.ShapeArchive#3` | `pathsource` | Native | Embedded path source describing the outline. |
| `TSD.ShapeArchive#4` | `head_line_end` | Layout | Older inline line head decoration. |
| `TSD.ShapeArchive#5` | `tail_line_end` | Layout | Older inline line tail decoration. |
| `TSD.ShapeArchive#6` | `strokePatternOffsetDistance` | Native | Distance offset for alignment of the stroke pattern. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.GroupArchive#1` | `super` | Layout | Common drawable for the whole group. |
| `TSD.GroupArchive#2` | `children` | Layout | Ordered child references. Keep the group as a parent when resolving geometry. |
| `TSD.GroupArchive#3` | `fake_shape_for_empty_group` | Layout | Stand-in shape for an empty group. |
| `TSD.GroupArchive#100` | `freehand_drawing_archive` | Layout | Freehand drawing extension on a group. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ContainerArchive#1` | `geometry` | Layout | Geometry directly on this container. |
| `TSD.ContainerArchive#2` | `parent` | Layout | Parent of the container. |
| `TSD.ContainerArchive#3` | `children` | Layout | Contained object references. A group uses a different child tag. |

## Paths

Source coordinates can differ even from the natural size of the path.
In the rotated box above the commands draw a 100 × 100 rectangle,
although the natural size is 300 × 45.104. A mask in
`test-data/iwork/keynote/basic.key` has a 1920 × 1080 natural
size and a path reaching a y coordinate of about 1149.86. Preserve
the actual points. A fixed scale of 100 or a rule that clamps every
point to the geometry would corrupt some paths.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.PathSourceArchive#1` | `horizontalFlip` | Native | Horizontal reflection of the path. |
| `TSD.PathSourceArchive#2` | `verticalFlip` | Native | Vertical reflection of the path. |
| `TSD.PathSourceArchive#3` | `point_path_source` | Layout | Shape determined by a control point. |
| `TSD.PathSourceArchive#4` | `scalar_path_source` | Native | Parametric outline with a scalar control. |
| `TSD.PathSourceArchive#5` | `bezier_path_source` | Native | Bézier source used even for rectangular masks and text boxes. |
| `TSD.PathSourceArchive#6` | `callout_path_source` | Layout | Callout geometry. |
| `TSD.PathSourceArchive#7` | `connection_line_path_source` | Layout | Connector geometry and endpoint offsets. |
| `TSD.PathSourceArchive#8` | `editable_bezier_path_source` | Layout | Editable Bézier control structure. |
| `TSD.PathSourceArchive#9` | `localizationKey` | Layout | Localization key for the displayed shape name. |
| `TSD.PathSourceArchive#10` | `userDefinedName` | Layout | Name supplied for a custom shape. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ScalarPathSourceArchive#1` | `type` | Native | Shape family. The enum assigns 0 to a rounded rectangle, 1 to a regular polygon and 2 to a chevron. |
| `TSD.ScalarPathSourceArchive#2` | `scalar` | Native | Parameter interpreted by the selected shape family. |
| `TSD.ScalarPathSourceArchive#3` | `naturalSize` | Native | Natural dimensions used by the parametric source. |
| `TSD.ScalarPathSourceArchive#4` | `is_curve_continuous` | Native | Continuous curve flag. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.BezierPathSourceArchive#1` | `path_string` | Layout | Textual representation of the path. |
| `TSD.BezierPathSourceArchive#2` | `naturalSize` | Native | Natural extent independent of the drawable size and raw point bounds. |
| `TSD.BezierPathSourceArchive#3` | `path` | Native | Structured path, including all subpaths. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.Path#1` | `elements` | Native | Ordered drawing commands. Keep even a trailing move after a closed contour. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.Path.Element#1` | `type` | Native | Opcode. Move 1, line 2, quadratic curve 3, cubic curve 4, close 5. |
| `TSP.Path.Element#2` | `points` | Native | Ordered points in path coordinates. A move or line supplies a destination. A close can omit points. |

For the box, the sequence is `1(0,0) 2(100,0) 2(100,100) 2(0,100)
5 1(0,0)`. A close returns to the start of that contour. A subsequent
move starts a new one. For a quadratic curve the control precedes
the destination. For a cubic curve two controls precede the destination.

## Guides

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.GuideStorageArchive#1` | `userDefinedGuides` | Native | Collection of user guides for the associated canvas or page. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.UserDefinedGuideArchive#1` | `type` | Native | Horizontal 0 or vertical 1. |
| `TSD.UserDefinedGuideArchive#2` | `position` | Native | Coordinate perpendicular to the guide, y for horizontal and x for vertical. |

## Style and color

A shape style uses the same parent chain as [text styles](text.md).
A child's property block can be missing entirely. Resolve one property
at a time and keep explicit resets separate from omitted properties.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ShapeStyleArchive#1` | `super` | Native | Shared style identity, parent and stylesheet. |
| `TSD.ShapeStyleArchive#10` | `override_count` | Native | Override count. It can be nonzero without a local shape properties block. |
| `TSD.ShapeStyleArchive#11` | `shape_properties` | Native | Visual properties declared here. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ShapeStylePropertiesArchive#1` | `fill` | Native | Interior paint. |
| `TSD.ShapeStylePropertiesArchive#2` | `stroke` | Native | Outline appearance. |
| `TSD.ShapeStylePropertiesArchive#3` | `opacity` | Native | Opacity of the whole shape on a 0–1 scale. A 55% Pages override is about 0.55 in a child style while its parent retains 1.0. |
| `TSD.ShapeStylePropertiesArchive#4` | `shadow` | Native | Shadow effect. |
| `TSD.ShapeStylePropertiesArchive#5` | `reflection` | Native | Reflection effect. |
| `TSD.ShapeStylePropertiesArchive#6` | `head_line_end` | Native | Decoration at the head of a line. |
| `TSD.ShapeStylePropertiesArchive#7` | `tail_line_end` | Native | Decoration at the tail of a line. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.Color#1` | `model` | Native | Component model. RGB 1, CMYK 2, white 3. |
| `TSP.Color#3` | `r` | Native | Red component in the selected RGB space. |
| `TSP.Color#4` | `g` | Native | Green component. |
| `TSP.Color#5` | `b` | Native | Blue component. |
| `TSP.Color#6` | `a` | Native | Alpha. One is opaque and is the declared default. |
| `TSP.Color#7` | `c` | Layout | Cyan for CMYK. |
| `TSP.Color#8` | `m` | Layout | Magenta for CMYK. |
| `TSP.Color#9` | `y` | Layout | Yellow for CMYK. |
| `TSP.Color#10` | `k` | Layout | Black for CMYK. |
| `TSP.Color#11` | `w` | Layout | White component for a grayscale color. |
| `TSP.Color#12` | `rgbspace` | Native | RGB color space. sRGB 1, P3 2. |

An opaque red can store model 1, (1, 0, 0), alpha 1, space 1. The
components are floating point values. A missing component may indicate
an incomplete value. Retain the space before converting components
to a display color. A color's alpha, the gradient opacity and the
opacity of the containing object are separate properties.

### Paint

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.FillArchive#1` | `color` | Native | A single color. |
| `TSD.FillArchive#2` | `gradient` | Native | Gradient with an ordered stop list. |
| `TSD.FillArchive#3` | `image` | Native | Image resource and sizing policy. |
| `TSD.FillArchive#100` | `fill3d` | Native | Three-dimensional chart fill extension containing a texture set, a surface type and a series index. |
| `TSD.FillArchive#200` | `motionBackgroundFill` | Layout | Keynote motion background extension. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.GradientArchive#1` | `type` | Native | Gradient geometry. Linear 0 or radial 1. |
| `TSD.GradientArchive#2` | `stops` | Native | Color stops in stored order. |
| `TSD.GradientArchive#3` | `opacity` | Native | Overall gradient opacity. |
| `TSD.GradientArchive#4` | `advancedGradient` | Native | Advanced gradient mode. |
| `TSD.GradientArchive#5` | `anglegradient` | Native | Angle-based definition. |
| `TSD.GradientArchive#6` | `transformgradient` | Layout | Transform-based definition with explicit endpoints. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.GradientArchive.GradientStop#1` | `color` | Native | Color at this stop. |
| `TSD.GradientArchive.GradientStop#2` | `fraction` | Native | Fractional position along the gradient. |
| `TSD.GradientArchive.GradientStop#3` | `inflection` | Native | Interpolation control within the transition between stops. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.AngleGradientArchive#2` | `gradientangle` | Native | Orientation of an angle-based gradient. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.TransformGradientArchive#1` | `start` | Layout | Starting point in the transform's coordinate space. |
| `TSD.TransformGradientArchive#2` | `end` | Layout | Ending point. |
| `TSD.TransformGradientArchive#3` | `baseNaturalSize` | Layout | Natural extent against which endpoints are defined. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ImageFillArchive#1` | `database_imagedata` | Layout | Older object reference for the fill asset. |
| `TSD.ImageFillArchive#2` | `technique` | Native | Natural size 0, stretch 1, tile 2, scale to fill 3, scale to fit 4. |
| `TSD.ImageFillArchive#3` | `tint` | Native | Color applied as tint. |
| `TSD.ImageFillArchive#4` | `fillsize` | Native | Image sizing extent for this fill. |
| `TSD.ImageFillArchive#5` | `database_originalimagedata` | Layout | Older reference to the original image object. |
| `TSD.ImageFillArchive#6` | `imagedata` | Native | Data ID resolved in the package inventory. |
| `TSD.ImageFillArchive#7` | `originalimagedata` | Layout | Deprecated original image data ID. |
| `TSD.ImageFillArchive#8` | `interpretsUntaggedImageDataAsGeneric` | Native | Fallback color interpretation for untagged image data. |
| `TSD.ImageFillArchive#9` | `referencecolor` | Native | Reference color retained alongside the tint. |

### Strokes

A native style can contain a black one-point stroke and an explicit
empty pattern. Check the pattern before deciding that a line is drawn.
Keep the dash sequence independent of the line-end decorations.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.StrokeArchive#1` | `color` | Native | Outline color. |
| `TSD.StrokeArchive#2` | `width` | Native | Line width in drawing units. |
| `TSD.StrokeArchive#3` | `cap` | Native | Cap at an open endpoint. Butt 0, round 1, square 2. |
| `TSD.StrokeArchive#4` | `join` | Native | Join at a corner. Miter 0, round 1, bevel 2. |
| `TSD.StrokeArchive#5` | `miter_limit` | Native | Limit on the length of a mitered corner relative to line width. |
| `TSD.StrokeArchive#6` | `pattern` | Native | Dash or solid or empty pattern. |
| `TSD.StrokeArchive#7` | `smart_stroke` | Native | Named smart stroke. |
| `TSD.StrokeArchive#8` | `frame` | Native | Decorative frame. |
| `TSD.StrokeArchive#9` | `patterned_stroke` | Layout | Additional patterned stroke representation. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.StrokePatternArchive#1` | `type` | Native | Pattern selector. Sequence 0, solid 1, empty 2. |
| `TSD.StrokePatternArchive#2` | `phase` | Native | Starting phase along the sequence. |
| `TSD.StrokePatternArchive#3` | `count` | Native | Declared number of pattern entries. |
| `TSD.StrokePatternArchive#4` | `pattern` | Native | Successive pattern lengths. Check the declared count against actual entries. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.SmartStrokeArchive#2` | `stroke_name` | Native | Named stroke preset. |
| `TSD.SmartStrokeArchive#3` | `random_seed` | Layout | Seed for randomized details of the stroke. |
| `TSD.SmartStrokeArchive#4` | `parameterValues` | Layout | Named parameter value references. |
| `TSD.SmartStrokeArchive#5` | `pattern_offset_distance` | Layout | Distance to offset the stroke pattern. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.FrameArchive#2` | `frameName` | Native | Name of the frame resource. |
| `TSD.FrameArchive#3` | `assetScale` | Native | Scale applied to frame assets. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.LineEndArchive#1` | `path` | Native | Local outline for an endpoint decoration. |
| `TSD.LineEndArchive#2` | `line_join` | Native | Corner join within the decoration. |
| `TSD.LineEndArchive#3` | `end_point` | Native | Attachment point of the line in decoration coordinates. |
| `TSD.LineEndArchive#4` | `is_filled` | Layout | Whether to fill the outline. |
| `TSD.LineEndArchive#5` | `identifier` | Native | Name or identifier for the endpoint shape. |

### Shadows and reflections

The defaults below apply to the fields of an existing message.
Creating a shadow message to populate missing defaults can change the
meaning of a style that inherits its effects.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ShadowArchive#1` | `color` | Native | Color of the shadow. |
| `TSD.ShadowArchive#2` | `angle` | Native | Direction angle, default 315. |
| `TSD.ShadowArchive#3` | `offset` | Native | Displacement, default 5. |
| `TSD.ShadowArchive#4` | `radius` | Native | Blur radius, default 1. |
| `TSD.ShadowArchive#5` | `opacity` | Native | Shadow opacity, default 1. |
| `TSD.ShadowArchive#6` | `is_enabled` | Native | Enabled flag, default true. An explicit false overrides that default. |
| `TSD.ShadowArchive#7` | `type` | Native | Effect kind. Drop 0, contact 1, curved 2. |
| `TSD.ShadowArchive#8` | `dropShadow` | Layout | Additional drop shadow settings. |
| `TSD.ShadowArchive#9` | `contactShadow` | Native | Contact shadow parameters. |
| `TSD.ShadowArchive#10` | `curvedShadow` | Native | Curved shadow parameters. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ContactShadowArchive#2` | `height` | Native | Relative height of the contact shadow, default 0.2. |
| `TSD.ContactShadowArchive#4` | `offset` | Layout | Additional contact offset, default zero. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.CurvedShadowArchive#1` | `curve` | Native | Curvature control, default 0.6. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ReflectionArchive#1` | `opacity` | Native | Reflection opacity, default 0.5. |

## Captions and titles

A drawable's tags 10 and 11 can refer to separate title and caption
objects. Check both the target type and the owner's visibility flags.
For a type 633 child, descend into tag 1 as a word-processing shape
and follow its text storage. Tag 2 points to the placement, type 634.

In `chart-caption-native.numbers` a child of kind 1 links to a placement
with anchor pair (1, 7). This places the top of the caption against
the bottom of its drawable. A reversed pair can place the bottom of
the text against the top of the drawable. Use the explicit anchors
when present. A child kind alone does not determine the pair.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.CaptionInfoArchive#1` | `super` | Native | Embedded shape with the caption or title's text and geometry. |
| `TSA.CaptionInfoArchive#2` | `placement` | Native | Placement reference (634). |
| `TSA.CaptionInfoArchive#3` | `childInfoKind` | Native | Child role. Caption is 1 and title is 2. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.CaptionPlacementArchive#1` | `caption_anchor_location` | Native | Anchor on the child text object. Top is 1 and bottom is 7 in the vertical placements. |
| `TSA.CaptionPlacementArchive#2` | `drawable_anchor_location` | Native | Corresponding anchor on the parent drawable. |
