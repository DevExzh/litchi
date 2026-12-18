# Drawing paths and object operations

[Drawing geometry](drawing.md) defines the placement of an object.
An operation can hold several geometries for one drawable. In
`TSD.InfoGeometryCommandArchive` tag 2 gives the new geometry and tag 3
the old. The target path is one level deeper, at `1 → 2`. Check the
geometry of a placeholder separately when the match flag changes.

## Paths, nodes and connectors

For an editable Bézier path, a node contains its incoming control
point, anchor and outgoing control point in tags 1, 2 and 3. A segment
from one node to the next uses the outgoing control point of the first
node and the incoming control point of the second. Tag 4 describes
the node's continuity. A connection line also has routing and end
offsets.

### `TSD.AbstractGuideCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.AbstractGuideCommandArchive#1` | `super` | Layout | Base command payload for changing user-defined guides. |
| `TSD.AbstractGuideCommandArchive#7` | `old_guides` | Layout | Previous guide collection for inverse or undo. |
| `TSD.AbstractGuideCommandArchive#8` | `new_guides` | Layout | New guide collection. |

### `TSD.CalloutPathSourceArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.CalloutPathSourceArchive#1` | `natural_size` | Layout | Natural width and height of the callout outline. |
| `TSD.CalloutPathSourceArchive#2` | `tail_position` | Layout | Position of the callout tail relative to the callout. |
| `TSD.CalloutPathSourceArchive#3` | `tail_size` | Layout | Size of the callout tail. |
| `TSD.CalloutPathSourceArchive#4` | `corner_radius` | Layout | Corner-rounding radius for the callout. |
| `TSD.CalloutPathSourceArchive#5` | `center_tail` | Layout | Whether the tail is centered on the callout edge. |

### `TSD.ConnectionLineArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ConnectionLineArchive#1` | `super` | Layout | Shape and drawable envelope inherited by the connector. |
| `TSD.ConnectionLineArchive#2` | `connected_from` | Layout | Object reference at the connector’s from endpoint. |
| `TSD.ConnectionLineArchive#3` | `connected_to` | Layout | Object reference at the connector’s to endpoint. |
| `TSD.ConnectionLineArchive#4` | `connected_to_uuid` | Layout | Stable UUID of the object at the connector’s to endpoint. |
| `TSD.ConnectionLineArchive#5` | `connected_from_uuid` | Layout | Stable UUID of the object at the connector’s from endpoint. |

### `TSD.ConnectionLineConnectCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ConnectionLineConnectCommandArchive#1` | `super` | Layout | Base info-command payload for changing connector endpoints. |
| `TSD.ConnectionLineConnectCommandArchive#4` | `connected_from_id` | Layout | New stable UUID at the connector’s from endpoint. |
| `TSD.ConnectionLineConnectCommandArchive#5` | `connected_to_id` | Layout | New stable UUID at the connector’s to endpoint. |
| `TSD.ConnectionLineConnectCommandArchive#6` | `old_connected_to_id` | Layout | Previous stable UUID at the connector’s to endpoint. |
| `TSD.ConnectionLineConnectCommandArchive#7` | `old_connected_from_id` | Layout | Previous stable UUID at the connector’s from endpoint. |

### `TSD.ConnectionLinePathSourceArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ConnectionLinePathSourceArchive#1` | `super` | Layout | Base Bézier path-source payload inherited by the connector path. |
| `TSD.ConnectionLinePathSourceArchive#2` | `type` | Layout | Connector routing mode (quadratic or orthogonal). |
| `TSD.ConnectionLinePathSourceArchive#3` | `outset_from` | Layout | Path offset applied at the connector’s from end. |
| `TSD.ConnectionLinePathSourceArchive#4` | `outset_to` | Layout | Path offset applied at the connector’s to end. |

### `TSD.DrawablePathSourceCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.DrawablePathSourceCommandArchive#1` | `super` | Layout | Base info-command payload for changing a drawable path source. |
| `TSD.DrawablePathSourceCommandArchive#2` | `old_path_source` | Layout | Previous path-source payload. |
| `TSD.DrawablePathSourceCommandArchive#3` | `new_path_source` | Layout | Replacement path-source payload. |

### `TSD.EditableBezierPathSourceArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.EditableBezierPathSourceArchive#1` | `subpaths` | Layout | Ordered editable Bézier subpaths. |
| `TSD.EditableBezierPathSourceArchive#2` | `naturalSize` | Layout | Natural width and height of the editable path. |

### `TSD.EditableBezierPathSourceArchive.Node`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.EditableBezierPathSourceArchive.Node#1` | `inControlPoint` | Layout | Incoming Bézier control point for the node. |
| `TSD.EditableBezierPathSourceArchive.Node#2` | `nodePoint` | Layout | Anchor point of the node. |
| `TSD.EditableBezierPathSourceArchive.Node#3` | `outControlPoint` | Layout | Outgoing Bézier control point for the node. |
| `TSD.EditableBezierPathSourceArchive.Node#4` | `type` | Layout | Node continuity mode (sharp, Bézier, or smooth). |

### `TSD.EditableBezierPathSourceArchive.Subpath`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.EditableBezierPathSourceArchive.Subpath#1` | `nodes` | Layout | Ordered nodes making up this subpath. |
| `TSD.EditableBezierPathSourceArchive.Subpath#2` | `closed` | Layout | Whether the subpath closes back to its start. |

### `TSD.GuideArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.GuideArchive#1` | `type` | Layout | Guide orientation (horizontal or vertical). |
| `TSD.GuideArchive#2` | `offset` | Layout | Primary coordinate offset of the guide. |
| `TSD.GuideArchive#3` | `start` | Layout | Start of the guide’s active span. |
| `TSD.GuideArchive#4` | `end` | Layout | End of the guide’s active span. |
| `TSD.GuideArchive#5` | `dynamic` | Layout | Whether the guide uses dynamic positioning or extent behavior. |
| `TSD.GuideArchive#6` | `infinite` | Layout | Whether the guide extends indefinitely. |

### `TSD.GuideCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.GuideCommandArchive#1` | `super` | Layout | Guide-change command payload inherited from `TSD.AbstractGuideCommandArchive`. |
| `TSD.GuideCommandArchive#2` | `storage_id_path` | Layout | UUID path identifying the guide-storage object. |

### `TSD.PatternedStrokeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.PatternedStrokeArchive#2` | `pattern_name` | Layout | Identifier or name of the patterned-stroke asset. |

### `TSD.PointPathSourceArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.PointPathSourceArchive#1` | `type` | Layout | Preset point-source family. Enum values select an arrow, star, or plus shape. |
| `TSD.PointPathSourceArchive#2` | `point` | Layout | Control point for the selected point-defined shape. A star uses x for point count and y for inner-radius ratio. |
| `TSD.PointPathSourceArchive#3` | `naturalSize` | Layout | Natural width and height of the point-defined outline. |

## Images, masks and video

Mask operations inherit the geometry fields of
`TSD.ImageInfoAbstractGeometryCommandArchive`. Tags 2 and 3 are
the two image geometries, 4 and 5 the mask geometries, 6 and 7 the
mask path sources and 8 and 9 the original sizes. The new state comes
first in each pair. See [images and media](media.md) for asset lookup.

### `TSD.ImageAdjustmentsCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ImageAdjustmentsCommandArchive#1` | `super` | Layout | Base info-command payload for changing image adjustments. |
| `TSD.ImageAdjustmentsCommandArchive#2` | `old_image_adjustments` | Layout | Previous image-adjustments payload. |
| `TSD.ImageAdjustmentsCommandArchive#3` | `new_image_adjustments` | Layout | New image-adjustments payload. |
| `TSD.ImageAdjustmentsCommandArchive#4` | `adjustedImageData` | Layout | New adjusted-image data reference. |
| `TSD.ImageAdjustmentsCommandArchive#5` | `replacedAdjustedImageData` | Layout | Previous adjusted-image data reference replaced by the change. |
| `TSD.ImageAdjustmentsCommandArchive#6` | `enhancedImageData` | Layout | New enhanced-image data reference. |
| `TSD.ImageAdjustmentsCommandArchive#7` | `replacedEnhancedImageData` | Layout | Previous enhanced-image data reference replaced by the change. |
| `TSD.ImageAdjustmentsCommandArchive#8` | `thumbnailAdjustedImageData` | Layout | New adjusted-thumbnail data reference. |
| `TSD.ImageAdjustmentsCommandArchive#9` | `replacedThumbnailAdjustedImageData` | Layout | Previous adjusted-thumbnail data reference replaced by the change. |

### `TSD.ImageInfoAbstractGeometryCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ImageInfoAbstractGeometryCommandArchive#1` | `super` | Layout | Base info-command payload for changing image or mask geometry. |
| `TSD.ImageInfoAbstractGeometryCommandArchive#2` | `new_image_geometry` | Layout | New image geometry. |
| `TSD.ImageInfoAbstractGeometryCommandArchive#3` | `old_image_geometry` | Layout | Previous image geometry. |
| `TSD.ImageInfoAbstractGeometryCommandArchive#4` | `new_mask_geometry` | Layout | New mask geometry. |
| `TSD.ImageInfoAbstractGeometryCommandArchive#5` | `old_mask_geometry` | Layout | Previous mask geometry. |
| `TSD.ImageInfoAbstractGeometryCommandArchive#6` | `new_mask_path_source` | Layout | New mask path source. |
| `TSD.ImageInfoAbstractGeometryCommandArchive#7` | `old_mask_path_source` | Layout | Previous mask path source. |
| `TSD.ImageInfoAbstractGeometryCommandArchive#8` | `new_image_original_size` | Layout | New original size of the image. |
| `TSD.ImageInfoAbstractGeometryCommandArchive#9` | `old_image_original_size` | Layout | Previous original size of the image. |
| `TSD.ImageInfoAbstractGeometryCommandArchive#10` | `background_removed` | Layout | New background-removed state. |
| `TSD.ImageInfoAbstractGeometryCommandArchive#11` | `old_background_removed` | Layout | Previous background-removed state. |

### `TSD.ImageInfoGeometryCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ImageInfoGeometryCommandArchive#1` | `super` | Layout | Image-geometry command payload inherited from the abstract image-geometry command. |

### `TSD.ImageInfoMaskGeometryCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ImageInfoMaskGeometryCommandArchive#1` | `super` | Layout | Image-mask-geometry command payload inherited from the abstract image-geometry command. |

### `TSD.ImageMaskCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ImageMaskCommandArchive#1` | `super` | Layout | Base info-command payload for changing an image mask. |
| `TSD.ImageMaskCommandArchive#2` | `newMaskInfo` | Layout | New mask info object reference. |
| `TSD.ImageMaskCommandArchive#3` | `oldMaskInfo` | Layout | Previous mask info object reference. |
| `TSD.ImageMaskCommandArchive#4` | `background_removed` | Layout | New background-removed state. |
| `TSD.ImageMaskCommandArchive#5` | `old_background_removed` | Layout | Previous background-removed state. |

### `TSD.ImageMediaCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ImageMediaCommandArchive#1` | `super` | Layout | Base info-command payload for changing image media. |
| `TSD.ImageMediaCommandArchive#3` | `database_newImageData` | Layout | Legacy object reference for the new primary image data. |
| `TSD.ImageMediaCommandArchive#4` | `database_oldImageData` | Layout | Legacy object reference for the previous primary image data. |
| `TSD.ImageMediaCommandArchive#5` | `database_oldOriginalImageData` | Layout | Legacy object reference for the previous original image data. |
| `TSD.ImageMediaCommandArchive#6` | `oldNaturalSize` | Layout | Previous image natural size. |
| `TSD.ImageMediaCommandArchive#7` | `database_newOriginalImageData` | Layout | Legacy object reference for the new original image data. |
| `TSD.ImageMediaCommandArchive#8` | `newImageData` | Layout | New primary image data reference. |
| `TSD.ImageMediaCommandArchive#9` | `oldImageData` | Layout | Previous primary image data reference. |
| `TSD.ImageMediaCommandArchive#10` | `oldOriginalImageData` | Layout | Previous original image data reference. |
| `TSD.ImageMediaCommandArchive#11` | `newOriginalImageData` | Layout | New original image data reference. |
| `TSD.ImageMediaCommandArchive#12` | `oldImageAdjustments` | Layout | Previous image-adjustments payload. |
| `TSD.ImageMediaCommandArchive#13` | `oldAdjustedImageData` | Layout | Previous adjusted-image data reference. |
| `TSD.ImageMediaCommandArchive#14` | `oldEnhancedImageData` | Layout | Previous enhanced-image data reference. |
| `TSD.ImageMediaCommandArchive#15` | `imageAdjustments` | Layout | New image-adjustments payload. |
| `TSD.ImageMediaCommandArchive#16` | `adjustedImageData` | Layout | New adjusted-image data reference. |
| `TSD.ImageMediaCommandArchive#17` | `enhancedImageData` | Layout | New enhanced-image data reference. |
| `TSD.ImageMediaCommandArchive#18` | `newThumbnailImageData` | Layout | New thumbnail-image data reference. |
| `TSD.ImageMediaCommandArchive#19` | `oldThumbnailImageData` | Layout | Previous thumbnail-image data reference. |
| `TSD.ImageMediaCommandArchive#20` | `thumbnailAdjustedImageData` | Layout | New thumbnail-adjusted-image data reference. |
| `TSD.ImageMediaCommandArchive#21` | `oldThumbnailAdjustedImageData` | Layout | Previous thumbnail-adjusted-image data reference. |

### `TSD.ImageNaturalSizeCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ImageNaturalSizeCommandArchive#1` | `super` | Layout | Base info-command payload for changing an image natural size. |
| `TSD.ImageNaturalSizeCommandArchive#2` | `new_natural_size` | Layout | New image natural size. |
| `TSD.ImageNaturalSizeCommandArchive#3` | `old_natural_size` | Layout | Previous image natural size for inverse or undo. |

### `TSD.ImageReplaceCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ImageReplaceCommandArchive#1` | `super` | Layout | Base info-command payload for replacing image media. |
| `TSD.ImageReplaceCommandArchive#2` | `new_image_data` | Layout | New primary image data reference. |
| `TSD.ImageReplaceCommandArchive#3` | `new_original_image_data` | Layout | New original image data reference. |
| `TSD.ImageReplaceCommandArchive#4` | `old_image_data` | Layout | Previous primary image data reference. |
| `TSD.ImageReplaceCommandArchive#5` | `old_original_image_data` | Layout | Previous original image data reference. |
| `TSD.ImageReplaceCommandArchive#6` | `instant_alpha_path` | Layout | New Instant Alpha selection path. |
| `TSD.ImageReplaceCommandArchive#7` | `old_instant_alpha_path` | Layout | Previous Instant Alpha selection path. |
| `TSD.ImageReplaceCommandArchive#8` | `natural_size_for_IAPath` | Layout | Natural size associated with the new Instant Alpha path. |
| `TSD.ImageReplaceCommandArchive#9` | `old_natural_size_for_IAPath` | Layout | Natural size associated with the previous Instant Alpha path. |
| `TSD.ImageReplaceCommandArchive#10` | `target_image_geometry` | Layout | New target image geometry. |
| `TSD.ImageReplaceCommandArchive#12` | `old_target_image_geometry` | Layout | Previous target image geometry. |
| `TSD.ImageReplaceCommandArchive#13` | `target_mask_geometry` | Layout | New target mask geometry. |
| `TSD.ImageReplaceCommandArchive#14` | `old_target_mask_geometry` | Layout | Previous target mask geometry. |
| `TSD.ImageReplaceCommandArchive#15` | `image_adjustments` | Layout | New image-adjustments payload. |
| `TSD.ImageReplaceCommandArchive#16` | `adjusted_image_data` | Layout | New adjusted-image data reference. |
| `TSD.ImageReplaceCommandArchive#17` | `enhanced_image_data` | Layout | New enhanced-image data reference. |
| `TSD.ImageReplaceCommandArchive#18` | `old_image_adjustments` | Layout | Previous image-adjustments payload. |
| `TSD.ImageReplaceCommandArchive#19` | `old_adjusted_image_data` | Layout | Previous adjusted-image data reference. |
| `TSD.ImageReplaceCommandArchive#20` | `old_enhanced_image_data` | Layout | Previous enhanced-image data reference. |
| `TSD.ImageReplaceCommandArchive#21` | `thumbnail_image_data` | Layout | New thumbnail-image data reference. |
| `TSD.ImageReplaceCommandArchive#22` | `old_thumbnail_image_data` | Layout | Previous thumbnail-image data reference. |
| `TSD.ImageReplaceCommandArchive#23` | `thumbnail_adjusted_image_data` | Layout | New adjusted-thumbnail data reference. |
| `TSD.ImageReplaceCommandArchive#24` | `old_thumbnail_adjusted_image_data` | Layout | Previous adjusted-thumbnail data reference. |
| `TSD.ImageReplaceCommandArchive#25` | `natural_size` | Layout | Forward natural size for the replacement image. |
| `TSD.ImageReplaceCommandArchive#26` | `old_natural_size` | Layout | Previous natural size for inverse or undo. |

### `TSD.InstantAlphaCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.InstantAlphaCommandArchive#1` | `super` | Layout | Base info-command payload for changing Instant Alpha. |
| `TSD.InstantAlphaCommandArchive#2` | `oldpath` | Layout | Previous Instant Alpha selection path. |
| `TSD.InstantAlphaCommandArchive#3` | `newpath` | Layout | Replacement Instant Alpha selection path. |

### `TSD.MediaApplyPresetCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.MediaApplyPresetCommandArchive#1` | `super` | Layout | Preset-application command payload specialized for media. |

### `TSD.MediaFlagsCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.MediaFlagsCommandArchive#1` | `super` | Layout | Base info-command payload for changing media flags. |
| `TSD.MediaFlagsCommandArchive#4` | `property_name` | Layout | Name of the media property whose flags changed. |
| `TSD.MediaFlagsCommandArchive#5` | `was_media_replaced` | Layout | Media-replacement flag in the command’s forward state. |
| `TSD.MediaFlagsCommandArchive#6` | `is_placeholder` | Layout | Placeholder flag in the command’s forward state. |
| `TSD.MediaFlagsCommandArchive#7` | `old_was_media_replaced` | Layout | Previous media-replacement flag. |
| `TSD.MediaFlagsCommandArchive#8` | `old_is_placeholder` | Layout | Previous placeholder flag. |

### `TSD.MediaInfoGeometryCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.MediaInfoGeometryCommandArchive#1` | `super` | Layout | Geometry-command payload inherited from `TSD.InfoGeometryCommandArchive`. |
| `TSD.MediaInfoGeometryCommandArchive#2` | `newOriginalSize` | Layout | New media original size. |
| `TSD.MediaInfoGeometryCommandArchive#3` | `oldOriginalSize` | Layout | Previous media original size for inverse or undo. |

### `TSD.MediaOriginalSizeCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.MediaOriginalSizeCommandArchive#1` | `super` | Layout | Base info-command payload for changing media original size. |
| `TSD.MediaOriginalSizeCommandArchive#2` | `newOriginalSize` | Layout | New media original size. |
| `TSD.MediaOriginalSizeCommandArchive#3` | `oldOriginalSize` | Layout | Previous media original size for inverse or undo. |
| `TSD.MediaOriginalSizeCommandArchive#4` | `propertyName` | Layout | Name of the media property whose original size changed. |

### `TSD.MediaStyleSetValueCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.MediaStyleSetValueCommandArchive#1` | `super` | Layout | Base style-value command payload for media. |
| `TSD.MediaStyleSetValueCommandArchive#4` | `change` | Layout | Media style property changes applied by the command. |

### `TSD.MovieSetValueCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.MovieSetValueCommandArchive#1` | `super` | Layout | Base info-command payload for changing a movie property. |
| `TSD.MovieSetValueCommandArchive#2` | `property` | Layout | Numeric selector for the movie property being changed. |
| `TSD.MovieSetValueCommandArchive#3` | `value` | Layout | New movie property values. |
| `TSD.MovieSetValueCommandArchive#4` | `oldValue` | Layout | Previous movie property values for inverse or undo. |
| `TSD.MovieSetValueCommandArchive#5` | `importedauxiliarymedia` | Layout | Data reference for newly imported auxiliary media. |
| `TSD.MovieSetValueCommandArchive#6` | `oldimportedauxiliarymedia` | Layout | Data reference for previously imported auxiliary media. |

### `TSD.MovieSetValueCommandArchive.PropertyValue`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.MovieSetValueCommandArchive.PropertyValue#1` | `starttime` | Layout | Movie start time. |
| `TSD.MovieSetValueCommandArchive.PropertyValue#2` | `endtime` | Layout | Movie end time. |
| `TSD.MovieSetValueCommandArchive.PropertyValue#3` | `postertime` | Layout | Movie poster-frame time. |
| `TSD.MovieSetValueCommandArchive.PropertyValue#4` | `posterimagedata` | Layout | Data reference for the poster image. |
| `TSD.MovieSetValueCommandArchive.PropertyValue#5` | `autoplay` | Layout | Whether the movie starts automatically. |
| `TSD.MovieSetValueCommandArchive.PropertyValue#6` | `loopOption` | Layout | Movie loop mode (none, repeat, or back-and-forth). |
| `TSD.MovieSetValueCommandArchive.PropertyValue#7` | `volume` | Layout | Movie volume. |
| `TSD.MovieSetValueCommandArchive.PropertyValue#8` | `media` | Layout | Data reference for the movie media. |
| `TSD.MovieSetValueCommandArchive.PropertyValue#9` | `playsAcrossSlides` | Layout | Whether playback continues across slides. |

## Strokes, fills and other style changes

### `TSD.AbstractStyleCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.AbstractStyleCommandArchive#1` | `super` | Layout | Base info-style command payload. |

### `TSD.BaseApplyPresetCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.BaseApplyPresetCommandArchive#1` | `super` | Layout | Base style command payload for applying a preset. |
| `TSD.BaseApplyPresetCommandArchive#2` | `preset_style` | Layout | Preset style object reference applied by the command. |
| `TSD.BaseApplyPresetCommandArchive#4` | `rollback_style` | Layout | Style object reference used to roll back the preset. |

### `TSD.BaseStyleSetValueCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.BaseStyleSetValueCommandArchive#1` | `super` | Layout | Base style command payload for changing one or more style values. |
| `TSD.BaseStyleSetValueCommandArchive#4` | `old_style` | Layout | Previous style object reference for inverse or undo. |
| `TSD.BaseStyleSetValueCommandArchive#5` | `is_border_change` | Layout | Whether the change concerns a border property. |

### `TSD.DrawableApplyThemeCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.DrawableApplyThemeCommandArchive#1` | `super` | Layout | Base theme-child command payload. |
| `TSD.DrawableApplyThemeCommandArchive#2` | `info` | Layout | Drawable info object receiving the theme style. |
| `TSD.DrawableApplyThemeCommandArchive#3` | `style` | Layout | Style object applied to the drawable. |

### `TSD.PasteStyleCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.PasteStyleCommandArchive#1` | `super` | Layout | Base style command payload for pasting a style. |
| `TSD.PasteStyleCommandArchive#2` | `new_style` | Layout | Pasted style object reference. |
| `TSD.PasteStyleCommandArchive#4` | `tail_end_on_left` | Layout | Whether the line tail end is on the left for this paste operation. |
| `TSD.PasteStyleCommandArchive#5` | `rollback_style` | Layout | Style object reference used to roll back the paste. |

### `TSD.ShapeApplyPresetCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ShapeApplyPresetCommandArchive#1` | `super` | Layout | Preset-application command payload specialized for shapes. |

### `TSD.ShapeStyleSetValueCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ShapeStyleSetValueCommandArchive#1` | `super` | Layout | Base style-value command payload for a shape. |
| `TSD.ShapeStyleSetValueCommandArchive#4` | `change` | Layout | Shape style property changes applied by the command. |

### `TSD.SpecColorFillSetColorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.SpecColorFillSetColorArchive#1` | `color` | Layout | Replacement solid-fill color. |

### `TSD.SpecFrameSetAssetScaleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.SpecFrameSetAssetScaleArchive#1` | `asset_scale` | Layout | Replacement asset scale for the frame property. |

### `TSD.SpecGradientFillSetAngleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.SpecGradientFillSetAngleArchive#1` | `angle` | Layout | Replacement angle for the gradient fill. |

### `TSD.SpecImageFillSetTechniqueArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.SpecImageFillSetTechniqueArchive#1` | `technique` | Layout | Replacement image-fill sizing technique selector. |

### `TSD.SpecReflectionSetOpacityArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.SpecReflectionSetOpacityArchive#1` | `opacity` | Layout | Replacement opacity for the reflection effect. |

### `TSD.SpecShadowSetAngleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.SpecShadowSetAngleArchive#1` | `angle` | Layout | Replacement shadow angle. |

### `TSD.SpecShadowSetColorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.SpecShadowSetColorArchive#1` | `color` | Layout | Replacement shadow color. |

### `TSD.SpecShadowSetOffsetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.SpecShadowSetOffsetArchive#1` | `offset` | Layout | Replacement shadow offset. |

### `TSD.SpecShadowSetOpacityArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.SpecShadowSetOpacityArchive#1` | `opacity` | Layout | Replacement shadow opacity. |

### `TSD.SpecShadowSetRadiusArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.SpecShadowSetRadiusArchive#1` | `radius` | Layout | Replacement shadow radius. |

### `TSD.SpecStrokeSetColorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.SpecStrokeSetColorArchive#1` | `color` | Layout | Replacement stroke color. |

### `TSD.SpecStrokeSetPatternArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.SpecStrokeSetPatternArchive#1` | `line_cap` | Layout | Optional replacement line-cap selector. |
| `TSD.SpecStrokeSetPatternArchive#2` | `line_join` | Layout | Optional replacement line-join selector. |
| `TSD.SpecStrokeSetPatternArchive#3` | `miter_limit` | Layout | Optional replacement miter limit. |
| `TSD.SpecStrokeSetPatternArchive#4` | `width` | Layout | Optional replacement stroke width. |
| `TSD.SpecStrokeSetPatternArchive#5` | `color` | Layout | Optional replacement stroke color. |
| `TSD.SpecStrokeSetPatternArchive#6` | `pattern` | Layout | Required replacement stroke-pattern payload. |

### `TSD.SpecStrokeSetWidthArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.SpecStrokeSetWidthArchive#1` | `width` | Layout | Replacement stroke width. |

### `TSD.StyledInfoSetStyleCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.StyledInfoSetStyleCommandArchive#1` | `super` | Layout | Base style command payload for assigning a style. |
| `TSD.StyledInfoSetStyleCommandArchive#2` | `new_style` | Layout | Replacement style object reference. |
| `TSD.StyledInfoSetStyleCommandArchive#4` | `rollback_style` | Layout | Style object reference used to roll back the assignment. |

### `TSD.ThemeReplaceFillPresetCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ThemeReplaceFillPresetCommandArchive#1` | `super` | Layout | Base command payload for replacing a theme fill preset. |
| `TSD.ThemeReplaceFillPresetCommandArchive#2` | `theme` | Layout | Theme object whose fill preset is changed. |
| `TSD.ThemeReplaceFillPresetCommandArchive#3` | `fill` | Layout | Replacement fill preset. |
| `TSD.ThemeReplaceFillPresetCommandArchive#4` | `old_fill` | Layout | Previous fill preset retained for inverse or undo. |
| `TSD.ThemeReplaceFillPresetCommandArchive#5` | `index` | Layout | Index of the fill preset being replaced. |

## Freehand marks, captions and annotations

### `TSD.Attribution`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.Attribution#1` | `title` | Layout | Attribution title for the imported or linked asset. |
| `TSD.Attribution#2` | `description_text` | Layout | Attribution description text. |
| `TSD.Attribution#3` | `external_url` | Layout | External URL for the attributed source. |
| `TSD.Attribution#4` | `author_name` | Layout | Name of the attributed author or source. |
| `TSD.Attribution#5` | `author_url` | Layout | URL for the attributed author or source. |

### `TSD.CommentInvalidatingCommandSelectionBehaviorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.CommentInvalidatingCommandSelectionBehaviorArchive#1` | `super` | Layout | Base command selection-behavior payload. |
| `TSD.CommentInvalidatingCommandSelectionBehaviorArchive#2` | `annotation_displaying_command` | Layout | Command reference that displays or edits the annotation. |
| `TSD.CommentInvalidatingCommandSelectionBehaviorArchive#3` | `begin_editing_on_undo` | Layout | Whether undo begins editing the annotation. |
| `TSD.CommentInvalidatingCommandSelectionBehaviorArchive#4` | `begin_editing_on_redo` | Layout | Whether redo begins editing the annotation. |
| `TSD.CommentInvalidatingCommandSelectionBehaviorArchive#5` | `should_invalidate_on_undo` | Layout | Whether undo invalidates the selection. |
| `TSD.CommentInvalidatingCommandSelectionBehaviorArchive#6` | `should_invalidate_on_redo` | Layout | Whether redo invalidates the selection. |

### `TSD.DrawableInfoCommentCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.DrawableInfoCommentCommandArchive#1` | `super` | Layout | Base info-command payload for changing a drawable comment. |
| `TSD.DrawableInfoCommentCommandArchive#2` | `old_comment` | Layout | Previous comment object reference. |
| `TSD.DrawableInfoCommentCommandArchive#3` | `new_comment` | Layout | Replacement comment object reference. |
| `TSD.DrawableInfoCommentCommandArchive#4` | `forward_variant` | Layout | Comment operation variant used in the forward direction. |
| `TSD.DrawableInfoCommentCommandArchive#5` | `inverse_variant` | Layout | Comment operation variant used in the inverse direction. |

### `TSD.DrawablePencilAnnotationCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.DrawablePencilAnnotationCommandArchive#1` | `super` | Layout | Base info-command payload for changing drawable pencil annotations. |
| `TSD.DrawablePencilAnnotationCommandArchive#2` | `pencil_annotation_to_add` | Layout | Pencil annotation reference added by the command. |
| `TSD.DrawablePencilAnnotationCommandArchive#3` | `pencil_annotation_to_remove` | Layout | Pencil annotation reference removed by the command. |

### `TSD.FreehandDrawingAnimationArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.FreehandDrawingAnimationArchive#1` | `duration` | Layout | Duration of the freehand-drawing animation. |
| `TSD.FreehandDrawingAnimationArchive#2` | `should_loop` | Layout | Whether the freehand-drawing animation repeats. |

### `TSD.FreehandDrawingAnimationCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.FreehandDrawingAnimationCommandArchive#1` | `super` | Layout | Base info-command payload for changing freehand-drawing animation. |
| `TSD.FreehandDrawingAnimationCommandArchive#2` | `animation` | Layout | New freehand-drawing animation settings. |
| `TSD.FreehandDrawingAnimationCommandArchive#3` | `old_animation` | Layout | Previous freehand-drawing animation settings. |

### `TSD.FreehandDrawingArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.FreehandDrawingArchive#1` | `spacer_shape` | Layout | Optional spacer or stand-in shape reference for the freehand drawing. |
| `TSD.FreehandDrawingArchive#2` | `opacity` | Layout | Opacity of the freehand drawing. |
| `TSD.FreehandDrawingArchive#3` | `animation` | Layout | Freehand-drawing animation settings. |
| `TSD.FreehandDrawingArchive#4` | `last_clamped_scale` | Layout | Last scale value after clamping the drawing to allowed bounds. |

### `TSD.FreehandDrawingContentDescription`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.FreehandDrawingContentDescription#1` | `super` | Layout | Common drawable-content classification inherited by the freehand drawing. |
| `TSD.FreehandDrawingContentDescription#2` | `source_doc_wanted_spacer_shape` | Layout | Whether the source document requested a spacer shape for the freehand drawing. |

### `TSD.FreehandDrawingOpacityCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.FreehandDrawingOpacityCommandArchive#1` | `super` | Layout | Base info-command payload for changing freehand-drawing opacity. |
| `TSD.FreehandDrawingOpacityCommandArchive#2` | `opacity` | Layout | New freehand-drawing opacity. |
| `TSD.FreehandDrawingOpacityCommandArchive#3` | `old_opacity` | Layout | Previous freehand-drawing opacity. |

### `TSD.InsertCaptionOrTitleCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.InsertCaptionOrTitleCommandArchive#1` | `super` | Layout | Base command payload for inserting a caption or title. |
| `TSD.InsertCaptionOrTitleCommandArchive#2` | `drawable_info_id_path` | Layout | UUID path identifying the drawable receiving the label. |
| `TSD.InsertCaptionOrTitleCommandArchive#3` | `caption_or_title_info` | Layout | Reference to the inserted caption or title info object. |
| `TSD.InsertCaptionOrTitleCommandArchive#4` | `added_caption_or_title_uuid` | Layout | Stable UUID assigned to the inserted caption or title. |
| `TSD.InsertCaptionOrTitleCommandArchive#5` | `caption_or_title_kind` | Layout | Inserted label kind (caption or title). |
| `TSD.InsertCaptionOrTitleCommandArchive#6` | `undo_object` | Layout | Undo-object reference for reversing the insertion. |

### `TSD.PencilAnnotationArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.PencilAnnotationArchive#1` | `pencil_annotation_storage` | Layout | Reference to the stored pencil-annotation payload. |

### `TSD.PencilAnnotationSelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.PencilAnnotationSelectionArchive#1` | `pencil_annotation` | Layout | Reference to the selected pencil annotation. |

### `TSD.PencilAnnotationSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.PencilAnnotationSelectionTransformerArchive#1` | `pencil_annotation_uuid` | Layout | Stable UUID of the pencil annotation selected by the transformer. |

### `TSD.PencilAnnotationStorageArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.PencilAnnotationStorageArchive#1` | `attached_location` | Layout | Numeric location code where the annotation is attached. |
| `TSD.PencilAnnotationStorageArchive#2` | `markup_offset` | Layout | Markup offset from the annotation’s attachment location. |
| `TSD.PencilAnnotationStorageArchive#3` | `rasterized_image` | Layout | Data reference for a rasterized rendering of the annotation. |
| `TSD.PencilAnnotationStorageArchive#4` | `legacy_encoded_drawing` | Layout | Data reference for the legacy encoded drawing payload. |
| `TSD.PencilAnnotationStorageArchive#5` | `drawing_path` | Layout | Vector path of the annotation’s drawing strokes. |
| `TSD.PencilAnnotationStorageArchive#6` | `strokes_bounding_box_origin` | Layout | Origin of the strokes’ bounding box. |
| `TSD.PencilAnnotationStorageArchive#7` | `strokes_bounding_box_size` | Layout | Width and height of the strokes’ bounding box. |
| `TSD.PencilAnnotationStorageArchive#8` | `attached_type` | Layout | Numeric attachment-kind selector. |
| `TSD.PencilAnnotationStorageArchive#9` | `original_attached_size` | Layout | Size of the attached target in its original form. |
| `TSD.PencilAnnotationStorageArchive#10` | `percent_of_pa_contained_in_parent_rep` | Layout | Percentage of the pencil annotation contained in the parent representation. |
| `TSD.PencilAnnotationStorageArchive#11` | `text_baselines_touched_count` | Layout | Number of text baselines touched by the annotation. |
| `TSD.PencilAnnotationStorageArchive#12` | `visible_strokes_count` | Layout | Number of visible strokes in the annotation. |
| `TSD.PencilAnnotationStorageArchive#13` | `pen_color` | Layout | Pen color used for the annotation. |
| `TSD.PencilAnnotationStorageArchive#14` | `tool_type` | Layout | Numeric drawing-tool selector. |
| `TSD.PencilAnnotationStorageArchive#15` | `callout_sub_storages` | Layout | References to callout sub-annotation storage records. |
| `TSD.PencilAnnotationStorageArchive#16` | `creation_date` | Layout | Creation date of the pencil annotation. |
| `TSD.PencilAnnotationStorageArchive#17` | `pencil_annotation_drawing_scale` | Layout | Scale used to draw the pencil annotation. |
| `TSD.PencilAnnotationStorageArchive#18` | `compound_annotation_type` | Layout | Numeric selector for the compound-annotation kind. |
| `TSD.PencilAnnotationStorageArchive#19` | `sub_storages` | Layout | References to subordinate annotation storage records. |
| `TSD.PencilAnnotationStorageArchive#20` | `encoded_drawing` | Layout | Data reference for the encoded drawing payload. |
| `TSD.PencilAnnotationStorageArchive#21` | `stroke_points_frame_origin` | Layout | Origin of the coordinate frame containing stroke points. |
| `TSD.PencilAnnotationStorageArchive#22` | `stroke_points_frame_size` | Layout | Width and height of the stroke-points coordinate frame. |
| `TSD.PencilAnnotationStorageArchive#23` | `rendered_frame_origin` | Layout | Origin of the rendered annotation frame. |
| `TSD.PencilAnnotationStorageArchive#24` | `rendered_frame_size` | Layout | Width and height of the rendered annotation frame. |

### `TSD.RemoveCaptionOrTitleCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.RemoveCaptionOrTitleCommandArchive#1` | `super` | Layout | Base command payload for removing a caption or title. |
| `TSD.RemoveCaptionOrTitleCommandArchive#2` | `drawable_info_id_path` | Layout | UUID path identifying the drawable losing the label. |
| `TSD.RemoveCaptionOrTitleCommandArchive#3` | `removed_caption_or_title_info` | Layout | Reference to the removed caption or title info object. |
| `TSD.RemoveCaptionOrTitleCommandArchive#4` | `removed_caption_or_title_uuid` | Layout | Stable UUID of the removed caption or title. |
| `TSD.RemoveCaptionOrTitleCommandArchive#5` | `caption_or_title_kind` | Layout | Removed label kind (caption or title). |

### `TSD.ReplaceAnnotationAuthorCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ReplaceAnnotationAuthorCommandArchive#1` | `super` | Layout | Base command payload for replacing an annotation author. |
| `TSD.ReplaceAnnotationAuthorCommandArchive#2` | `old_annotation_author` | Layout | Previous annotation-author object reference. |
| `TSD.ReplaceAnnotationAuthorCommandArchive#3` | `new_annotation_author` | Layout | Replacement annotation-author object reference. |

### `TSD.SetCaptionOrTitleVisibilityCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.SetCaptionOrTitleVisibilityCommandArchive#1` | `super` | Layout | Base info-command payload for changing caption or title visibility. |
| `TSD.SetCaptionOrTitleVisibilityCommandArchive#2` | `caption_or_title_kind` | Layout | Label kind whose visibility changes (caption or title). |
| `TSD.SetCaptionOrTitleVisibilityCommandArchive#3` | `hidden` | Layout | New hidden state. |
| `TSD.SetCaptionOrTitleVisibilityCommandArchive#4` | `was_hidden` | Layout | Previous hidden state. |

## Groups, selection and object state

### `TSD.CanvasSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.CanvasSelectionTransformerArchive#1` | `transformer_helper` | Layout | UUID-path helper for the transformed canvas selection. |

### `TSD.ContainerInsertChildrenCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ContainerInsertChildrenCommandArchive#1` | `super` | Layout | Base command payload for inserting children into a container. |
| `TSD.ContainerInsertChildrenCommandArchive#2` | `container_id_path` | Layout | UUID path identifying the containing object. |
| `TSD.ContainerInsertChildrenCommandArchive#3` | `children` | Layout | References to the children inserted into the container. |
| `TSD.ContainerInsertChildrenCommandArchive#4` | `args_list` | Layout | Per-child insertion operations, including child identity and index. |
| `TSD.ContainerInsertChildrenCommandArchive#5` | `custom_format_keys` | Layout | UUID keys for custom formats associated with inserted children. |
| `TSD.ContainerInsertChildrenCommandArchive#6` | `undo_object` | Layout | Undo-object reference used to restore the insertion. |

### `TSD.ContainerInsertDrawablesCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ContainerInsertDrawablesCommandArchive#1` | `super` | Layout | Child-insertion command payload specialized for drawable children. |
| `TSD.ContainerInsertDrawablesCommandArchive#2` | `drawables` | Layout | References to the drawables inserted into the container. |

### `TSD.ContainerRemoveChildrenCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ContainerRemoveChildrenCommandArchive#1` | `super` | Layout | Base command payload for removing children from a container. |
| `TSD.ContainerRemoveChildrenCommandArchive#2` | `container_id_path` | Layout | UUID path identifying the containing object. |
| `TSD.ContainerRemoveChildrenCommandArchive#3` | `args_list` | Layout | Per-child removal operations, including child identity and index. |
| `TSD.ContainerRemoveChildrenCommandArchive#4` | `children` | Layout | References to the children removed from the container. |

### `TSD.ContainerRemoveDrawablesCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ContainerRemoveDrawablesCommandArchive#1` | `super` | Layout | Child-removal command payload specialized for drawable children. |

### `TSD.ContainerReorderChildrenCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ContainerReorderChildrenCommandArchive#1` | `super` | Layout | Base command payload for reordering container children. |
| `TSD.ContainerReorderChildrenCommandArchive#2` | `container_id_path` | Layout | UUID path identifying the containing object. |
| `TSD.ContainerReorderChildrenCommandArchive#3` | `args_list` | Layout | Per-child rearrangement operations with source and destination indexes. |

### `TSD.DrawableAccessibilityDescriptionCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.DrawableAccessibilityDescriptionCommandArchive#1` | `super` | Layout | Base info-command payload for changing an accessibility description. |
| `TSD.DrawableAccessibilityDescriptionCommandArchive#2` | `accessibility_description` | Layout | New accessibility description. |
| `TSD.DrawableAccessibilityDescriptionCommandArchive#3` | `old_accessibility_description` | Layout | Previous accessibility description. |

### `TSD.DrawableAspectRatioLockedCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.DrawableAspectRatioLockedCommandArchive#1` | `super` | Layout | Base info-command payload for changing aspect-ratio locking. |
| `TSD.DrawableAspectRatioLockedCommandArchive#2` | `aspect_ratio_locked` | Layout | New aspect-ratio lock state. |
| `TSD.DrawableAspectRatioLockedCommandArchive#3` | `was_aspect_ratio_locked` | Layout | Previous aspect-ratio lock state. |

### `TSD.DrawableContentDescription`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.DrawableContentDescription#1` | `element_kind` | Layout | Numeric content-kind identifier for the drawable. |
| `TSD.DrawableContentDescription#2` | `is_anchored_to_text` | Layout | Whether the drawable is anchored to text. |
| `TSD.DrawableContentDescription#3` | `is_floating_above_text` | Layout | Whether the drawable floats above text. |
| `TSD.DrawableContentDescription#4` | `is_inline_with_text` | Layout | Whether the drawable is inline with text. |

### `TSD.DrawableHyperlinkCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.DrawableHyperlinkCommandArchive#1` | `super` | Layout | Base info-command payload for changing a drawable hyperlink. |
| `TSD.DrawableHyperlinkCommandArchive#2` | `oldhyperlink_url` | Layout | Previous hyperlink URL. |
| `TSD.DrawableHyperlinkCommandArchive#3` | `newhyperlink_url` | Layout | Replacement hyperlink URL. |

### `TSD.DrawableLockCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.DrawableLockCommandArchive#1` | `super` | Layout | Base info-command payload for changing drawable locking. |
| `TSD.DrawableLockCommandArchive#2` | `locked` | Layout | New drawable lock state. |
| `TSD.DrawableLockCommandArchive#3` | `was_locked` | Layout | Previous drawable lock state. |

### `TSD.DrawableSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.DrawableSelectionTransformerArchive#1` | `transformer_helper` | Layout | UUID-path helper for the transformed info collection. |
| `TSD.DrawableSelectionTransformerArchive#2` | `untransformed_drawable_selection` | Layout | Original drawable-selection object before transformation. |

### `TSD.DrawablesCommandGroupArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.DrawablesCommandGroupArchive#1` | `super` | Layout | Base command-group payload for a drawable operation. |
| `TSD.DrawablesCommandGroupArchive#2` | `obsolete_selection` | Layout | Obsolete selection snapshot retained for compatibility. |
| `TSD.DrawablesCommandGroupArchive#3` | `modelforselection` | Layout | Selection-model object reference used by the command. |
| `TSD.DrawablesCommandGroupArchive#4` | `type` | Layout | Command-group kind (constructive, destructive, or in-place). |
| `TSD.DrawablesCommandGroupArchive#5` | `forDrag` | Layout | Whether the command group was created for a drag gesture. |
| `TSD.DrawablesCommandGroupArchive#6` | `archivedselection` | Layout | Archived selection object reference. |

### `TSD.ExteriorTextWrapCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ExteriorTextWrapCommandArchive#1` | `super` | Layout | Base info-command payload for changing exterior text wrap. |
| `TSD.ExteriorTextWrapCommandArchive#3` | `old_exterior_text_wrap` | Layout | Previous exterior text-wrap settings for inverse or undo. |
| `TSD.ExteriorTextWrapCommandArchive#4` | `type` | Layout | New exterior text-wrapping mode selector. |
| `TSD.ExteriorTextWrapCommandArchive#5` | `direction` | Layout | New direction selector for surrounding text. |
| `TSD.ExteriorTextWrapCommandArchive#6` | `fit_type` | Layout | New fit selector for the wrap boundary. |
| `TSD.ExteriorTextWrapCommandArchive#7` | `margin` | Layout | New gap around the wrap boundary. |
| `TSD.ExteriorTextWrapCommandArchive#8` | `alpha_threshold` | Layout | New alpha threshold for the wrap contour. |
| `TSD.ExteriorTextWrapCommandArchive#9` | `is_html_wrap` | Layout | Whether HTML wrapping behavior applies in the new state. |

### `TSD.GroupDrawablesCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.GroupDrawablesCommandArchive#1` | `super` | Layout | Base command payload for grouping drawables. |
| `TSD.GroupDrawablesCommandArchive#2` | `drawables` | Layout | References to the drawables being grouped. |
| `TSD.GroupDrawablesCommandArchive#3` | `group` | Layout | Group object created or acted on by the grouping command. |

### `TSD.GroupSelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.GroupSelectionArchive#1` | `super` | Layout | Base drawable-selection payload for the group selection. |
| `TSD.GroupSelectionArchive#2` | `has_selected_infos_in_non_group_container` | Layout | Whether selected infos occur in a container outside the group. |

### `TSD.GroupSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.GroupSelectionTransformerArchive#1` | `super` | Layout | Drawable-selection transformer payload specialized for groups. |

### `TSD.GroupUngroupInformativeCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.GroupUngroupInformativeCommandArchive#1` | `super` | Layout | Base command payload for the informative group or ungroup operation. |
| `TSD.GroupUngroupInformativeCommandArchive#2` | `removed_infos` | Layout | References to infos removed by the operation. |
| `TSD.GroupUngroupInformativeCommandArchive#3` | `inserted_infos` | Layout | References to infos inserted by the operation. |
| `TSD.GroupUngroupInformativeCommandArchive#4` | `command_type` | Layout | Operation kind (group or ungroup). |

### `TSD.InfoCollectionSelectionTransformerHelperArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.InfoCollectionSelectionTransformerHelperArchive#1` | `info_uuid_path_list` | Layout | UUID paths for the infos transformed into a selection. |

### `TSD.InfoCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.InfoCommandArchive#1` | `super` | Layout | Base command payload for an info-object operation. |
| `TSD.InfoCommandArchive#2` | `info_id_path` | Layout | UUID path identifying the target info object. |

### `TSD.InfoGeometryCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.InfoGeometryCommandArchive#1` | `super` | Layout | Base info-command payload for a geometry change. |
| `TSD.InfoGeometryCommandArchive#2` | `newGeometry` | Layout | New geometry snapshot. |
| `TSD.InfoGeometryCommandArchive#3` | `oldGeometry` | Layout | Previous geometry snapshot for inverse or undo. |
| `TSD.InfoGeometryCommandArchive#4` | `matchObjectPlaceholderGeometry` | Layout | Whether to match the object’s placeholder geometry when applying the change. |
| `TSD.InfoGeometryCommandArchive#5` | `oldMatchObjectPlaceholderGeometry` | Layout | Previous value of the placeholder-geometry matching flag. |
| `TSD.InfoGeometryCommandArchive#6` | `shouldTriggerRtuAnimation` | Layout | Whether the geometry change should trigger the RTU animation. |
| `TSD.InfoGeometryCommandArchive#7` | `initiatedOnWeb` | Layout | Whether the geometry change originated on the web client. |

### `TSD.ShapeSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ShapeSelectionTransformerArchive#1` | `super` | Layout | Drawable-selection transformer payload specialized for shapes. |

### `TSD.UndoObjectArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.UndoObjectArchive#1` | `objects` | Layout | Object references captured by this undo record. |
| `TSD.UndoObjectArchive#2` | `stylesheet` | Layout | Stylesheet reference captured or restored with the objects. |
| `TSD.UndoObjectArchive#3` | `keys` | Layout | Keys naming the captured object groups or properties. Paired with counts. |
| `TSD.UndoObjectArchive#4` | `counts` | Layout | Counts corresponding to keys, describing grouped object cardinalities. |

### `TSD.UngroupGroupCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.UngroupGroupCommandArchive#1` | `super` | Layout | Base command payload for ungrouping a group. |
| `TSD.UngroupGroupCommandArchive#2` | `drawables` | Layout | References to the drawables released from the group. |
| `TSD.UngroupGroupCommandArchive#3` | `group` | Layout | Group object being removed or undone. |
