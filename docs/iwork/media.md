# Images, sound and video

A media object combines a [drawable](drawing.md), a style reference and
zero or more assets. Resolve a `TSP.DataReference` through the [data
directory](package.md) in package metadata. A `TSP.Reference` instead
names an object. Legacy fields beginning with `database_` use the
second representation. A data ID is meaningful only in its package.

## From an image to its pixels

In `test-data/iwork/numbers/image-adjustments-direct-resaved.numbers`,
the type 3005 image has a 600 × 450 frame, a 600 × 450 original size,
and a 1024 × 768 natural size. These sizes need not agree. Its tag 11
selects data ID 16. The entry in `TSP.PackageMetadata#4` with
`identifier = 16` gives the actual filename under `Data/`. The logical
preferred name may lack the numeric suffix. Follow the same route for
IDs 17, 18 and 19, respectively the thumbnail, adjusted image and
adjusted thumbnail. The four references coexist.

`TSP.DataInfo#18` measures the resource bytes after ZIP decompression.
For instance, in `test-data/iwork/keynote/basic.key` data ID 9071
has length 49,675 bytes. A theme entry such as 6273 can have a digest
and a document resource locator with an empty filename and no local
length. A missing length and a stored length of zero are different.
`links` reads the declared length, preferred filename, stored filename
and document resource locator without opening the resource. For example,
data ID 9 in the Pages document below has the preferred name
`tile_paper_medgray.jpg`, an explicitly empty local name and locator
`ginger/00b_theme/tile_paper_medgray`. Using the preferred name to invent
a ZIP path would report a missing file for this theme preset.

```sh
python3 -m tools.iwork links test-data/iwork/keynote/basic.key --kind data --json
python3 -m tools.iwork links test-data/iwork/pages/audio-playback-native-resaved.pages --kind data --target 9
```

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ImageArchive#1` | `super` | Native | Geometry, parent and common drawing properties. |
| `TSD.ImageArchive#2` | `database_data` | Layout | Older object reference for the image. |
| `TSD.ImageArchive#3` | `style` | Native | Reference to a type 3016 media style. |
| `TSD.ImageArchive#4` | `originalSize` | Native | Original layout extent separate from the current drawable extent. |
| `TSD.ImageArchive#5` | `mask` | Native | Optional crop object, type 3006. Its drawable points back to this image. |
| `TSD.ImageArchive#6` | `database_thumbnailData` | Layout | Older object reference for the thumbnail. |
| `TSD.ImageArchive#7` | `flags` | Native | Image flag word. Preserve bits with unknown meanings. |
| `TSD.ImageArchive#8` | `database_originalData` | Layout | Older object reference for the original asset. |
| `TSD.ImageArchive#9` | `naturalSize` | Native | Natural extent, matching source pixel dimensions for raster images. |
| `TSD.ImageArchive#10` | `instantAlphaPath` | Layout | Instant Alpha selection path. |
| `TSD.ImageArchive#11` | `data` | Native | Primary asset ID. Reading the unadjusted asset can yield a different image from the rendered page. |
| `TSD.ImageArchive#12` | `thumbnailData` | Native | Smaller rendition with its own asset ID. |
| `TSD.ImageArchive#13` | `originalData` | Layout | Optional original asset retained independently of the primary rendition. |
| `TSD.ImageArchive#14` | `imageAdjustments` | Native | Editable, non-destructive adjustments. |
| `TSD.ImageArchive#15` | `adjustedImageData` | Native | Full adjusted rendition. |
| `TSD.ImageArchive#16` | `thumbnailAdjustedImageData` | Native | Smaller adjusted rendition. |
| `TSD.ImageArchive#17` | `enhancedImageData` | Layout | Separate enhanced rendition. |
| `TSD.ImageArchive#18` | `interpretsUntaggedImageDataAsGeneric` | Native | Switch for interpreting untagged image data in a generic color space. |
| `TSD.ImageArchive#19` | `traced_path` | Native | Traced outline. A full rectangle can span the natural image dimensions. |
| `TSD.ImageArchive#20` | `attribution` | Layout | Source attribution for this image. |
| `TSD.ImageArchive#21` | `should_trace_pdf_content` | Layout | Request tracing of PDF content. |
| `TSD.ImageArchive#22` | `background_removed` | Layout | Background removal flag. |
| `TSD.ImageArchive#23` | `originalSVGData` | Layout | Data reference to the original SVG. Resolve it through the inventory like other assets. |
| `TSD.ImageArchive#100` | `equation_source_old` | Layout | Legacy equation source extension. |
| `TSD.ImageArchive#101` | `equation_text_properties` | Layout | Text properties for equation rendering. |
| `TSD.ImageArchive#102` | `equation_depth` | Layout | Equation depth for placement relative to a baseline. |
| `TSD.ImageArchive#103` | `equation_source_text` | Layout | Textual equation source. |
| `TSD.ImageArchive#200` | `gallery_info` | Layout | Gallery extension with item references and a caption policy. |
| `TSD.ImageArchive#300` | `web_video_info` | Layout | Web video extension that can supply a URL and a poster. |

Under `TSP.DataInfo#10`, the image extension has tag 100 on
`TSP.DataAttributes`. Preserve the difference between missing metadata
and a known dimension of zero.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ImageDataAttributes#1` | `pixel_size` | Native | Pixel dimensions for this particular resource. |
| `TSD.ImageDataAttributes#2` | `image_is_srgb` | Layout | Explicit sRGB indication. |
| `TSD.ImageDataAttributes#3` | `should_be_interpreted_as_generic_if_untagged` | Native | Fallback interpretation of an asset with no embedded color tag. Can differ between document and theme assets. |

### Cropping

A masked image has at least three coordinate systems. The source
image has natural dimensions. Its drawable places and scales it. The
mask has a second drawable, plus a path expressed in the path source's
own coordinates. For a rectangular crop, an 860 × 880 mask can clip a
much larger source. Resizing the frame alone need not change the crop.
The reverse parent reference creates a graph cycle.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.MaskArchive#1` | `super` | Native | Independent mask geometry with the containing image as parent. |
| `TSD.MaskArchive#2` | `pathsource` | Native | Boundary of the visible region, including a possible Bézier path and its natural size. |

### Adjustments

Tags 1 through 12 are floating point values. The image above has
exposure 0.5, saturation approximately −0.4 and sharpness 0.25. The
exposure and saturation controls therefore accept values on different
sides of zero. The examples establish neither a universal slider range
nor the order of the rendering operations. A rewrite of just the control
values can leave stale adjusted image bytes.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.ImageAdjustmentsArchive#1` | `exposure` | Native | Exposure adjustment. |
| `TSD.ImageAdjustmentsArchive#2` | `saturation` | Native | Saturation change. Negative values occur in saved images. |
| `TSD.ImageAdjustmentsArchive#3` | `contrast` | Layout | Contrast change. |
| `TSD.ImageAdjustmentsArchive#4` | `highlights` | Layout | Adjustment of bright tones. |
| `TSD.ImageAdjustmentsArchive#5` | `shadows` | Layout | Adjustment of dark tones. |
| `TSD.ImageAdjustmentsArchive#6` | `sharpness` | Native | Sharpening amount. |
| `TSD.ImageAdjustmentsArchive#7` | `denoise` | Layout | Noise reduction amount. |
| `TSD.ImageAdjustmentsArchive#8` | `temperature` | Layout | White balance temperature adjustment. |
| `TSD.ImageAdjustmentsArchive#9` | `tint` | Layout | White balance tint adjustment. |
| `TSD.ImageAdjustmentsArchive#10` | `bottom_level` | Layout | Lower level endpoint. |
| `TSD.ImageAdjustmentsArchive#11` | `top_level` | Layout | Upper level endpoint. |
| `TSD.ImageAdjustmentsArchive#12` | `gamma` | Layout | Gamma adjustment. |
| `TSD.ImageAdjustmentsArchive#13` | `enhance` | Native | Automatic enhancement switch, separate from individual adjustment amounts. |
| `TSD.ImageAdjustmentsArchive#14` | `represents_sage_adjustments` | Native | Adjustment representation flag. False can accompany explicit exposure and sharpness. |

## Audio and video

Type 3007 represents both. In
`test-data/iwork/numbers/audio-playback-native-resaved.numbers`, the
movie has `audioOnly = true`, a data reference to ID 16, zero original
and natural dimensions, volume 0.5, and loop value 1. Its playback
interval ends at approximately 0.9053061 seconds. A soundtrack need
not have a poster. Keynote's live video can have a poster and no
stored movie at all.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.MovieArchive#1` | `super` | Native | Common drawable information, including any attached comment. |
| `TSD.MovieArchive#2` | `database_movieData` | Layout | Older object reference to playback data. |
| `TSD.MovieArchive#3` | `startTime` | Native | Start of the playback window in seconds. |
| `TSD.MovieArchive#4` | `endTime` | Native | End position in seconds. Subtract the start to get a window length. |
| `TSD.MovieArchive#5` | `posterTime` | Native | Time position for the poster frame in seconds. |
| `TSD.MovieArchive#6` | `loopOptionAsInteger` | Layout | Legacy integer loop setting. |
| `TSD.MovieArchive#7` | `volume` | Native | Playback gain. A saved value of 0.5 can coexist with track preferred volume 1. |
| `TSD.MovieArchive#8` | `autoPlay` | Layout | Legacy autoplay switch. |
| `TSD.MovieArchive#9` | `audioOnly` | Native | Audio-only content flag. |
| `TSD.MovieArchive#10` | `database_posterImageData` | Layout | Older object reference to the poster. |
| `TSD.MovieArchive#11` | `database_audioOnlyImageData` | Layout | Older object reference to the image for an audio-only item. |
| `TSD.MovieArchive#12` | `playableState` | Layout | Encoded playable state. Preserve unknown codes. |
| `TSD.MovieArchive#13` | `flags` | Native | Flags shared with the movie representation. Individual bits are unresolved. |
| `TSD.MovieArchive#14` | `movieData` | Native | Data ID for the media stream, including an audio-only file. |
| `TSD.MovieArchive#15` | `posterImageData` | Native | Data ID for the poster, which can also represent a camera placeholder. |
| `TSD.MovieArchive#16` | `audioOnlyImageData` | Layout | Optional picture for audio-only content. |
| `TSD.MovieArchive#17` | `movieRemoteURL` | Layout | Remote movie URL. Record it as metadata without fetching it. |
| `TSD.MovieArchive#18` | `streaming` | Native | Streaming switch. A local audio file can explicitly store false. |
| `TSD.MovieArchive#19` | `style` | Native | Type 3016 media style reference. |
| `TSD.MovieArchive#20` | `originalSize` | Native | Original layout size. Both axes can be zero on an audio object. |
| `TSD.MovieArchive#21` | `naturalSize` | Native | Natural media size. It can differ from the drawable icon size. |
| `TSD.MovieArchive#22` | `importedAuxiliaryMovieData` | Layout | Auxiliary movie resource retained during import. |
| `TSD.MovieArchive#23` | `poster_image_generated_with_alpha_support` | Native | Whether poster generation supported alpha. |
| `TSD.MovieArchive#24` | `loop_option` | Native | Loop enumeration. Zero is None, 1 is Repeat, 2 is BackAndForth. |
| `TSD.MovieArchive#25` | `imported_auxiliary_movie_data_original_filename` | Layout | Source filename for auxiliary imported media. |
| `TSD.MovieArchive#26` | `attribution` | Layout | Source attribution. |
| `TSD.MovieArchive#27` | `nativeAudioRecording` | Layout | Native recording indicator. |
| `TSD.MovieArchive#28` | `playsAcrossSlides` | Native | Cross-slide playback flag. Shared audio records can retain this flag in Numbers. |
| `TSD.MovieArchive#29` | `fingerprint` | Native | Track summary with sample identities and original timing. |
| `TSD.MovieArchive#30` | `is_live_video` | Native | Live-video switch. Check the live video extension before requiring a playback asset. |
| `TSD.MovieArchive#100` | `live_video_info` | Native | Keynote live-video configuration. |
| `TSD.MovieArchive#200` | `object_3D_info` | Layout | Three-dimensional object extension with its own data and thumbnail references. |

### Track timing

The fingerprint describes source media. It can survive changes to
playback volume or the selected playback interval. Each time is a signed
numerator divided by a timescale in ticks per second. Check the validity
bit and require a positive timescale first. In the audio example, the
start is `0 / 1` and the duration is `9981 / 11025` seconds. A two-second
clip can instead use `96000 / 48000`. Preserve the rational representation
to avoid rounding to the playback window's binary32 precision.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.MovieFingerprint#1` | `tracks` | Native | Per-track descriptions. Do not collapse multiple tracks into one duration. |
| `TSD.MovieFingerprint#2` | `version` | Native | Version vector, including a packed sequence of 1, 0, 0. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.MovieFingerprintTrack#1` | `media_type` | Native | Track kind such as `soun` for sound. |
| `TSD.MovieFingerprintTrack#2` | `enabled` | Native | Whether the track participates in playback. |
| `TSD.MovieFingerprintTrack#3` | `total_sample_data_length` | Native | Sample data byte count, which excludes container overhead. |
| `TSD.MovieFingerprintTrack#4` | `sample_data_digest_string` | Native | Digest text for sample data. The package digest separately covers a materialized asset. |
| `TSD.MovieFingerprintTrack#5` | `time_range_start_value` | Native | Numerator for the start time. |
| `TSD.MovieFingerprintTrack#6` | `time_range_start_timescale` | Native | Units per second for the start time. |
| `TSD.MovieFingerprintTrack#7` | `time_range_start_is_valid` | Native | Validity of the start time. |
| `TSD.MovieFingerprintTrack#8` | `time_range_duration_value` | Native | Numerator for duration. |
| `TSD.MovieFingerprintTrack#9` | `time_range_duration_timescale` | Native | Units per second for duration, independent of tag 6. |
| `TSD.MovieFingerprintTrack#10` | `time_range_duration_is_valid` | Native | Validity of duration. |
| `TSD.MovieFingerprintTrack#11` | `natural_size` | Native | Native track extent. A sound track can store zero on both axes. |
| `TSD.MovieFingerprintTrack#12` | `preferred_transform_a` | Native | Affine coefficient a multiplying x in the horizontal result. |
| `TSD.MovieFingerprintTrack#13` | `preferred_transform_b` | Native | Affine coefficient b multiplying x in the vertical result. |
| `TSD.MovieFingerprintTrack#14` | `preferred_transform_c` | Native | Affine coefficient c multiplying y in the horizontal result. |
| `TSD.MovieFingerprintTrack#15` | `preferred_transform_d` | Native | Affine coefficient d multiplying y in the vertical result. |
| `TSD.MovieFingerprintTrack#16` | `preferred_transform_tx` | Native | Horizontal translation of the preferred track transform. |
| `TSD.MovieFingerprintTrack#17` | `preferred_transform_ty` | Native | Vertical translation of the preferred track transform. |
| `TSD.MovieFingerprintTrack#18` | `preferred_volume` | Native | Track's preferred gain, independent of the user's movie volume. |
| `TSD.MovieFingerprintTrack#19` | `language_code` | Native | Language code for this track. |
| `TSD.MovieFingerprintTrack#20` | `extended_language_tag` | Layout | Extended language tag for this track. |

### Keynote live video

In `test-data/iwork/keynote/basic.key`, a live-video placeholder carries
a poster, scale 1, offset (0, 0), mask kind 0 and corner radius 18.
A camera source UUID may be absent even on a placeholder. Do not use
the UUID as a file path or a media ID.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.LiveVideoInfo#1` | `source_id` | Native | Source UUID when assigned. |
| `KN.LiveVideoInfo#2` | `is_placeholder` | Native | Indicates a placeholder for live video. |
| `KN.LiveVideoInfo#3` | `scale` | Native | Video scaling factor. |
| `KN.LiveVideoInfo#4` | `normalized_offset` | Native | Normalized source offset, independent of the drawable position. |
| `KN.LiveVideoInfo#5` | `mask_kind` | Native | Mask shape selector. Keep unrecognized numeric values. |
| `KN.LiveVideoInfo#6` | `mask_corner_radius` | Native | Corner radius associated with the mask. |
| `KN.LiveVideoInfo#7` | `background_kind` | Layout | Background mode selector. |
| `KN.LiveVideoInfo#8` | `background_fill` | Layout | Fill definition for the video background. |

## Media styles

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.MediaStyleArchive#1` | `super` | Native | Style identity, style sheet and parent style. |
| `TSD.MediaStyleArchive#10` | `override_count` | Native | Saved override count for this style. |
| `TSD.MediaStyleArchive#11` | `media_properties` | Native | Visual properties layered over the inherited style. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.MediaStylePropertiesArchive#1` | `stroke` | Native | Stroke along the media boundary. |
| `TSD.MediaStylePropertiesArchive#2` | `opacity` | Native | Overall opacity. |
| `TSD.MediaStylePropertiesArchive#3` | `shadow` | Native | Shadow parameters. |
| `TSD.MediaStylePropertiesArchive#4` | `reflection` | Native | Reflection parameters. |
