# Keynote motion backgrounds

A theme can include an entire gallery of animated backgrounds even when
all slides use static fills. There are two separate questions.

1. **Available presets.** Start at the presentation theme and follow
   `KN.ThemeArchive#10` to type 26 style objects.
2. **Applied style.** Resolve the slide style, then read
   `KN.SlideStyleArchive#11`, `KN.SlideStylePropertiesArchive#1`
   and the `TSD.FillArchive#200` extension. Its tag 1 references
   the motion style. This path follows the declared layout. Presence
   of a preset in the theme alone does not activate it.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.MotionBackgroundFillArchive#1` | `motion_background_style` | Layout | Reference from a motion fill to the background style. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.MotionBackgroundStyleArchive#1` | `super` | Native | Common style information, including the style name, identifier and stylesheet reference. |
| `KN.MotionBackgroundStyleArchive#10` | `override_count` | Native | Override count. In the examples below it equals the number of fields present directly inside tag 11. |
| `KN.MotionBackgroundStyleArchive#11` | `slide_properties` | Native | Embedded property set for the background generator. |
| `KN.MotionBackgroundStyleArchive#12` | `poster_frame_data` | Layout | Optional data reference for a poster frame. |

## White and Basic White presets

Each row names a generator string, a preset label, the stored override
count and the number of color stops in the embedded gradient. The
generator string is distinct from the preset label and from the style ID.

| Generator | Preset | Overrides | Stops |
| --- | --- | --- | --- |
| `KNGradientLinearBase` | Rainbow | 12 | 6 |
| `KNGradientLinearBase` | Neon Splash | 13 | 2 |
| `KNGradientLinearBase` | Flamingo | 13 | 2 |
| `KNGradientTerrainBase` | Ocean Floor | 31 | 3 |
| `KNGradientTerrainBase` | Snow Day | 31 | 4 |
| `KNGradientTerrainBase` | Nebula | 31 | 5 |
| `KNGradientTerrainBase` | Black Smoke | 31 | 5 |
| `KNGradientTerrainFlyover` | Jade Cliffs | 31 | 4 |
| `KNGradientTerrainFlyover` | Sunset Dunes | 31 | 4 |
| `KNGradientTerrainFlyover` | Purple Vista | 31 | 4 |
| `KNGradientDiffusionBase` | Neptune | 15 | 4 |
| `KNGradientDiffusionBase` | Poolside | 15 | 3 |
| `KNGraphicSpheresBase` | Lime Juice | 19 | 5 |
| `KNGraphicSpheresBase` | Lava Lamp | 18 | 5 |
| `KNWavesBase` | Stormy Seas | 22 | 4 |
| `KNWavesBase` | Morning Surf | 22 | 3 |
| `KNWavesSymmetrical` | Solar Flare | 22 | 4 |
| `KNWavesSymmetrical` | Cool Breeze | 22 | 4 |

Rainbow, for example, has fields 1, 3, 11, 30, 32, 44, 64, 70,
86, 91, 92 and 95. Its count includes the generator name, the
gradient as one field and brightness explicitly set to zero. A
reader that counts only nonzero numbers, or expands the gradient
before counting, will disagree with the saved value.

## Property fields

The following names and values identify parameters to preserve. The
precise sampling equations, units of procedural time, and composition
order are unresolved. A value such as 88 for speed cannot by itself
establish a playback duration. Numeric examples below are rounded for
readability. The double fields are little-endian binary64 values even
when their precision resembles a binary32 input.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.MotionBackgroundStylePropertiesArchive#1` | `background_name` | Native | Generator identifier, for example KNGradientLinearBase. |
| `KN.MotionBackgroundStylePropertiesArchive#2` | `variant` | Layout | Generator variant selector. |
| `KN.MotionBackgroundStylePropertiesArchive#3` | `color_gradient` | Native | Embedded fill containing the gradient. Count stops in its gradient message. |
| `KN.MotionBackgroundStylePropertiesArchive#10` | `random_number_seed` | Layout | Random seed for a repeatable procedural pattern. |
| `KN.MotionBackgroundStylePropertiesArchive#11` | `color_blur_sigma` | Native | Blur sigma for the color field. Rainbow stores 128. |
| `KN.MotionBackgroundStylePropertiesArchive#12` | `noise_amplitude` | Native | Magnitude of the noise component. Ocean Floor stores approximately 2.68. |
| `KN.MotionBackgroundStylePropertiesArchive#13` | `noise_octaves` | Native | Octave control for noise. Values such as 2.5 show that this field is continuous. |
| `KN.MotionBackgroundStylePropertiesArchive#14` | `noise_scale` | Native | Overall noise scale. Lime Juice uses approximately 5.025. |
| `KN.MotionBackgroundStylePropertiesArchive#15` | `noise_speed` | Native | Noise animation rate. Zero and nonzero values occur. |
| `KN.MotionBackgroundStylePropertiesArchive#16` | `color_palette_offset` | Native | Offset into the color palette. Zero can be explicit. |
| `KN.MotionBackgroundStylePropertiesArchive#17` | `zoom` | Native | Generator zoom. Lime Juice uses 90. |
| `KN.MotionBackgroundStylePropertiesArchive#18` | `invert` | Layout | Whether the generator is inverted. |
| `KN.MotionBackgroundStylePropertiesArchive#19` | `blend_mode` | Native | Blend mode as a string, including Hard Light, Soft Light and Multiply. |
| `KN.MotionBackgroundStylePropertiesArchive#20` | `source_blend_factor` | Layout | Blending factor for the source layer. |
| `KN.MotionBackgroundStylePropertiesArchive#21` | `dest_blend_factor` | Layout | Blending factor for the destination layer. |
| `KN.MotionBackgroundStylePropertiesArchive#22` | `motion` | Layout | Motion selector string. |
| `KN.MotionBackgroundStylePropertiesArchive#23` | `background_color` | Native | Base color for compositing, encoded as a shared color message. |
| `KN.MotionBackgroundStylePropertiesArchive#24` | `foreground_color` | Layout | Foreground layer color. |
| `KN.MotionBackgroundStylePropertiesArchive#25` | `line_color` | Layout | Color of lines in the pattern. |
| `KN.MotionBackgroundStylePropertiesArchive#26` | `point_color` | Layout | Color of generated points. |
| `KN.MotionBackgroundStylePropertiesArchive#27` | `alpha` | Layout | Generator alpha value. Retain separately from tag 57. |
| `KN.MotionBackgroundStylePropertiesArchive#28` | `border` | Layout | Border parameter. |
| `KN.MotionBackgroundStylePropertiesArchive#29` | `blend` | Layout | Blend parameter, separate from the mode string. |
| `KN.MotionBackgroundStylePropertiesArchive#30` | `brightness` | Native | Brightness control. An explicit zero contributes to Rainbow's override count. |
| `KN.MotionBackgroundStylePropertiesArchive#31` | `border_lightness` | Layout | Border lightness control. |
| `KN.MotionBackgroundStylePropertiesArchive#32` | `contrast` | Native | Contrast. Rainbow stores approximately 0.856545. |
| `KN.MotionBackgroundStylePropertiesArchive#33` | `damping` | Layout | Damping parameter for motion. |
| `KN.MotionBackgroundStylePropertiesArchive#34` | `density` | Native | Pattern density. Solar Flare stores 4. |
| `KN.MotionBackgroundStylePropertiesArchive#35` | `diffuse_power` | Layout | Diffuse lighting exponent. |
| `KN.MotionBackgroundStylePropertiesArchive#36` | `distortion` | Layout | Distortion magnitude. |
| `KN.MotionBackgroundStylePropertiesArchive#37` | `entropy` | Layout | Entropy control. |
| `KN.MotionBackgroundStylePropertiesArchive#38` | `exposure` | Layout | Exposure control. |
| `KN.MotionBackgroundStylePropertiesArchive#39` | `filter` | Layout | Filter parameter. |
| `KN.MotionBackgroundStylePropertiesArchive#40` | `fog_distance` | Native | Fog distance parameter in terrain presets. |
| `KN.MotionBackgroundStylePropertiesArchive#41` | `fog_power` | Native | Fog power parameter. Ocean Floor stores approximately 5.984. |
| `KN.MotionBackgroundStylePropertiesArchive#42` | `gamma` | Native | Generator gamma control. The separate color adjustment uses tag 91. |
| `KN.MotionBackgroundStylePropertiesArchive#43` | `grain_amount` | Layout | Grain amount control. |
| `KN.MotionBackgroundStylePropertiesArchive#44` | `grain_intensity` | Native | Grain intensity. Rainbow stores 0.5. |
| `KN.MotionBackgroundStylePropertiesArchive#45` | `hue` | Layout | Generator hue. |
| `KN.MotionBackgroundStylePropertiesArchive#46` | `lightness` | Layout | Generator lightness. |
| `KN.MotionBackgroundStylePropertiesArchive#47` | `line_alpha` | Layout | Alpha for generated lines. |
| `KN.MotionBackgroundStylePropertiesArchive#48` | `line_center` | Layout | Line-center parameter. |
| `KN.MotionBackgroundStylePropertiesArchive#49` | `line_fade` | Layout | Line fading parameter. |
| `KN.MotionBackgroundStylePropertiesArchive#50` | `line_fade_power` | Layout | Exponent for line fading. |
| `KN.MotionBackgroundStylePropertiesArchive#51` | `line_length` | Layout | Line length parameter. |
| `KN.MotionBackgroundStylePropertiesArchive#52` | `line_width` | Layout | Line width parameter. |
| `KN.MotionBackgroundStylePropertiesArchive#53` | `noise_size_scale` | Layout | Scale applied to noise size. |
| `KN.MotionBackgroundStylePropertiesArchive#54` | `noise_size_weight` | Layout | Weight applied to noise size. |
| `KN.MotionBackgroundStylePropertiesArchive#55` | `noise_variance` | Layout | Noise variance. |
| `KN.MotionBackgroundStylePropertiesArchive#56` | `offset` | Native | Generator offset. Wave presets can store a fractional value. |
| `KN.MotionBackgroundStylePropertiesArchive#57` | `motion_background_opacity` | Native | Overall motion background opacity. Lime Juice uses 0.52. |
| `KN.MotionBackgroundStylePropertiesArchive#58` | `point_depth_alpha` | Layout | Depth-dependent point alpha. |
| `KN.MotionBackgroundStylePropertiesArchive#59` | `point_size` | Layout | Point size. |
| `KN.MotionBackgroundStylePropertiesArchive#60` | `radius` | Layout | Radius parameter. |
| `KN.MotionBackgroundStylePropertiesArchive#61` | `refraction` | Layout | Refraction parameter. |
| `KN.MotionBackgroundStylePropertiesArchive#62` | `resolution` | Native | Generator resolution. The sphere presets can carry 200. |
| `KN.MotionBackgroundStylePropertiesArchive#63` | `saturation` | Native | Generator saturation. Values greater than 1 occur. |
| `KN.MotionBackgroundStylePropertiesArchive#64` | `scale` | Native | Generator scale. Rainbow stores approximately 1.4205. |
| `KN.MotionBackgroundStylePropertiesArchive#65` | `shadow_alpha` | Layout | Shadow alpha. |
| `KN.MotionBackgroundStylePropertiesArchive#66` | `shadow_angle` | Layout | Shadow angle. |
| `KN.MotionBackgroundStylePropertiesArchive#67` | `shadow_offset` | Layout | Shadow offset. |
| `KN.MotionBackgroundStylePropertiesArchive#68` | `shadow_scale` | Layout | Shadow scale. |
| `KN.MotionBackgroundStylePropertiesArchive#69` | `shadow_value` | Layout | Shadow value parameter. |
| `KN.MotionBackgroundStylePropertiesArchive#70` | `speed` | Native | Animation speed. Lime Juice uses 88 and Rainbow approximately 41.57. |
| `KN.MotionBackgroundStylePropertiesArchive#71` | `texture_power` | Layout | Texture power parameter. |
| `KN.MotionBackgroundStylePropertiesArchive#72` | `time` | Native | Time parameter. Terrain flyover presets can store a fractional time. |
| `KN.MotionBackgroundStylePropertiesArchive#73` | `draw_points` | Layout | Whether points are drawn. |
| `KN.MotionBackgroundStylePropertiesArchive#74` | `draw_lines` | Native | Whether lines are drawn. An explicit false is a stored override. |
| `KN.MotionBackgroundStylePropertiesArchive#75` | `draw_shadows` | Layout | Whether shadows are drawn. |
| `KN.MotionBackgroundStylePropertiesArchive#76` | `pixels_per_division` | Native | Pixel count per division. A terrain flyover example stores 16. |
| `KN.MotionBackgroundStylePropertiesArchive#77` | `symmetry` | Native | Symmetry flag. True for Solar Flare and false for Stormy Seas. |
| `KN.MotionBackgroundStylePropertiesArchive#78` | `lock_focus` | Native | Focus lock flag. True and false both occur in wave presets. |
| `KN.MotionBackgroundStylePropertiesArchive#79` | `amplitude` | Native | Wave amplitude. Solar Flare uses 10. |
| `KN.MotionBackgroundStylePropertiesArchive#80` | `envelope` | Native | Envelope parameter for the waves. |
| `KN.MotionBackgroundStylePropertiesArchive#81` | `y_offset` | Native | Vertical offset. Stored values include zero and negative numbers. |
| `KN.MotionBackgroundStylePropertiesArchive#82` | `focus` | Native | Focus parameter in the wave generator. |
| `KN.MotionBackgroundStylePropertiesArchive#83` | `blur` | Native | Blur parameter. Distinct from color blur sigma at tag 11. |
| `KN.MotionBackgroundStylePropertiesArchive#84` | `grain_speed` | Native | Grain animation rate. |
| `KN.MotionBackgroundStylePropertiesArchive#85` | `mesh_color` | Layout | Color of the generator's mesh. |
| `KN.MotionBackgroundStylePropertiesArchive#86` | `angle` | Native | Directional angle. The linear generator uses values including 33.7 and 135. |
| `KN.MotionBackgroundStylePropertiesArchive#87` | `mesh_line_width` | Layout | Width of mesh lines. |
| `KN.MotionBackgroundStylePropertiesArchive#88` | `delta_time` | Layout | Increment in procedural time. |
| `KN.MotionBackgroundStylePropertiesArchive#89` | `time_start` | Layout | Initial time parameter. |
| `KN.MotionBackgroundStylePropertiesArchive#90` | `color_contrast` | Native | Color contrast adjustment. |
| `KN.MotionBackgroundStylePropertiesArchive#91` | `color_gamma` | Native | Color gamma adjustment. Rainbow uses approximately 0.97322. |
| `KN.MotionBackgroundStylePropertiesArchive#92` | `color_saturation` | Native | Color saturation adjustment. Rainbow stores 1.5. |
| `KN.MotionBackgroundStylePropertiesArchive#93` | `color_brightness` | Native | Color brightness adjustment. Zero occurs explicitly. |
| `KN.MotionBackgroundStylePropertiesArchive#94` | `color_hue` | Native | Color hue adjustment. Zero occurs explicitly. |
| `KN.MotionBackgroundStylePropertiesArchive#95` | `color_vibrance` | Native | Color vibrance adjustment. Rainbow stores 1.5. |
| `KN.MotionBackgroundStylePropertiesArchive#96` | `noise_movement` | Native | Movement of the noise pattern. Examples include −100 and 100. |
| `KN.MotionBackgroundStylePropertiesArchive#97` | `power` | Native | Generator power. Purple Vista uses 32. |
| `KN.MotionBackgroundStylePropertiesArchive#98` | `threshold` | Native | Generator threshold. Purple Vista uses 15. |
| `KN.MotionBackgroundStylePropertiesArchive#99` | `noise_scale_horizontal` | Native | Horizontal noise scale. Purple Vista uses 5.5. |
| `KN.MotionBackgroundStylePropertiesArchive#100` | `noise_scale_vertical` | Native | Vertical noise scale. Separate from the horizontal value even when the numbers match. |
| `KN.MotionBackgroundStylePropertiesArchive#101` | `noise_gain` | Native | Gain of the noise function. A value of 0.5 occurs. |
| `KN.MotionBackgroundStylePropertiesArchive#102` | `noise_lacunarity` | Native | Lacunarity of the noise function. A value of 2 occurs. |
| `KN.MotionBackgroundStylePropertiesArchive#103` | `instance_count` | Layout | Number of repeated instances. |
| `KN.MotionBackgroundStylePropertiesArchive#104` | `extrusion` | Layout | Extrusion amount for a three-dimensional pattern. |
| `KN.MotionBackgroundStylePropertiesArchive#105` | `noise_offset` | Layout | Noise offset. |
| `KN.MotionBackgroundStylePropertiesArchive#106` | `color_hue_offset` | Layout | Offset for the color hue. |
| `KN.MotionBackgroundStylePropertiesArchive#107` | `shadow_hue` | Layout | Shadow hue. |
| `KN.MotionBackgroundStylePropertiesArchive#108` | `shadow_hue_offset` | Layout | Shadow hue offset. |
| `KN.MotionBackgroundStylePropertiesArchive#109` | `shadow_saturation` | Layout | Shadow saturation. |
| `KN.MotionBackgroundStylePropertiesArchive#110` | `shadow_brightness` | Layout | Shadow brightness. |
| `KN.MotionBackgroundStylePropertiesArchive#111` | `shadow_intensity` | Layout | Shadow intensity. |
| `KN.MotionBackgroundStylePropertiesArchive#112` | `shadow_power` | Layout | Shadow power. |
| `KN.MotionBackgroundStylePropertiesArchive#113` | `noise_octaves_iterations` | Native | Integer iteration count for noise octaves. The value 3 occurs. Preserve it separately from the fractional octave control at tag 13. |
