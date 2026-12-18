# Keynote recordings and playback state

A recorded presentation has a timeline separate from the
[slide tree](keynote.md). A navigation event can point to a build
on a different slide. A movie event can address an object playing
across slide boundaries. The records here describe declared structures,
including optional data whose physical object type can vary by writer.

## Timeline

Start at `KN.ShowArchive#7`. When the target is a `KN.RecordingArchive`,
keep its ordered event tracks and the movie track separate. Preserve both
synchronization fields. The enum has a default even when the archive
omits it. A separate token can still be present.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.RecordingArchive#1` | `event_tracks` | Layout | References to tracks of timed events. Each track has its own type and sequence. |
| `KN.RecordingArchive#2` | `movie_track` | Layout | Reference to the movie track whose segments hold recorded media. |
| `KN.RecordingArchive#3` | `duration` | Layout | Total recording duration. The declaration alone leaves the time unit open. |
| `KN.RecordingArchive#4` | `sync_state_enum` | Layout | Synchronization status with the show. Zero means in sync and is the declared default. One means out of sync. |
| `KN.RecordingArchive#5` | `modification_date` | Layout | Last modification date of the recording. |
| `KN.RecordingArchive#6` | `sync_state` | Layout | Synchronization token and the condition for clearing it. |
| `KN.RecordingArchive#7` | `correction_history` | Layout | History of corrections to the recording, including recovery of missing events. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.RecordingSyncState#1` | `out_of_sync_token` | Layout | UUID identifying an out-of-sync state. |
| `KN.RecordingSyncState#2` | `can_clear_out_of_sync_token` | Layout | Whether the token may be cleared. This permission is independent of the token's presence. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.RecordingEventTrackArchive#1` | `type` | Layout | String naming the kind of event track. Retain unfamiliar identifiers. |
| `KN.RecordingEventTrackArchive#2` | `events` | Layout | Event records in track order. Each has its own start time. |

### Event payloads

Each event can carry a specialized submessage. The four tags are
independent optional fields. Preserve any extra fields instead of
assuming an exclusive union. For example, `d2 3e 02 08 02` means
tag 1002, a two-byte nested pause record, and value 2 of its field
1. This requests a black screen. The example omits the start time,
whose declaration supplies −1.

| Key bytes | Nested record | Meaning |
| --- | --- | --- |
| `c2 3e` | Navigation | Select a slide, event and animation phase. |
| `ca 3e` | Laser | Position the pointer. |
| `d2 3e` | Pause | Pause, resume or conceal the presentation. |
| `da 3e` | Movie | Control media playback. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.RecordingEventArchive#1` | `start_time` | Layout | Event start on the recording timeline. Preserve absence separately from an explicit −1. |
| `KN.RecordingEventArchive#1000` | `navigation_event_archive` | Layout | Navigation target, event index and animation phase. |
| `KN.RecordingEventArchive#1001` | `laser_event_archive` | Layout | Pointer location in two coordinate spaces. |
| `KN.RecordingEventArchive#1002` | `pause_event_archive` | Layout | Playback or screen-concealment action. |
| `KN.RecordingEventArchive#1003` | `movie_event_archive` | Layout | Movie control, parameter and source references. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.RecordingNavigationEventArchive#1` | `target_slide_node_reference` | Layout | Target slide node by object reference. Follow the node to its slide content. |
| `KN.RecordingNavigationEventArchive#2` | `target_event_index` | Layout | Index of the target event on the destination slide. |
| `KN.RecordingNavigationEventArchive#3` | `animation_phase` | Layout | Animation phase. Zero means none, 1 start and 2 end. |
| `KN.RecordingNavigationEventArchive#4` | `target_slide_node_id` | Layout | Target slide node by UUID. This belongs to a different identifier space from field 1. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.RecordingLaserEventArchive#1` | `unscaled_location` | Layout | Pointer point before display scaling. |
| `KN.RecordingLaserEventArchive#2` | `unit_location` | Layout | Pointer in unit coordinates. Keep both representations when dimensions change. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.RecordingPauseEventArchive#1` | `pause_event_type` | Layout | Resume 0, pause 1, conceal with black 2 or conceal with white 3. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.RecordingMovieEventArchive#1` | `movie_info_reference` | Layout | Reference to the movie object controlled by this event. |
| `KN.RecordingMovieEventArchive#2` | `movie_event_type` | Layout | Action code. None 0, seek 1, set rate 2, play 3, stop 4, begin scrubbing 5, end scrubbing 6. |
| `KN.RecordingMovieEventArchive#3` | `movie_event_value` | Layout | Numeric argument whose interpretation depends on the action, such as a seek position or playback rate. |
| `KN.RecordingMovieEventArchive#4` | `movie_info_that_played_across_slides_reference` | Layout | Movie reference for playback that continued across slides. |
| `KN.RecordingMovieEventArchive#5` | `movie_slide_node_id` | Layout | UUID of the slide node associated with the movie. |

### Movie segments

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.RecordingMovieTrackArchive#1` | `movie_segments` | Layout | Ordered segments on the recording's media track. |
| `KN.RecordingMovieTrackArchive#2` | `is_movie_segment_data_trimmed_to_duration` | Layout | Whether segment data has been trimmed to the duration of the recording. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.MovieSegmentArchive#1` | `database_movie_data` | Layout | Reference to a database object for the movie data. |
| `KN.MovieSegmentArchive#2` | `start_time` | Layout | Segment start. The declared default is −1. |
| `KN.MovieSegmentArchive#3` | `movie_data` | Layout | Direct resource reference. Resolve the ID in the package data directory. |

## Restoring playback on iOS

These fields describe a saved local session. A saved event position
does not replace the show's slide ordering or default playback mode.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.IOSRestorableViewStateRootArchive#1` | `saved_playback_state` | Layout | State needed to restore a presentation session. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.IOSSavedPlaybackStateArchive#1` | `presentation_type` | Layout | Session mode. Manual 1, record 2, play a recording 3, rehearse 4 or legacy showcast 5. |
| `KN.IOSSavedPlaybackStateArchive#2` | `slide_node_index` | Layout | Index of the current slide node in the saved session. |
| `KN.IOSSavedPlaybackStateArchive#3` | `event_index` | Layout | Event position on the selected slide. |
| `KN.IOSSavedPlaybackStateArchive#4` | `breadcrumb_trail` | Layout | Navigation history as an ordered sequence of strings. Preserve the identifiers verbatim. |
| `KN.IOSSavedPlaybackStateArchive#5` | `had_external_display` | Layout | Whether the session used an external display. |
| `KN.IOSSavedPlaybackStateArchive#6` | `is_elapsed_time_started` | Layout | Whether the elapsed-time clock was running. |
| `KN.IOSSavedPlaybackStateArchive#7` | `elapsed_time_start_time` | Layout | Saved start of that clock. Interpret alongside field 6. |
| `KN.IOSSavedPlaybackStateArchive#8` | `recording_playback_current_time` | Layout | Playhead position in the recording. |
| `KN.IOSSavedPlaybackStateArchive#9` | `should_show_slide_navigator` | Layout | Whether the restored view should display the slide navigator. |
| `KN.IOSSavedPlaybackStateArchive#10` | `is_multi_presenter_show` | Layout | Marks a show involving multiple presenters. |

## Pasteboard

Copying can carry its own drawing list, builds and references to
templates. Keep source identifiers alongside the payload until every
link has been remapped. The original slide size and the geometry in
root coordinates are useful when the destination has another size.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.PasteboardNativeStorageArchive#1` | `drawables` | Layout | Drawing references included in the copied selection. |
| `KN.PasteboardNativeStorageArchive#2` | `builds` | Layout | References to copied animation builds. |
| `KN.PasteboardNativeStorageArchive#3` | `buildChunks` | Layout | References to the chunks that organize those builds. |
| `KN.PasteboardNativeStorageArchive#4` | `slideNodes` | Layout | Slide nodes in the copied selection. |
| `KN.PasteboardNativeStorageArchive#5` | `originalShowSize` | Layout | Canvas size of the source presentation. |
| `KN.PasteboardNativeStorageArchive#6` | `titleRanges` | Layout | Recorded ranges of title text. |
| `KN.PasteboardNativeStorageArchive#7` | `geometries_in_root` | Layout | Geometry records expressed in the root coordinate system. |
| `KN.PasteboardNativeStorageArchive#8` | `slide_node_unique_identifier` | Layout | Unique identifier of the originating slide node. |
| `KN.PasteboardNativeStorageArchive#9` | `template_slide_nodes` | Layout | Template nodes used by the copied content. |
| `KN.PasteboardNativeStorageArchive#10` | `collapsedSlideNodes` | Layout | Nodes collapsed in the slide tree. |
| `KN.PasteboardNativeStorageArchive#11` | `outlineCollapsedSlideNodes` | Layout | Nodes collapsed specifically in the outline. |
| `KN.PasteboardNativeStorageArchive#12` | `displayed_slide_nodes` | Layout | Subset of nodes displayed in the source view. |
| `KN.PasteboardNativeStorageArchive#13` | `outlineHasBodySlideNodes` | Layout | Slide nodes with body content in the outline. |
| `KN.PasteboardNativeStorageArchive#14` | `custom_effect_timing_curves` | Layout | Custom timing curves needed by copied effects. |
| `KN.PasteboardNativeStorageArchive#15` | `original_slide_node_UUIDs` | Layout | Original UUID strings of copied slide nodes. |
| `KN.PasteboardNativeStorageArchive#16` | `slide_nodes_have_datas_needing_download` | Layout | Flags slide data still requiring a download. Asset references alone do not imply local bytes. |
| `KN.PasteboardNativeStorageArchive#17` | `transition` | Layout | Transition included with the selection. |
| `KN.PasteboardNativeStorageArchive#18` | `live_video_sources` | Layout | Pairs connecting live video objects to sources. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.PasteboardNativeStorageArchive.LiveVideoSourcePair#1` | `live_video_info` | Layout | Reference to the live video object in the slide content. |
| `KN.PasteboardNativeStorageArchive.LiveVideoSourcePair#2` | `live_video_source` | Layout | Reference to the capture source used by that object. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.OutlineCanvasSelectionTransformerArchive#1` | `canvas_selection_transformer` | Layout | Reference to the underlying canvas selection transformer. |
| `KN.OutlineCanvasSelectionTransformerArchive#2` | `storage_uuid_path` | Layout | UUID path to the text storage for the outline selection. |

## Capture sources

A device description can include local identifiers. Treat these as
private metadata. The front or back camera is distinct from a source
that records an iOS display.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.LiveVideoCaptureDeviceDescription#1` | `unique_id` | Layout | Identifier of the capture device. |
| `KN.LiveVideoCaptureDeviceDescription#2` | `position` | Layout | Device position. Unspecified 0, back 1 or front 2. |
| `KN.LiveVideoCaptureDeviceDescription#3` | `device_type` | Layout | String identifying the category of device. |
| `KN.LiveVideoCaptureDeviceDescription#4` | `localized_name` | Layout | Name for display in the current locale. |
| `KN.LiveVideoCaptureDeviceDescription#5` | `is_ios_screen_recording_device` | Layout | Marks an iOS screen-recording source. |
| `KN.LiveVideoCaptureDeviceDescription#6` | `model_id` | Layout | Model identifier shared by devices of the same model. |
| `KN.LiveVideoCaptureDeviceDescription#7` | `default_video_resolution` | Layout | Default video dimensions reported for this device. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.LiveVideoSourceUsageEntry#1` | `background_kinds` | Layout | Background kind codes associated with uses of the source. The integer domain is unspecified. |
