"""Interpret MessageInfo.type in the document's application namespace."""

from __future__ import annotations

from ..gen_keynote_reference_schema import ROOT_TYPES

# A few small IDs have different payloads in Keynote and Numbers. Never default
# a detached IWA component to a particular app on the strength of its filename.
APPLICATIONS = {
    "keynote": {
        **{n: name[1:] for n, name in ROOT_TYPES.items() if name.startswith(".KN.")},
        153: "KN.BuildChunkArchive",
        184: "KN.LiveVideoSource",
        185: "KN.LiveVideoSourceCollection",
    },
    "pages": {
        10000: "TP.DocumentArchive",
        10001: "TP.ThemeArchive",
        10010: "TP.FloatingDrawablesArchive",
        10011: "TP.SectionArchive",
        10012: "TP.SettingsArchive",
        10015: "TP.DrawablesZOrderArchive",
        10016: "TP.UserDefinedGuideMapArchive",
        10017: "TP.PageTemplateArchive",
        10131: "TP.LayoutStateArchive",
        10132: "TP.CanvasSelectionArchive",
        10133: "TP.UIStateArchive",
        10143: "TP.SectionTemplateArchive",
        10147: "TP.ViewStateRootArchive",
        10166: "TP.NullChildHintArchive",
    },
    "numbers": {
        1: "TN.DocumentArchive",
        2: "TN.SheetArchive",
        3: "TN.FormBasedSheetArchive",
        12006: "TN.ChartMediatorArchive",
        12009: "TN.ThemeArchive",
        12026: "TN.UIStateArchive",
        12028: "TN.SheetSelectionArchive",
    },
}

# Shared messages can occur outside the package suggested by their namespace.
# For example, an embedded table in Pages can reference a TN sheet style.
SHARED = {
    **{n: name[1:] for n, name in ROOT_TYPES.items() if not name.startswith(".KN.")},
    205: "TSK.TreeNode",
    210: "TSK.ViewStateArchive",
    212: "TSK.AnnotationAuthorArchive",
    213: "TSK.AnnotationAuthorStorageArchive",
    222: "TSK.CustomFormatListArchive",
    258: "TSK.PencilAnnotationUIState",
    601: "TSA.FunctionBrowserStateArchive",
    634: "TSA.CaptionPlacementArchive",
    2003: "TSWP.DrawableAttachmentArchive",
    2004: "TSWP.TextualAttachmentArchive",
    2008: "TSWP.FootnoteReferenceAttachmentArchive",
    2026: "TSWP.TOCEntryStyleArchive",
    2051: "TSWP.TOCSettingsArchive",
    2411: "TSWP.FlowInfoContainerArchive",
    3008: "TSD.GroupArchive",
    3045: "TSD.CanvasSelectionArchive",
    3061: "TSD.DrawableSelectionArchive",
    3091: "TSD.FreehandDrawingToolkitUIState",
    4000: "TSCE.CalculationEngineArchive",
    4003: "TSCE.NamedReferenceManagerArchive",
    4004: "TSCE.TrackedReferenceStoreArchive",
    4008: "TSCE.FormulaOwnerDependenciesArchive",
    4009: "TSCE.CellRecordTileArchive",
    4010: "TSCE.RangePrecedentsTileArchive",
    6000: "TST.TableInfoArchive",
    6001: "TST.TableModelArchive",
    6002: "TST.Tile",
    6003: "TST.TableStyleArchive",
    6004: "TST.CellStyleArchive",
    6005: "TST.TableDataList",
    6006: "TST.HeaderStorageBucket",
    6008: "TST.TableStylePresetArchive",
    6010: "TST.ConditionalStyleSetArchive",
    6030: "TST.SelectionArchive",
    6198: "TST.LayoutHintArchive",
    6201: "TST.TableDataListSegment",
    6204: "TST.HiddenStateFormulaOwnerArchive",
    6206: "TST.PopUpMenuModel",
    6218: "TST.RichTextPayloadArchive",
    6220: "TST.FilterSetArchive",
    6247: "TST.TableStyleNetworkArchive",
    6267: "TST.ColumnRowUIDMapArchive",
    6305: "TST.StrokeSidecarArchive",
    6316: "TST.SummaryModelArchive",
    6317: "TST.SummaryCellVendorArchive",
    6318: "TST.CategoryOrderArchive",
    6365: "TST.HeaderNameMgrTileArchive",
    6366: "TST.HeaderNameMgrArchive",
    6369: "TST.PivotOrderArchive",
    6370: "TST.PivotOwnerArchive",
    6372: "TST.CategoryOwnerRefArchive",
    6373: "TST.GroupByArchive",
    6374: "TST.PivotGroupingColumnOptionsMapArchive",
    6382: "TST.GroupByArchive.AggregatorArchive",
    6383: "TST.GroupByArchive.GroupNodeArchive",
    11006: "TSP.PackageMetadata",
    11008: "TSP.ObjectContainer",
    11011: "TSP.DocumentMetadata",
    11014: "TSP.DataMetadata",
    11015: "TSP.DataMetadataMap",
    12050: "TN.SheetStyleArchive",
}


def lookup(type_id: int, app: str | None) -> str | None:
    return APPLICATIONS.get(app, {}).get(type_id, SHARED.get(type_id))


def registered():
    for registry in (SHARED, *APPLICATIONS.values()):
        yield from registry.items()
