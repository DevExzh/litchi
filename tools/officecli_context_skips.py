"""Context-specific classifications for skipped properties of warned calls.

The registry cross-check treats an element's `add`/`set` flag as unconditional,
but writers also refuse a property for one chart kind, one value form or one
combination with sibling properties. Skipping a property that OfficeCLI also
declines in that same context is a `context-parity` group; a limitation specific
to Litchi is a `context` group. Entries cite script lines of the pinned OfficeCLI
examples so contexts that share a property name keep separate groups.
"""

PARITY_SKIPS: list[tuple[str, set[int], set[str]]] = [
    # OfficeCLI's chart setter also reports labelPos unsupported on area,
    # doughnut and radar charts and still adds the chart.
    ("excel/charts/charts-area.sh", {275}, {"labelpos"}),
    ("excel/charts/charts-pie.sh", {84, 110, 125, 157, 185}, {"labelpos"}),
    ("excel/charts/charts-radar.sh", {143}, {"labelpos"}),
    ("ppt/charts/charts-area.sh", {50}, {"labelpos"}),
    # OfficeCLI applies smooth only to line and scatter series and warns on area.
    ("excel/charts/charts-area.sh", {224}, {"smooth"}),
    # OfficeCLI accepts only top/bottom/left/right for axisposition and throws
    # on nextTo (a tick-label position value).
    ("excel/charts/charts-bar.sh", {473}, {"axisposition"}),
    # OfficeCLI's ChartEx add path leaves labelFont unconsumed and warns.
    ("excel/charts/charts-extended.sh", {169}, {"labelfont"}),
    # D10: the shared DASH array sets dataLabels=false and the command sets it
    # again; OfficeCLI takes the last value while Litchi drops the duplicate.
    ("excel/charts/charts-histogram.sh", {460}, {"datalabels"}),
]

CONTEXT_SKIPS: list[tuple[str, set[int], set[str]]] = [
    # Reference lines need a 2D column, line or area plot in Litchi; OfficeCLI
    # also overlays them on horizontal bars, percent stacks, scatter, bubble,
    # stock and its classic-bar waterfall.
    ("excel/charts/charts-advanced.sh", {47}, {"referenceline"}),
    ("excel/charts/charts-bar.sh", {155, 385}, {"referenceline"}),
    ("excel/charts/charts-basic.sh", {130}, {"referenceline"}),
    ("excel/charts/charts-bubble.sh", {148}, {"referenceline"}),
    ("excel/charts/charts-scatter.sh", {366}, {"referenceline"}),
    ("excel/charts/charts-stock.sh", {170}, {"referenceline"}),
    ("excel/charts/charts-waterfall.sh", {213}, {"referenceline"}),
    ("ppt/charts/charts-bar.sh", {84}, {"referenceline"}),
    # Litchi admits labelPos on 2D pie but not on 3D pie or combo groups, which
    # OfficeCLI applies (combo positions are applied to line groups).
    ("excel/charts/charts-pie.sh", {49}, {"labelpos"}),
    ("excel/charts/charts-combo.sh", {119}, {"labelpos"}),
    # colorRule writes point colors from cached values in OfficeCLI for line,
    # area and scatter; Litchi admits it only on columns and bars.
    ("excel/charts/charts-area.sh", {380}, {"colorrule"}),
    ("excel/charts/charts-line.sh", {459}, {"colorrule"}),
    ("excel/charts/charts-scatter.sh", {391}, {"colorrule"}),
    # secondaryAxis on scatter and bubble plots is applied by OfficeCLI;
    # Litchi restricts it to 2D category charts.
    ("excel/charts/charts-bubble.sh", {135}, {"secondaryaxis"}),
    ("excel/charts/charts-scatter.sh", {352}, {"secondaryaxis"}),
    # Litchi builds waterfall as native ChartEx whereas OfficeCLI builds a
    # classic stacked bar chart, and Litchi's native ChartEx writer declines
    # classic axis-line, axis-font/rotation/units, legend-font, data-table,
    # rounded-corner and plot-layout keys that OfficeCLI's ChartEx or classic
    # waterfall path applies.
    ("excel/charts/charts-boxwhisker.sh", {142}, {"axisline", "legendfont"}),
    ("excel/charts/charts-extended.sh", {73}, {"legendfont"}),
    ("excel/charts/charts-extended.sh", {42}, {"labelfont"}),
    ("excel/charts/charts-histogram.sh", set(), {"axisline", "legendfont"}),
    ("excel/charts/charts-waterfall.sh", {155, 181, 225, 194, 108}, {
        "labelfont", "legendfont", "axisline", "cataxisline", "plotarea.x", "plotarea.y",
        "plotarea.w", "plotarea.h", "roundedcorners",
    }),
    ("ppt/charts/charts-waterfall.sh", {34, 50, 57, 67, 68, 74, 81}, {
        "datatable", "dispunits", "labelfont", "labelrotation", "legendfont",
        "roundedcorners",
    }),
    # Marker-only scatter series transparency: OfficeCLI applies alpha to
    # series fills without excluding the marker scatter style.
    ("ppt/charts/charts-scatter.sh", {78}, {"transparency"}),
    # Shape solid fills accept only untransformed RGB in this writer path, and
    # shape gradients accept only linear forms; OfficeCLI applies theme scheme
    # colors and radial gradients on shape add.
    ("ppt/presentation-settings.sh", {20}, {"fill"}),
    ("ppt/shapes/shapes-basic.sh", {53}, {"fill"}),
    ("ppt/shapes/shapes-basic.sh", {65}, {"gradient"}),
    # Cell layout refuses to combine with replacement text in one set, and
    # span edits only apply to the row's last cell (leaving :103 vmerge without
    # its anchor). OfficeCLI applies all of these in one pass.
    ("word/tables.sh", {94, 103, 216, 221, 240}, {
        "gridspan", "vmerge", "textdirection", "padding.top", "padding.bottom",
        "padding.left", "padding.right", "width",
    }),
]

# Chart keys above share one context tag; specific corpus group dispositions
# give each theme its own reason in `officecli_dispositions.json`.


def skipped_group_key(call, prop: str, default_key: str) -> tuple[str, str] | None:
    """A replacement ``(group key, note)`` for a skipped property, or None."""
    parts = default_key.split("|", 4)
    if len(parts) != 5:
        return None
    low = prop.lower()
    for script, lines, props in PARITY_SKIPS:
        if call.script == script and (not lines or call.line in lines) and low in props:
            key = "|".join((parts[0], parts[1], parts[2], "context-parity", parts[4]))
            return key, f"skipped {prop} in a context OfficeCLI also declines"
    for script, lines, props in CONTEXT_SKIPS:
        if call.script == script and (not lines or call.line in lines) and low in props:
            key = "|".join((parts[0], parts[1], parts[2], "context", parts[4]))
            return key, f"skipped {prop}: context-specific limitation beyond the element-wide registry flag"
    return None
