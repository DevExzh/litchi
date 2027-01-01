//! Read-only charts stored in an OLE object's workbook.
use super::{ElementSpec, Kind, PropSpec, ValueType, element, read};
use ValueType::{Int, Number, Text};

static PROPS: &[PropSpec] = &[
    read("title", Text),
    read("chartType", Text),
    read("seriesCount", Int),
];
static SERIES_PROPS: &[PropSpec] = &[
    read("name", Text),
    read("values", Text),
    read("categories", Text),
    read("valueCount", Int),
    read("categoryCount", Int),
];
static AXIS_PROPS: &[PropSpec] = &[
    read("role", Text),
    read("title", Text),
    read("min", Number),
    read("max", Number),
    read("majorUnit", Number),
    read("minorUnit", Number),
];

pub(in super::super) const CHART: ElementSpec<Kind> = element(
    Kind::Chart,
    "chart",
    &["chart"],
    &[Kind::Ole],
    &[Kind::Series, Kind::Axis],
    &[],
    &["/body/p[N]/ole[M]/chart[K]"],
    PROPS,
);

pub(in super::super) const SERIES: ElementSpec<Kind> = element(
    Kind::Series,
    "series",
    &["series"],
    &[Kind::Chart],
    &[],
    &[],
    &["/body/p[N]/ole[M]/chart[K]/series[J]"],
    SERIES_PROPS,
);

pub(in super::super) const AXIS: ElementSpec<Kind> = element(
    Kind::Axis,
    "axis",
    &["axis"],
    &[Kind::Chart],
    &[],
    &["role"],
    &[
        "/body/p[N]/ole[M]/chart[K]/axis[J]",
        "/body/p[N]/ole[M]/chart[K]/axis[@role=R]",
    ],
    AXIS_PROPS,
);
