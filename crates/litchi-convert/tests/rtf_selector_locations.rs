//! Every invalid colour selector in the main story is reported where the
//! parser put its text: the exact top-level cell, the enclosing table for
//! nested cells and row definitions, or the main-story paragraph.
#![cfg(feature = "rtf")]

use litchi_convert::{FileFormat, Limits, Location, Options, Reason, convert};

const PALETTE: &str = r"{\rtf1\ansi{\colortbl;\red255\green0\blue0;}";

// Name, document after the palette, and the selector indices with their
// locations in source order. Findings are reported as their locations are
// resolved, so the comparison ignores order. `NOTE` is a note reference moved out of a cell.
// `None` marks a document the parser refuses.
const CASES: &[(&str, &str, Option<&str>)] = &[
    (
        "after-nest",
        r#"\trowd\cellx5000\pard\intbl\itap1 {\pard\intbl\itap2\cf91 X\nestcell}{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}\pard\cf92\intbl A\cell\row\pard\cf98 Body\par}"#,
        Some("91=T0,80=T0,92=C0.0.0,98=Main0"),
    ),
    (
        "annotation-cell-in-cell",
        r#"\trowd\cellx2000\pard\intbl\cf81 A{\*\atnid M}{\*\atnauthor E}\chatn{\*\annotation\pard\intbl\cf82 N\cell}\cf83 B\cell\row\pard\cf84 End\par}"#,
        Some("82=Comment0,81=C0.0.0,83=C0.0.0,84=Main0"),
    ),
    (
        "b2b-tables",
        r#"\trowd\cellx2000\cellx4000\pard\intbl\cf81 A\cell\cf82 B\cell\row\trowd\cellx1000\cellx2000\cellx3000\pard\intbl\cf83 C\cell\cf84 D\cell\cf85 E\cell\row\pard\cf86 Body\par}"#,
        Some("81=C0.0.0,82=C0.0.1,83=C0.1.0,84=C0.1.1,85=C0.1.2,86=Main0"),
    ),
    (
        "b2b-three",
        r#"\trowd\cellx2000\pard\intbl\cf80 T0\cell\row\pard\par\trowd\cellx2000\pard\intbl\cf81 T1\cell\row\pard\par\trowd\cellx2000\pard\intbl\cf82 T2\cell\row\pard\par\cf86 Body\par}"#,
        Some("80=C0.0.0,81=C1.0.0,82=C2.0.0,86=Main0"),
    ),
    (
        "blank",
        r#"{\headerf \cf-0 X}{\footer \cf-0000 Y}\cf-0 Z\par}"#,
        Some(""),
    ),
    (
        "bordermix",
        r#"\trowd\clbrdrt\brdrs\brdrcf91\cellx2000\clbrdrb\brdrs\brdrcf92\cellx4000\intbl X\cell Y\cell\row\pard\cf93 End\par}"#,
        Some("91=T0,92=T0,93=Main0"),
    ),
    (
        "both-early",
        r#"\trowd\cellx2200\cellx4400\pard\cf91\intbl A\cell\pard\cf92\intbl B\cell\pard\row\pard\cf93 Body\par\trowd\cellx2200\pard\cf94\intbl D\cell\pard\row}"#,
        Some("91=C0.0.0,92=C0.0.1,93=Main0,94=C1.0.0"),
    ),
    (
        "box-cell",
        r#"\trowd\cellx2400\cellx4800\pard\intbl A{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \cf91 box-a}}}\cf92 end\cell {\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \cf93 box-b}}}\cf94 b\cell \row\pard {\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \cf95 box-c}}}\cf96 Body\par}"#,
        Some("91=TextBox0,92=C0.0.0,93=TextBox1,94=C0.0.1,95=TextBox2,96=Main0"),
    ),
    (
        "box-only-header",
        r#"{\headerl{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \cf91 One}}}}{\headerr\cf92 Next}Body\par}"#,
        Some("91=TextBox0,92=Header0"),
    ),
    (
        "box-several",
        r#"\trowd\cellx2400\cellx4800\pard\intbl {\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \highlight92 A\par\cf93 B\par}}}\cell {\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \cf94 C}}}\cell \row\pard {\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \cf95 D}}}\cf96 Body\par}"#,
        Some("92=TextBox0,93=TextBox1,94=TextBox2,95=TextBox3,96=Main0"),
    ),
    (
        "cell-bg",
        r#"\trowd\clcbpat99\cellx2000\clcbpat99\cellx4000\pard\intbl First\cell Second\cell\row\pard End\par}"#,
        Some("99=T0,99=T0"),
    ),
    (
        "cell-border",
        r#"\trowd\clbrdrt\brdrs\brdrcf99\cellx2000\clbrdrt\brdrs\brdrcf99\cellx4000\pard\intbl First\cell Second\cell\row\pard End\par}"#,
        Some("99=T0,99=T0"),
    ),
    (
        "cell-box-good",
        r#"\trowd\cellx2400\cellx4800\pard\intbl A{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt  Textbox}}}\cell B\cell \row\pard C\par}"#,
        Some(""),
    ),
    (
        "cell-comment-good",
        r#"\trowd\cellx2400\cellx4800\pard\intbl A{\*\atnid ME}{\*\atnauthor Eve}\chatn{\*\annotation  Comment}\cell B\cell \row\pard C\par}"#,
        Some(""),
    ),
    (
        "cell-def",
        r#"\trowd\clcbpat91\cellx2000\clcbpat92\cellx4000\intbl X\cell Y\cell\row\pard\cf93 End\par}"#,
        Some("91=T0,92=T0,93=Main0"),
    ),
    (
        "cell-nopar",
        r#"\trowd\cellx5000\intbl\cf91 A\cell\row\pard\cf92 B}"#,
        Some("91=C0.0.0,92=Main0"),
    ),
    (
        "cell-note-good",
        r#"\trowd\cellx2400\cellx4800\pard\intbl A{\footnote F}\cell B\cell \row\pard C\par}"#,
        Some("NOTE=C0.0.0"),
    ),
    (
        "cellstyle",
        r#"\trowd\cellx2400\cellx4800\pard\intbl \cf1 A{\footnote\cf1 Note}\cell \cf1 B\cell \row\pard After\par}"#,
        Some("NOTE=C0.0.0"),
    ),
    (
        "char-border",
        r#"A\chbrdr\brdrs\brdrcf91 X\plain B\par}"#,
        Some("91=Main0"),
    ),
    (
        "deep",
        r#"\trowd\cellx5000\intbl\itap1 \cf90 Outer \intbl\itap2 \cf91 A\intbl\itap3 \cf92 child-a\nestcell\intbl\itap3 \cf93 child-b\nestcell{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}{\nonesttables ignored fallback}\intbl\itap2 \cf94 B\nestcell\intbl\itap2 \cf95 D\nestcell{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}{\nonesttables ignored fallback}\intbl\itap1 \cf96 tail\cell \row\pard \cf97 Body\par}"#,
        Some("90=T0,91=T0,92=T0,93=T0,94=T0,95=T0,96=C0.0.0,97=Main0"),
    ),
    (
        "deeper-late-itap",
        r#"\trowd\cellx5000\pard\intbl\itap1 \cf90 Before\intbl\itap2\cf91 A{\pard\intbl\cf92\itap3 X\nestcell}{\*\nesttableprops\itap3\trowd\clcbpat90\cellx800\nestrow}{\nonesttables\par}\intbl\itap2\cf94 B\nestcell{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row\pard\cf98 Body\par}"#,
        Some("90=T0,91=T0,92=T0,90=T0,94=T0,80=T0,97=C0.0.0,98=Main0"),
    ),
    (
        "deferred-first",
        r#"\intbl\cf91 A\cell\cf92 B\cell\trowd\cellx2200\cellx4400\row\pard\cf98 Body\par}"#,
        Some("91=C0.0.0,92=C0.0.1,98=Main0"),
    ),
    (
        "deferred-rowdef",
        r#"\pard\cf91\intbl A\cell\pard\cf92\intbl B\cell\trowd\cellx2200\cellx4400\row\pard\cf98 Body\par}"#,
        Some("91=C0.0.0,92=C0.0.1,98=Main0"),
    ),
    (
        "deferred-second",
        r#"\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell\row\pard\cf93 Middle\par\pard\cf94\intbl D\cell\pard\cf95\intbl E\cell\trowd\cellx2200\cellx4400\row\pard\cf98 Body\par}"#,
        Some("91=C0.0.0,92=C0.0.1,93=Main0,94=C1.0.0,95=C1.0.1,98=Main1"),
    ),
    (
        "different-width",
        r#"\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell\row\trowd\cellx6000\pard\intbl\cf94 D\cell\row}"#,
        Some("91=C0.0.0,92=C0.0.1,94=C0.1.0"),
    ),
    (
        "early-next-note",
        r#"\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell\row\pard\cf93 Middle\par\pard\cf94\intbl D{\footnote\cf95 F}\cell\trowd\cellx2200\row\pard\cf98 Body\par}"#,
        Some("91=C0.0.0,92=C0.0.1,93=Main0,94=C1.0.0,NOTE=C1.0.0,95=Footnote0,98=Main1"),
    ),
    (
        "empty-final",
        r#"\trowd\cellx2200\cellx4400\intbl\cell\cell\row}"#,
        Some(""),
    ),
    (
        "empty-nestrow",
        r#"\trowd\cellx5000\pard\intbl\itap1 \itap2{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row}"#,
        None,
    ),
    (
        "empty-par",
        r#"\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell\row\pard\par\trowd\cellx2200\cellx4400\pard\intbl\cf94 D\cell\cf95 E\cell\row\pard\cf96 Body}"#,
        Some("91=C0.0.0,92=C0.0.1,94=C1.0.0,95=C1.0.1,96=Main0"),
    ),
    (
        "end-no-row",
        r#"\cf80 Body\par\trowd\cellx2000\cellx4000\pard\intbl\cf81 A\cell\cf82 B\cell}"#,
        Some("80=Main0,81=C0.0.0,82=C0.0.1"),
    ),
    (
        "end-one",
        r#"\trowd\cellx5000\pard\intbl\itap1 \cf91 A\cell\row}"#,
        Some("91=C0.0.0"),
    ),
    (
        "end-reset",
        r#"\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell\pard\row}"#,
        Some("91=C0.0.0,92=C0.0.1"),
    ),
    (
        "end-row",
        r#"\cf80 One\par\cf79 Two\par\trowd\cellx2000\pard\intbl\cf81 A\cell\row}"#,
        Some("80=Main0,79=Main1,81=C0.0.0"),
    ),
    (
        "end-two",
        r#"\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell\row}"#,
        Some("91=C0.0.0,92=C0.0.1"),
    ),
    (
        "endnote-row-ends-cell",
        r#"\trowd\cellx2000\pard\intbl\cf81 A{\footnote\ftnalt\pard F\row}\cell\row\pard\cf82 One\par}"#,
        Some("81=C0.0.0,NOTE=C0.0.0,82=Main0"),
    ),
    (
        "field-only-header",
        r#"{\headerl{\field{\*\fldinst PAGE}{\fldrslt 1}}}{\headerr\cf92 Next}Body\par}"#,
        Some("92=Header1"),
    ),
    (
        "final-note",
        r#"\trowd\cellx5000\pard\intbl\itap1 A{\footnote F}\cell\row}"#,
        Some("NOTE=C0.0.0"),
    ),
    (
        "first-form",
        r#"\trowd\cellx2000\cellx4000\pard\cf91\intbl A\cell\pard\cf92\intbl B\cell\row\pard\cf93 End\par}"#,
        Some("91=C0.0.0,92=C0.0.1,93=Main0"),
    ),
    (
        "first-group",
        r#"\trowd\cellx2200\cellx4400{\pard\intbl\cf91 A\cell}{\pard\cf92\intbl B\cell}\row\pard\cf98 Body\par}"#,
        Some("91=C0.0.0,92=C0.0.1,98=Main0"),
    ),
    (
        "footer-0",
        r#"{\footer\cf91 Header{\footnote\cf92 Note}\cf93 End}Body{\footnote\ftnalt\cf94 BodyNote}\cf95 Z\par}"#,
        Some("91=Footer0,92=Footer0,93=Footer0,94=Endnote0,95=Main0"),
    ),
    (
        "footer-1",
        r#"{\footer\cf91 Header{\footnote\ftnalt\cf92 Note}\cf93 End}Body{\footnote\cf94 BodyNote}\cf95 Z\par}"#,
        Some("91=Footer0,92=Footer0,93=Footer0,94=Footnote0,95=Main0"),
    ),
    (
        "footerl-0",
        r#"{\footerl\cf91 Header{\footnote\cf92 Note}\cf93 End}Body{\footnote\ftnalt\cf94 BodyNote}\cf95 Z\par}"#,
        Some("91=Footer0,92=Footer0,93=Footer0,94=Endnote0,95=Main0"),
    ),
    (
        "footerl-1",
        r#"{\footerl\cf91 Header{\footnote\ftnalt\cf92 Note}\cf93 End}Body{\footnote\cf94 BodyNote}\cf95 Z\par}"#,
        Some("91=Footer0,92=Footer0,93=Footer0,94=Footnote0,95=Main0"),
    ),
    (
        "footnote-cell-ends-cell",
        r#"\trowd\cellx2000\cellx4000\pard\intbl\cf81 A{\footnote\pard F\cell}\cf82 B\cell\row\pard\cf84 One\par}"#,
        Some("81=C0.0.0,NOTE=C0.0.0,82=C0.0.1,84=Main0"),
    ),
    (
        "footnote-row-ends-cell",
        r#"\trowd\cellx2000\pard\intbl\cf81 A{\footnote\pard F\row}\cell\row\pard\cf82 One\par}"#,
        Some("81=C0.0.0,NOTE=C0.0.0,82=Main0"),
    ),
    (
        "footnote-row-in-cell",
        r#"\trowd\cellx2000\pard\intbl A{\footnote\pard F\row}\cell\row\pard\cf81 One\par\pard\cf82 Two\par}"#,
        Some("NOTE=C0.0.0,81=Main0,82=Main1"),
    ),
    (
        "group-end-row",
        r#"{\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell}\row\pard\cf98 Body\par\trowd\cellx2200\cellx4400\pard\intbl\cf94 D\cell\cf95 E\cell\row}"#,
        Some("91=C0.0.0,92=C0.0.1,98=Main0,94=C1.0.0,95=C1.0.1"),
    ),
    (
        "group-rows",
        r#"{\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell\pard\row}{\trowd\cellx2200\cellx4400\pard\intbl\cf94 D\cell\cf95 E\cell\row}\pard\cf98 Body\par}"#,
        Some("91=C0.0.0,92=C0.0.1,94=C0.1.0,95=C0.1.1,98=Main0"),
    ),
    (
        "grp",
        r#"{\trowd\cellx2000\cellx4000\pard\intbl\cf91 A\cell\cf92 B\cell}\row\pard\cf93 End\par\trowd\cellx2000\cellx4000\pard\intbl\cf94 C\cell\cf95 D\cell\row\pard End\par}"#,
        Some("91=C0.0.0,92=C0.0.1,93=Main0,94=C1.0.0,95=C1.0.1"),
    ),
    (
        "header-0",
        r#"{\header\cf91 Header{\footnote\cf92 Note}\cf93 End}Body{\footnote\ftnalt\cf94 BodyNote}\cf95 Z\par}"#,
        Some("91=Header0,92=Header0,93=Header0,94=Endnote0,95=Main0"),
    ),
    (
        "header-1",
        r#"{\header\cf91 Header{\footnote\ftnalt\cf92 Note}\cf93 End}Body{\footnote\cf94 BodyNote}\cf95 Z\par}"#,
        Some("91=Header0,92=Header0,93=Header0,94=Footnote0,95=Main0"),
    ),
    (
        "header-box",
        r#"{\header X{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \highlight91 A\par\cf92 B}}}\cf93 End}Body{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \cf94 text}}}\par}"#,
        Some("91=TextBox0,92=TextBox1,93=Header0,94=TextBox2"),
    ),
    (
        "header-empty",
        r#"{\headerl \cf91}{\headerr \cf92 Next}Body\par}"#,
        Some("91=Header0,92=Header0"),
    ),
    (
        "header-field",
        r#"{\headerl {\field{\*\fldinst PAGE}{\fldrslt \cf91 1}}}{\headerr \cf92 Next}Body\par}"#,
        Some("91=Header0,92=Header1"),
    ),
    (
        "header-many",
        r#"{\header A{\footnote\cf91 N}B{\footnote\ftnalt\cf92 E}\cf93 Z\par}Body{\footnote\ftnalt\cf94 E2}tail{\footnote\cf95 F2}\par}"#,
        Some("91=Header0,92=Header0,93=Header0,94=Endnote0,95=Footnote0"),
    ),
    (
        "header-then-body",
        r#"{\header A{\footnote\cf1 N}\par}Body{\footnote\ftnalt\cf94 E2}\par}"#,
        Some("94=Endnote0"),
    ),
    (
        "headerf-0",
        r#"{\headerf\cf91 Header{\footnote\cf92 Note}\cf93 End}Body{\footnote\ftnalt\cf94 BodyNote}\cf95 Z\par}"#,
        Some("91=Header0,92=Header0,93=Header0,94=Endnote0,95=Main0"),
    ),
    (
        "headerf-1",
        r#"{\headerf\cf91 Header{\footnote\ftnalt\cf92 Note}\cf93 End}Body{\footnote\cf94 BodyNote}\cf95 Z\par}"#,
        Some("91=Header0,92=Header0,93=Header0,94=Footnote0,95=Main0"),
    ),
    (
        "headerr-0",
        r#"{\headerr\cf91 Header{\footnote\cf92 Note}\cf93 End}Body{\footnote\ftnalt\cf94 BodyNote}\cf95 Z\par}"#,
        Some("91=Header0,92=Header0,93=Header0,94=Endnote0,95=Main0"),
    ),
    (
        "headerr-1",
        r#"{\headerr\cf91 Header{\footnote\ftnalt\cf92 Note}\cf93 End}Body{\footnote\cf94 BodyNote}\cf95 Z\par}"#,
        Some("91=Header0,92=Header0,93=Header0,94=Footnote0,95=Main0"),
    ),
    (
        "ignored-nest",
        r#"\trowd\cellx5000\pard\intbl\itap1 \cf90 A{\*\vendor\itap2\cf91 O\nestcell\nestrow}\cf92 B\cell\row\pard\cf98 Body\par}"#,
        Some("90=C0.0.0,92=C0.0.0,98=Main0"),
    ),
    (
        "in-cell-resets",
        r#"\trowd\cellx2200\cellx4400\pard\highlight91\intbl A\cell\pard\cb92\intbl B\cell\pard\row\pard\cf93 Body}"#,
        Some("91=C0.0.0,92=C0.0.1,93=Main0"),
    ),
    (
        "inherit-early",
        r#"\trowd\cellx2000\cellx4000\pard\intbl\cf81 A\cell\cf82 B\cell\row\pard\cf83\intbl C\cell\pard\cf84\intbl D\cell\row\pard\cf85 Body\par}"#,
        Some("81=C0.0.0,82=C0.0.1,83=C0.1.0,84=C0.1.1,85=Main0"),
    ),
    (
        "inherit-late",
        r#"\trowd\cellx2000\cellx4000\pard\intbl\cf81 A\cell\cf82 B\cell\row\pard\intbl\cf83 C\cell\pard\intbl\cf84 D\cell\row\pard\cf85 Body\par}"#,
        Some("81=C0.0.0,82=C0.0.1,83=C0.1.0,84=C0.1.1,85=Main0"),
    ),
    (
        "inherit-rowdef",
        r#"\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell\row\pard\cf94\intbl D\cell\pard\cf95\intbl E\cell\row\pard\cf98 Body\par}"#,
        Some("91=C0.0.0,92=C0.0.1,94=C0.1.0,95=C0.1.1,98=Main0"),
    ),
    (
        "inherited-row",
        r#"\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell\row\intbl\cf94 D\cell\cf95 E\cell\row\pard\cf98 Body\par}"#,
        Some("91=C0.0.0,92=C0.0.1,94=C0.1.0,95=C0.1.1,98=Main0"),
    ),
    (
        "inner-def",
        r#"\trowd\cellx5000\intbl\itap1 O \intbl\itap2 One\nestcell\intbl\itap2 Two\nestcell{\*\nesttableprops\trowd\clcbpat91\cellx1000\clcbpat92\cellx2000\nestrow}{\nonesttables ignored}\intbl\itap1 After\cell \row\pard \cf93 Body\par}"#,
        Some("91=T0,92=T0,93=Main0"),
    ),
    (
        "inner-only",
        r#"\trowd\cellx5000\intbl\itap1 Outer \intbl\itap2 \cf99 a\nestcell\intbl\itap2 \cf99 b\nestcell{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}{\nonesttables ignored fallback}\intbl\itap1 After\cell \row\pard Body\par}"#,
        Some("99=T0,99=T0"),
    ),
    (
        "itap-three",
        r#"\trowd\cellx5000\pard\intbl\itap1 \cf90 Before\intbl\itap2\cf91 A{\pard\intbl\itap3\cf92 X\nestcell}{\pard\intbl\itap3\cf93 Y\nestcell}{\*\nesttableprops\itap3\trowd\clcbpat90\cellx800\clcbpat91\cellx1600\nestrow}{\nonesttables\par}\intbl\itap2\cf94 B\nestcell{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row\pard\cf98 Body\par}"#,
        Some("90=T0,91=T0,92=T0,93=T0,90=T0,91=T0,94=T0,80=T0,97=C0.0.0,98=Main0"),
    ),
    (
        "itap-two",
        r#"\trowd\cellx5000\pard\intbl\itap1 \cf90 Before\pard\intbl\itap2\cf91 X\nestcell\pard\intbl\itap2\cf92 Y\nestcell{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\clcbpat81\cellx1600\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row\pard\cf98 Body\par}"#,
        Some("90=T0,91=T0,92=T0,80=T0,81=T0,97=C0.0.0,98=Main0"),
    ),
    (
        "itap-zero",
        r#"\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell\row\pard\itap0\cf93 Body\par\trowd\cellx2200\cellx4400\pard\intbl\cf94 D\cell\cf95 E\cell\row}"#,
        Some("91=C0.0.0,92=C0.0.1,93=Main0,94=C1.0.0,95=C1.0.1"),
    ),
    (
        "itap2-after-text",
        r#"\trowd\cellx5000\pard\intbl\itap1 Out\par\pard\intbl X\cf82 Y\itap2\nestcell{\*\nesttableprops\itap2\trowd\cellx900\nestrow}{\nonesttables\par}\pard\intbl\itap1 Tail\cell\row\pard Body\par}"#,
        Some("82=T0"),
    ),
    (
        "itap2-late",
        r#"\trowd\cellx5000\pard\intbl\itap1 Out\par\pard\intbl\cf82\itap2 X\nestcell\pard\intbl\cf83\itap2 Y\nestcell{\*\nesttableprops\itap2\trowd\cellx900\cellx1800\nestrow}{\nonesttables\par}\pard\intbl\itap1 Tail\cell\row\pard Body\par}"#,
        Some("82=T0,83=T0"),
    ),
    (
        "itap2-word",
        r#"\trowd\cellx5000\pard\intbl\itap1 \cf81 Out\par\pard\intbl\itap2\cf82 X\nestcell\pard\intbl\itap2\cf83 Y\nestcell{\*\nesttableprops\itap2\trowd\cellx900\cellx1800\nestrow}{\nonesttables\par}\pard\intbl\itap1\cf84 Tail\cell\row\pard\cf85 Body\par}"#,
        Some("81=C0.0.0,82=T0,83=T0,84=C0.0.0,85=Main0"),
    ),
    (
        "itap3-late",
        r#"\trowd\cellx5000\pard\intbl\itap1 Out\par\pard\intbl\itap2 A\par\pard\intbl\itap2\cf83\itap3 Deep\nestcell{\*\nesttableprops\itap3\trowd\cellx900\nestrow}{\nonesttables\par}\pard\intbl\itap2 B\nestcell{\*\nesttableprops\itap2\trowd\cellx900\nestrow}{\nonesttables\par}\pard\intbl\itap1 Tail\cell\row\pard Body\par}"#,
        Some("83=T0"),
    ),
    (
        "itap3-word",
        r#"\trowd\cellx5000\pard\intbl\itap1 \cf81 Out\par\pard\intbl\itap2\cf82 A\par\pard\intbl\itap3\cf83 Deep\nestcell{\*\nesttableprops\itap3\trowd\cellx900\nestrow}{\nonesttables\par}\pard\intbl\itap2\cf84 B\nestcell{\*\nesttableprops\itap2\trowd\cellx900\nestrow}{\nonesttables\par}\pard\intbl\itap1\cf85 Tail\cell\row\pard\cf86 Body\par}"#,
        Some("81=C0.0.0,82=T0,83=T0,84=T0,85=C0.0.0,86=Main0"),
    ),
    (
        "many-par",
        r#"\trowd\cellx5000\pard\intbl\itap1 \cf91 A\par\pard\cf92\intbl B\par\pard\cf93\intbl C\cell\pard\row\pard\cf98 Body\par}"#,
        Some("91=C0.0.0,92=C0.0.0,93=C0.0.0,98=Main0"),
    ),
    (
        "missing-deep-nestcell",
        r#"\trowd\cellx5000\pard\intbl\itap1 \itap2\cf91 X\itap3\cf92 Y{\*\nesttableprops\itap3\trowd\clcbpat90\cellx800\nestrow}{\nonesttables\par}\itap2 Z\nestcell{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row}"#,
        None,
    ),
    (
        "missing-nestcell",
        r#"\trowd\cellx5000\pard\intbl\itap1 \itap2\cf91 X{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row\pard\cf98 Body\par}"#,
        None,
    ),
    (
        "multi-comment",
        r#"\trowd\cellx2400\cellx4800\pard\intbl {\*\atnid ME}{\*\atnauthor Eve}\chatn{\*\annotation \cf91 first}A\cell {\*\atnid ME}{\*\atnauthor Eve}\chatn{\*\annotation \cf92 second}B\cell \row\pard {\*\atnid ME}{\*\atnauthor Eve}\chatn{\*\annotation \cf93 outside}\cf94 Body\par}"#,
        Some("91=Comment0,92=Comment1,93=Comment2,94=Main0"),
    ),
    (
        "multi-pars",
        r#"\trowd\cellx2000\cellx4000\pard\intbl\cf91 A\par\cf92 B\cell\cf93 C\cell\row\pard\cf94 End\par}"#,
        Some("91=C0.0.0,92=C0.0.0,93=C0.0.1,94=Main0"),
    ),
    (
        "nested",
        r#"\trowd\cellx5000\cellx10000\intbl\itap1 \cf91 Outer \intbl\itap2 \cf92 inner-a\nestcell\intbl\itap2 \cf93 inner-b\nestcell{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}{\nonesttables ignored fallback}\intbl\itap1 \cf94 After\cell \cf95 Next\cell \row\pard \cf96 Body\par}"#,
        Some("91=T0,92=T0,93=T0,94=C0.0.0,95=C0.0.1,96=Main0"),
    ),
    (
        "nested-after-table",
        r#"\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell\pard\row\pard\cf93 Mid\par\trowd\cellx5000\pard\intbl\itap1 {\pard\intbl\itap2\cf94 X\nestcell}{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row\pard\cf98 Body\par}"#,
        Some("91=C0.0.0,92=C0.0.1,93=Main0,94=T1,80=T1,97=C1.0.0,98=Main1"),
    ),
    (
        "nested-box",
        r#"\trowd\cellx5000\intbl\itap1 Outer \intbl\itap2 Inner{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \cf91 red}}}\nestcell\intbl\itap2 {\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \highlight92 box2}}}\cf93 inner2\nestcell{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}{\nonesttables ignored fallback}\intbl\itap1 \cf94 tail\cell \row\pard {\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \cf95 box3}}}\cf96 Body\par}"#,
        Some("91=TextBox0,92=TextBox1,93=T0,94=C0.0.0,95=TextBox2,96=Main0"),
    ),
    (
        "nested-early",
        r#"\trowd\cellx5000\pard\intbl\itap1 \cf90 A{\pard\cf91\intbl\itap2 X\nestcell}{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row\pard\cf98 Body\par}"#,
        Some("90=T0,91=T0,80=T0,97=C0.0.0,98=Main0"),
    ),
    (
        "nested-early-itap",
        r#"\trowd\cellx5000\pard\intbl\itap1 \cf90 A{\pard\intbl\cf91\itap2 X\nestcell}{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row\pard\cf98 Body\par}"#,
        Some("90=T0,91=T0,80=T0,97=C0.0.0,98=Main0"),
    ),
    (
        "nested-foot-first",
        r#"\trowd\cellx5000\pard\intbl\itap1 A{\intbl\itap2\cf91 T{\footnote\ftnalt\cf92 E}\nestcell}{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row\pard X{\footnote\cf93 F}}"#,
        Some("91=T0,NOTE=T0,92=Endnote0,80=T0,97=C0.0.0,93=Footnote0"),
    ),
    (
        "nested-in-second-cell",
        r#"\trowd\cellx5000\cellx10000\intbl\itap1 \cf90 First\cell \cf91 Second \intbl\itap2 \cf92 inner-a\nestcell\intbl\itap2 \cf93 inner-b\nestcell{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}{\nonesttables ignored fallback}\intbl\itap1 \cf94 End\cell \row\pard \cf95 Body\par}"#,
        Some("90=C0.0.0,91=T0,92=T0,93=T0,94=C0.0.1,95=Main0"),
    ),
    (
        "nested-late-itap",
        r#"\trowd\cellx5000\pard\intbl\itap1 A{\intbl\highlight91\itap2 X\nestcell}{\intbl\cb92\itap2 Y\nestcell}{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\clcbpat81\cellx1600\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row\pard\cf98 Body\par}"#,
        Some("91=T0,92=T0,80=T0,81=T0,97=C0.0.0,98=Main0"),
    ),
    (
        "nested-next",
        r#"\trowd\cellx5000\pard\intbl\itap1 {\pard\intbl\itap2\cf91 X\nestcell}{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row\pard\cf93 Mid\par\trowd\cellx2200\cellx4400\pard\intbl\cf94 D\cell\cf95 E\cell\row\pard\cf98 Body\par}"#,
        Some("91=T0,80=T0,97=C0.0.0,93=Main0,94=C1.0.0,95=C1.0.1,98=Main1"),
    ),
    (
        "nested-note",
        r#"\trowd\cellx5000\intbl\itap1 \cf90 Outer \intbl\itap2 N{\footnote\cf91 F}\nestcell\intbl\itap2 Y{\footnote\ftnalt\cf92 E}\nestcell{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}{\nonesttables ignored fallback}\intbl\itap1 \cf93 tail\cell \row\pard Body{\footnote\cf94 F2}B{\footnote\ftnalt\cf95 E2}\par}"#,
        Some("90=T0,NOTE=T0,91=Footnote0,NOTE=T0,92=Endnote0,93=C0.0.0,94=Footnote1,95=Endnote1"),
    ),
    (
        "nested-notes",
        r#"\trowd\cellx5000\pard\intbl\itap1 \cf90 Before{\intbl\itap2\cf91 I{\footnote\cf92 F}\nestcell}{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row\pard Z{\footnote\ftnalt\cf94 E}\par}"#,
        Some("90=T0,91=T0,NOTE=T0,92=Footnote0,80=T0,97=C0.0.0,94=Endnote0"),
    ),
    (
        "nested-only",
        r#"\trowd\cellx5000\intbl\itap1 A{\intbl\itap2\cf99 X\nestcell}{\intbl\itap2\cf99 Y\nestcell}{\*\nesttableprops\itap2\trowd\cellx1000\cellx2000\nestrow}{\nonesttables\par}\intbl\itap1 B\cell\row\pard Body\par}"#,
        Some("99=T0,99=T0"),
    ),
    (
        "nested-row-repeat",
        r#"\trowd\cellx5000\pard\intbl\itap1 {\pard\intbl\itap2\cf91 X\nestcell}{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}{\pard\intbl\itap2\cf92 Y\nestcell}{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row\pard\cf98 Body\par}"#,
        Some("91=T0,80=T0,92=T0,80=T0,97=C0.0.0,98=Main0"),
    ),
    (
        "nested-same",
        r#"\trowd\cellx5000\intbl\itap1 \cf90 Outer \intbl\itap2 \cf90 a\nestcell\intbl\itap2 \cf90 b\nestcell{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}{\nonesttables ignored fallback}\intbl\itap1 \cf90 End\cell \row\pard \cf90 Body\par}"#,
        Some("90=T0,90=T0,90=T0,90=C0.0.0,90=Main0"),
    ),
    (
        "nested-split",
        r#"\trowd\cellx5000\pard\intbl\itap1 \itap2\cf91 X\nestcell\pard\intbl\itap2\cf92 Y\nestcell{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\clcbpat81\cellx1600\nestrow}{\nonesttables\par}\pard\cf93\intbl A\cell\pard\row\pard\cf98 Body\par}"#,
        Some("91=T0,92=T0,80=T0,81=T0,93=C0.0.0,98=Main0"),
    ),
    (
        "nested-then-b2b",
        r#"\trowd\cellx5000\pard\intbl\itap1 Out\par\pard\intbl\itap2\cf82 X\nestcell{\*\nesttableprops\itap2\trowd\cellx900\nestrow}{\nonesttables\par}\pard\intbl\itap1\cf83 Tail\cell\row\trowd\cellx3000\pard\intbl\cf84 Second\cell\row\pard\cf85 Body\par}"#,
        Some("82=T0,83=C0.0.0,84=C0.1.0,85=Main0"),
    ),
    (
        "nested-two",
        r#"\trowd\cellx5000\intbl\itap1 \cf90 A\intbl\itap2 \cf92 inner-a\nestcell\intbl\itap2 \cf93 inner-b\nestcell{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}{\nonesttables ignored fallback}\intbl\itap1 \cf91 B\intbl\itap2 \cf94 c\nestcell\intbl\itap2 \cf95 d\nestcell{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}{\nonesttables ignored fallback}\intbl\itap1 \cf96 C\cell \row\pard \cf97 Body\par}"#,
        Some("90=T0,92=T0,93=T0,91=T0,94=T0,95=T0,96=C0.0.0,97=Main0"),
    ),
    (
        "nestedgroup",
        r#"\trowd\cellx4000\intbl A{\intbl\itap2 \cf91 X\nestcell}{\intbl\itap2 \cf92 Y\nestcell}{\*\nesttableprops\itap2\trowd\cellx700\cellx1400\nestrow}{\nonesttables\par}\cf93 B\cell\row\pard\cf94 C\par}"#,
        Some("91=T0,92=T0,93=C0.0.0,94=Main0"),
    ),
    (
        "nestonly",
        r#"\trowd\cellx5000\pard\intbl\itap1 \itap2\cf91 X\nestcell{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row}"#,
        Some("91=T0,80=T0,97=C0.0.0"),
    ),
    (
        "nestrow-bare",
        r#"\trowd\cellx5000\pard\intbl\itap1 \cf81 Out{\*\nesttableprops\trowd\cellx900\nestrow}\cf84 Tail\cell\row\pard\cf85 Body\par}"#,
        None,
    ),
    (
        "nestrow-no-nestcell",
        r#"\trowd\cellx5000\pard\intbl\itap1 Out\par\pard\intbl\itap2\cf82 X{\*\nesttableprops\itap2\trowd\cellx900\nestrow}{\nonesttables\par}\pard\intbl\itap1\cf84 Tail\cell\row\pard\cf85 Body\par}"#,
        None,
    ),
    (
        "next-note",
        r#"\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell\pard\row\pard\cf93 after{\footnote\cf96 F}\par\trowd\cellx2200\cellx4400\pard\intbl\cf94 D\cell\cf95 E\cell\pard\row}"#,
        Some("91=C0.0.0,92=C0.0.1,93=Main0,96=Footnote0,94=C1.0.0,95=C1.0.1"),
    ),
    (
        "nooutertext",
        r#"\trowd\cellx5000\pard\intbl\itap1 {\pard\intbl\itap2\cf91 X\nestcell}{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\nestrow}{\nonesttables\par}\intbl\itap1\cell\row}"#,
        Some("91=T0,80=T0"),
    ),
    (
        "note-cf-valid",
        r#"\trowd\cellx2400\cellx4800\pard\intbl A{\footnote\cf1 mark}\cell B\cell \row\pard C\par}"#,
        Some("NOTE=C0.0.0"),
    ),
    (
        "note-inherit",
        r#"\trowd\cellx2000\pard\intbl A\cell\row\pard\intbl B{\footnote F}\cell\row\pard C\par}"#,
        Some("NOTE=C0.1.0"),
    ),
    (
        "note-nested-word",
        r#"\trowd\cellx5000\pard\intbl\itap1 Out\par\pard\intbl\itap2 X{\footnote F}\nestcell{\*\nesttableprops\itap2\trowd\cellx900\nestrow}{\nonesttables\par}\pard\intbl\itap1 Tail\cell\row\pard Body\par}"#,
        Some("NOTE=T0"),
    ),
    (
        "notes-in-box",
        r#"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt abc{\footnote\cf91 N}\cf92 End}}}{\footnote\ftnalt\cf93 E}\cf94 Body\par}"#,
        Some("91=TextBox0,92=TextBox0,93=Endnote0,94=Main0"),
    ),
    (
        "ord-hidden",
        r#"A{\*\vendor {\footnote\cf94 hidden}}B{\footnote\ftnalt\cf95 E}\par}"#,
        Some("95=Endnote0"),
    ),
    (
        "row-def",
        r#"\trowd\cellx2000\cellx4000\pard\intbl\cf91 A\cell\cf92 B\cell\pard\row\pard\cf93 End\par\trowd\cellx2000\cellx4000\pard\intbl\cf94 C\cell\cf95 D\cell\row\pard End\par}"#,
        Some("91=C0.0.0,92=C0.0.1,93=Main0,94=C1.0.0,95=C1.0.1"),
    ),
    (
        "row-split-pard",
        r#"\trowd\cellx2000\cellx4000\pard\intbl\cf81 A\cell\pard\cf82 Mid\par\pard\intbl\cf83 B\cell\row\pard\cf84 Body\par}"#,
        Some("81=C0.0.0,82=Main0,83=C0.0.1,84=Main1"),
    ),
    (
        "row-split-pard2",
        r#"\trowd\cellx2000\cellx4000\pard\intbl A\par\pard\cf82 Mid\par\pard\intbl B\cell C\cell\row\pard\cf84 Body\par\cf85 Two\par}"#,
        Some("82=Main0,84=Main1,85=Main2"),
    ),
    (
        "rows-pard-row",
        r#"\trowd\cellx2000\cellx4000\pard\intbl\cf81 A\cell\cf82 B\cell\pard\row\trowd\cellx2000\cellx4000\pard\intbl\cf83 C\cell\cf84 D\cell\pard\row\pard\cf85 Body\par}"#,
        Some("81=C0.0.0,82=C0.0.1,83=C0.1.0,84=C0.1.1,85=Main0"),
    ),
    (
        "same-inner",
        r#"\trowd\cellx5000\cellx10000\intbl\itap1 Outer \intbl\itap2 \cf91 a\nestcell\intbl\itap2 \cf92 b\nestcell{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}{\nonesttables ignored fallback}\intbl\itap1 After\cell \cf93 Outer2\cell \row\pard \cf94 Body\par}"#,
        Some("91=T0,92=T0,93=C0.0.1,94=Main0"),
    ),
    (
        "separated",
        r#"\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell\row\pard\cf93 Middle\par\trowd\cellx2200\cellx4400\pard\intbl\cf94 D\cell\cf95 E\cell\row\pard\cf98 Body\par}"#,
        Some("91=C0.0.0,92=C0.0.1,93=Main0,94=C1.0.0,95=C1.0.1,98=Main1"),
    ),
    (
        "several-cell-pars",
        r#"\trowd\cellx2400\cellx4800\pard\intbl \cf91 A\par\cf92 B\cell \cf93 C\par\cf94 D\cell \row\pard \cf95 E\par}"#,
        Some("91=C0.0.0,92=C0.0.0,93=C0.0.1,94=C0.0.1,95=Main0"),
    ),
    (
        "shape-text-row-in-cell",
        r#"\trowd\cellx2000\pard\intbl\cf81 A{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt\pard\intbl\cf82 S\cell\row}}}\cf83 B\cell\row\pard\cf84 End\par}"#,
        Some("82=TextBox0,81=C0.0.0,83=C0.0.0,84=Main0"),
    ),
    (
        "split",
        r#"\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell\pard\row\pard\cf93 Middle\par\trowd\cellx2200\cellx4400\pard\intbl\cf94 D\cell\cf95 E\cell\pard\row\pard\cf96 Body}"#,
        Some("91=C0.0.0,92=C0.0.1,93=Main0,94=C1.0.0,95=C1.0.1,96=Main1"),
    ),
    (
        "split-notes",
        r#"\trowd\cellx2200\cellx4400\pard\intbl A{\footnote\cf91 F}\cell\pard\cf92\intbl B{\footnote\ftnalt\cf93 E}\cell\pard\row\pard C{\footnote\cf94 F2}\par}"#,
        Some("NOTE=C0.0.0,91=Footnote0,92=C0.0.1,NOTE=C0.0.1,93=Endnote0,94=Footnote1"),
    ),
    (
        "stray-trowd",
        r#"\trowd\cellx2000\pard\cf81 Body1\par\cf82 Body2\par\trowd\cellx2000\pard\intbl\cf83 A\cell\row\pard\cf84 End\par}"#,
        Some("81=Main0,82=Main1,83=C0.0.0,84=Main2"),
    ),
    (
        "trailing-def",
        r#"\pard\cf81\intbl A\cell\pard\cf82\intbl B\cell\trowd\cellx2000\cellx4000\row\pard\cf85 Body\par}"#,
        Some("81=C0.0.0,82=C0.0.1,85=Main0"),
    ),
    (
        "two-boxes",
        r#"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \cf91 One\par\cf92 Two}}}{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \cf93 Three}}}\cf94 End\par}"#,
        Some("91=TextBox0,92=TextBox1,93=TextBox2,94=Main0"),
    ),
    (
        "two-nested",
        r#"\trowd\cellx5000\pard\intbl\itap1 \cf90 Outer {\pard\intbl\itap2\cf91 X\nestcell}{\pard\intbl\itap2\cf92 Y\nestcell}{\*\nesttableprops\itap2\trowd\clcbpat80\cellx800\clcbpat81\cellx1600\nestrow}{\nonesttables\par}\intbl\itap1 \cf97 End\cell\row\pard\cf98 Body\par}"#,
        Some("90=T0,91=T0,92=T0,80=T0,81=T0,97=C0.0.0,98=Main0"),
    ),
    (
        "two-rows",
        r#"\trowd\cellx2400\cellx4800\pard\intbl \cf91 A\cell \cf92 B\cell \row\pard \trowd\cellx2400\cellx4800\pard\intbl \cf94 C\cell \cf95 D\cell \row\pard \cf96 End\par}"#,
        Some("91=C0.0.0,92=C0.0.1,94=C0.1.0,95=C0.1.1,96=Main0"),
    ),
    (
        "two-tables",
        r#"\trowd\cellx2400\cellx4800\pard\intbl \cf91 A\cell \cf92 B\cell \row\pard \cf93 Body\par\trowd\cellx2400\cellx4800\pard\intbl \cf94 C\cell \cf95 D\cell \row\pard \cf96 End\par}"#,
        Some("91=C0.0.0,92=C0.0.1,93=Main0,94=C1.0.0,95=C1.0.1,96=Main1"),
    ),
    (
        "unbroken",
        r#"\trowd\cellx2200\cellx4400\pard\intbl\cf91 A\cell\cf92 B\cell\row\trowd\cellx2200\cellx4400\pard\intbl\cf94 D\cell\cf95 E\cell\row\pard\cf98 Body\par}"#,
        Some("91=C0.0.0,92=C0.0.1,94=C0.1.0,95=C0.1.1,98=Main0"),
    ),
    (
        "ungrouped-nestrow",
        r#"\trowd\cellx5000\pard\intbl\itap1 \itap2\cf91 X\nestrow\intbl\itap1 \cf97 End\cell\row}"#,
        None,
    ),
    (
        "valid-note",
        r#"\trowd\cellx5000\pard\intbl\itap1 A{\footnote\cf1 F}\cell\pard\row\pard B{\footnote\ftnalt E}\par}"#,
        Some("NOTE=C0.0.0"),
    ),
    (
        "valid-split",
        r#"\trowd\cellx2200\cellx4400\pard\intbl A\cell\pard\intbl B\cell\pard\row\pard C\par}"#,
        Some(""),
    ),
    // Paragraph marks in field results and deletions end no main-story
    // paragraph, and an escaped line break is a paragraph mark.
    (
        "field-result-paragraphs",
        r#"{\field{\*\fldinst TOC}{\fldrslt A\par B}}\par\cf99 X\par\cf98 Y\par}"#,
        Some("99=Main1,98=Main2"),
    ),
    (
        "deleted-paragraph-mark",
        r#" A{\deleted\par}B\cf99 X\par\cf98 Y\par}"#,
        Some("99=Main0,98=Main1"),
    ),
    (
        "escaped-line-break",
        " A\\par\\cf97 B\\\n\\cf99 X\\par\\cf98 Y\\par}",
        Some("97=Main1,99=Main2,98=Main3"),
    ),
    // Field text after a table does not close it, so the next mark does.
    (
        "field-after-table",
        r#"\trowd\cellx2000\pard\intbl A\cell\row\pard{\field{\*\fldinst PAGE}{\fldrslt 1}}\par\cf99 X\par\cf98 Y\par}"#,
        Some("99=Main0,98=Main1"),
    ),
    // Row and cell shading outside a row definition stays with its paragraph.
    (
        "cell-shading-in-body",
        r#"First\par \clcbpat65535 T\par}"#,
        Some("65535=Main1"),
    ),
    (
        "cell-shading-in-field",
        r#"A{\field{\*\fldinst PAGE}{\fldrslt \clcbpat65535 T}}B\par}"#,
        Some("65535=Main0"),
    ),
    // A row definition that no row uses belongs to no table.
    (
        "unused-row-definition",
        r#"\trowd\clcbpat99\cellx2000\pard Body\par\cf98 Next\par}"#,
        Some("99=Document,98=Main1"),
    ),
    // Spaces between groups leave the paragraph count uncertain.
    (
        "space-after-table",
        r#"\trowd\cellx2000\pard\intbl A\cell\row {\pard\par}\cf99 X\par\cf98 Y\par}"#,
        Some("99=Document,98=Document"),
    ),
];

fn short(location: &Location) -> String {
    match location {
        Location::TableCell { table, row, column } => format!("C{table}.{row}.{column}"),
        Location::Table { index } => format!("T{index}"),
        Location::Paragraph { story, index } | Location::Note { story, index } => {
            format!("{story:?}{index}")
        },
        other => format!("{other:?}"),
    }
}

#[test]
fn selector_locations_follow_the_parsed_structure() {
    let mut failures = Vec::new();
    for (name, body, expected) in CASES {
        let input = format!("{PALETTE}{body}");
        let result = convert(input.as_bytes(), FileFormat::Docx, &Options::new());
        let actual = result.ok().map(|result| {
            let package = litchi_docx::Package::from_bytes(&result.output).unwrap();
            litchi_docx::compose::read(&package).unwrap();
            let findings = result
                .report
                .findings()
                .iter()
                .filter_map(|f| match &f.reason {
                    Reason::UnreadableColorSelector { index, .. } => {
                        Some(format!("{index}={}", short(&f.location)))
                    },
                    Reason::UnmappedSourceItem { name }
                        if matches!(
                            name.as_str(),
                            r"Body/cell/Text/\footnote" | r"Body/cell/Text/\endnote"
                        ) =>
                    {
                        Some(format!("NOTE={}", short(&f.location)))
                    },
                    _ => None,
                });
            let mut findings = findings.collect::<Vec<_>>();
            findings.sort_unstable();
            findings
        });
        let wanted = expected.map(|expected| {
            let parts = expected.split(',').filter(|part| !part.is_empty());
            let mut wanted = parts.map(str::to_owned).collect::<Vec<_>>();
            wanted.sort_unstable();
            wanted
        });
        if actual != wanted {
            failures.push(format!("{name}: expected {expected:?}, got {actual:?}"));
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

#[test]
fn unstarred_nested_table_properties_report_nothing_new() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/tdf117268.rtf"
    );
    let result = convert(
        &std::fs::read(path).unwrap(),
        FileFormat::Docx,
        &Options::new(),
    )
    .unwrap();
    assert!(
        !result.report.has_dropped(),
        "{:?}",
        result.report.findings()
    );
}

#[test]
fn resolved_selectors_survive_a_spent_finding_budget() {
    // Later unmapped controls spend the budget before the parse ends.
    let input = format!(
        r"{PALETTE}\trowd\cellx2000\pard\intbl\cf81 A\cell\row\pard {}Body\par}}",
        r"{\*\unknowndest x}".repeat(40)
    );
    let options = Options::new().limits(Limits::new().max_findings(8));
    let result = convert(input.as_bytes(), FileFormat::Docx, &options).unwrap();
    assert!(result.report.omitted_findings() > 0);
    assert!(
        result.report.findings().iter().any(|f| matches!(
            (&f.reason, &f.location),
            (
                Reason::UnreadableColorSelector { index, .. },
                Location::TableCell { table: 0, row: 0, column: 0 },
            ) if index == "81"
        )),
        "{:?}",
        result.report.findings()
    );
}
