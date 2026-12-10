//! Core visual conditional formats and their paired Office 2010 data bars.

use super::model::{CfRule, ConditionalFormat, Sheet, VisualRule};
use super::opc::escape;
use super::write::sqref;
use crate::conditional_formatting::{Color, Value};
use std::fmt::Write as _;

fn color(xml: &mut String, tag: &str, color: &Color) {
    let _ = write!(xml, "<{tag}");
    if let Some(rgb) = color.rgb {
        let _ = write!(xml, " rgb=\"{rgb}\"");
    }
    if let Some(index) = color.indexed {
        let _ = write!(xml, " indexed=\"{index}\"");
    }
    if let Some(theme) = color.theme {
        let _ = write!(xml, " theme=\"{theme}\"");
    }
    if let Some(tint) = color.tint {
        let _ = write!(xml, " tint=\"{tint}\"");
    }
    xml.push_str("/>");
}

fn thresholds(xml: &mut String, values: &[Value], extended: bool) {
    let tag = if extended { "x14:cfvo" } else { "cfvo" };
    for value in values {
        let _ = write!(xml, "<{tag} type=\"{}\"", value.kind.as_str());
        if !value.greater_than_or_equal {
            xml.push_str(" gte=\"0\"");
        }
        if let Some(text) = &value.value {
            if extended {
                let _ = write!(xml, "><xm:f>{}</xm:f></{tag}>", escape(text));
                continue;
            }
            let _ = write!(xml, " val=\"{}\"", escape(text));
        }
        xml.push_str("/>");
    }
}

fn id(sheet: usize, priority: usize) -> String {
    format!(
        "{{00000000-0000-4000-8000-{:04X}{:08X}}}",
        sheet + 1,
        priority
    )
}

pub(super) fn core(
    xml: &mut String,
    rule: &VisualRule,
    format: &ConditionalFormat,
    sheet: usize,
    priority: usize,
) {
    let kind = match rule {
        VisualRule::ColorScale(_) => "colorScale",
        VisualRule::IconSet(_) => "iconSet",
        VisualRule::DataBar(_) => "dataBar",
    };
    let _ = write!(
        xml,
        "<conditionalFormatting sqref=\"{}\"><cfRule type=\"{kind}\" priority=\"{priority}\"",
        sqref(&format.ranges)
    );
    if format.stop_if_true {
        xml.push_str(" stopIfTrue=\"1\"");
    }
    xml.push('>');
    match rule {
        VisualRule::ColorScale(scale) => {
            xml.push_str("<colorScale>");
            thresholds(xml, &scale.thresholds, false);
            for c in &scale.colors {
                color(xml, "color", c);
            }
            xml.push_str("</colorScale>");
        },
        VisualRule::IconSet(icons) => {
            let _ = write!(
                xml,
                "<iconSet iconSet=\"{}\" reverse=\"{}\" showValue=\"{}\">",
                icons.set.as_str(),
                u8::from(icons.reverse),
                u8::from(icons.show_value)
            );
            thresholds(xml, &icons.thresholds, false);
            xml.push_str("</iconSet>");
        },
        VisualRule::DataBar(bar) => {
            let _ = write!(
                xml,
                "<dataBar minLength=\"{}\" maxLength=\"{}\" showValue=\"{}\">",
                bar.min_length,
                bar.max_length,
                u8::from(bar.show_value)
            );
            thresholds(xml, &bar.thresholds, false);
            for c in &bar.colors {
                color(xml, "color", &c.color);
            }
            let _ = write!(
                xml,
                "</dataBar><extLst><ext uri=\"{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:id>{}</x14:id></ext></extLst>",
                id(sheet, priority)
            );
        },
    }
    xml.push_str("</cfRule></conditionalFormatting>");
}

pub(super) fn extensions(xml: &mut String, sheet: &Sheet, sheet_index: usize) {
    let mut started = false;
    for (index, format) in sheet.conditional_formats.iter().enumerate() {
        let CfRule::Visual(VisualRule::DataBar(bar)) = &format.rule else {
            continue;
        };
        if !started {
            xml.push_str("<extLst><ext uri=\"{78C0D931-6437-407D-A8EE-F0AAD7539E65}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:conditionalFormattings xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">");
            started = true;
        }
        let _ = write!(
            xml,
            "<x14:conditionalFormatting><x14:cfRule type=\"dataBar\" id=\"{}\"><x14:dataBar minLength=\"{}\" maxLength=\"{}\" showValue=\"{}\" direction=\"{}\" axisPosition=\"{}\">",
            id(sheet_index, index + 1),
            bar.min_length,
            bar.max_length,
            u8::from(bar.show_value),
            bar.direction.as_str(),
            bar.axis_position.as_str()
        );
        thresholds(xml, &bar.thresholds, true);
        for c in &bar.colors {
            color(xml, "x14:fillColor", &c.color);
        }
        let _ = write!(
            xml,
            "</x14:dataBar></x14:cfRule><xm:sqref>{}</xm:sqref></x14:conditionalFormatting>",
            sqref(&format.ranges)
        );
    }
    if started {
        xml.push_str("</x14:conditionalFormattings></ext></extLst>");
    }
}
