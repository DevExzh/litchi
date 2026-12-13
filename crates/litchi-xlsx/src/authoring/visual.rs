//! Core visual conditional formats and their paired Office 2010 data bars.

use super::objects::{FormatGroup, VisualFormat, VisualRule};
use super::opc::escape;
use super::write::sqref;
use crate::conditional_formatting::{Color, Value};
use std::fmt::Write as _;

fn color(xml: &mut String, tag: &str, color: &Color) {
    let _ = write!(xml, "<{tag}");
    if let Some(auto) = color.automatic {
        let _ = write!(xml, " auto=\"{}\"", u8::from(auto));
    }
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

pub(super) fn core(xml: &mut String, format: &VisualFormat, sheet: usize, priority: usize) {
    let rule = &format.rule;
    let kind = match rule {
        VisualRule::ColorScale(_) => "colorScale",
        VisualRule::IconSet(_) => "iconSet",
        VisualRule::DataBar(_) => "dataBar",
    };
    let _ = write!(xml, "<cfRule type=\"{kind}\" priority=\"{priority}\"");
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
    xml.push_str("</cfRule>");
}

pub(super) fn extensions(xml: &mut String, groups: &[FormatGroup<'_>], sheet_index: usize) {
    let mut started = false;
    for group in groups {
        let mut opened = false;
        for (priority, format) in &group.rules {
            let super::objects::Format::Visual(format) = format else {
                continue;
            };
            let VisualRule::DataBar(bar) = &format.rule else {
                continue;
            };
            if !started {
                xml.push_str("<extLst><ext uri=\"{78C0D931-6437-407D-A8EE-F0AAD7539E65}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:conditionalFormattings xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">");
                started = true;
            }
            if !opened {
                xml.push_str("<x14:conditionalFormatting>");
                opened = true;
            }
            let _ = write!(
                xml,
                "<x14:cfRule type=\"dataBar\" id=\"{}\"><x14:dataBar minLength=\"{}\" maxLength=\"{}\" showValue=\"{}\" direction=\"{}\" axisPosition=\"{}\">",
                id(sheet_index, *priority),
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
            xml.push_str("</x14:dataBar></x14:cfRule>");
        }
        if opened {
            let _ = write!(
                xml,
                "<xm:sqref>{}</xm:sqref></x14:conditionalFormatting>",
                sqref(group.ranges)
            );
        }
    }
    if started {
        xml.push_str("</x14:conditionalFormattings></ext></extLst>");
    }
}
