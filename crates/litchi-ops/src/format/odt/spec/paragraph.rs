use super::{ALIGN, COLOR, PropSpec, RUN_PROPS, SIGNED, SPACING, ValueType, create};

/// The paragraph table plus the heading's outline level.
pub(crate) static HEADING_PROPS: &[PropSpec] = &{
    let run = RUN_PROPS;
    [
        run[0],
        run[1],
        create("align", ValueType::Token(&ALIGN)),
        create("spaceBefore", ValueType::Length(SPACING)),
        create("spaceAfter", ValueType::Length(SPACING)),
        create("indent", ValueType::Length(SIGNED)),
        create("rightIndent", ValueType::Length(SIGNED)),
        create("firstLineIndent", ValueType::Length(SIGNED)),
        create("lineSpacing", ValueType::Text),
        create("keepNext", ValueType::Bool),
        create("pageBreakBefore", ValueType::Bool),
        create("shading", COLOR),
        run[2],
        run[3],
        run[4],
        run[5],
        run[6],
        run[7],
        run[8],
        run[9],
        run[10],
        run[11],
        run[12],
        run[13],
        create("keepLines", ValueType::Bool),
        create("widowControl", ValueType::Bool),
        create("contextualSpacing", ValueType::Bool),
        create("tabs", ValueType::List),
        create("border.top", ValueType::Text),
        create("border.bottom", ValueType::Text),
        create("border.left", ValueType::Text),
        create("border.right", ValueType::Text),
        create("padding.top", super::TABLE_LENGTH),
        create("padding.bottom", super::TABLE_LENGTH),
        create("padding.left", super::TABLE_LENGTH),
        create("padding.right", super::TABLE_LENGTH),
        create("pbdr.top", ValueType::Text),
        create("pbdr.bottom", ValueType::Text),
        create("pbdr.left", ValueType::Text),
        create("pbdr.right", ValueType::Text),
        create("fill", COLOR),
        create("shading.fill", COLOR),
        create("level", ValueType::Int),
    ]
};

pub(crate) static PARAGRAPH_PROPS: &[PropSpec] = HEADING_PROPS.split_at(HEADING_PROPS.len() - 1).0;
