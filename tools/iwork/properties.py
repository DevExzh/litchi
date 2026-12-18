"""Relate change-set fields to static properties in the bundled declarations."""

import re

SUFFIX = "PropertyChangeSetArchive"
BLOCKS = {
    "TSDSOS.BaseShapeStyle": "TSD.ShapeStylePropertiesArchive",
    "TSDSOS.MediaStyle": "TSD.MediaStylePropertiesArchive",
    "TSWPSOS.CharacterStyle": "TSWP.CharacterStylePropertiesArchive",
    "TSWPSOS.ColumnStyle": "TSWP.ColumnStylePropertiesArchive",
    "TSWPSOS.DropCapSpecificStyle": "TSWP.DropCapStylePropertiesArchive",
    "TSWPSOS.DropCapStyle": "TSWP.DropCapStylePropertiesArchive",
    "TSWPSOS.ListStyle": "TSWP.ListStyleArchive",
    "TSWPSOS.ParagraphSpecificStyle": "TSWP.ParagraphStylePropertiesArchive",
    "TSWPSOS.ParagraphStyle": "TSWP.ParagraphStylePropertiesArchive",
    "TSWPSOS.ShapeStyle": "TSWP.ShapeStylePropertiesArchive",
    "TSWPSOS.TOCEntryStyle": "TSWP.TOCEntryStylePropertiesArchive",
    "KNSOS.MotionBackgroundStyle": "KN.MotionBackgroundStylePropertiesArchive",
    "KNSOS.SlideStyle": "KN.SlideStylePropertiesArchive",
    "TNSOS.SheetStyle": "TN.SheetStylePropertiesArchive",
    "TSTSOS.TableCellStyle": "TST.CellStylePropertiesArchive",
    "TSTSOS.TableStyle": "TST.TableStylePropertiesArchive",
}
CHARTS = {
    "Chart": ("Chart", "tschchartinfo"),
    "ChartAxis": ("ChartAxis", "tschchartaxis"),
    "ChartSeries": ("ChartSeries", "tschchartseries"),
    "ChartLegend": ("Legend", "tschlegendmodel"),
    "ChartReferenceLine": ("ReferenceLine", "tschreferenceline"),
}
ALIASES = {
    "text_shadow": "shadow",
    "text_background": "background_color",
    "character_stroke": "tsd_stroke",
    "character_fill": "tsd_fill",
    "character_fill_should_fill_text_container": "tsd_fill_should_fill_text_container",
    "drop_cap_model": "drop_cap",
    "paragraph_fill": "fill",
    "following_paragraph_style": "following_style",
    "initial_list_style": "list_style",
    "outline_style_type": "outline_style",
    "paragraph_rule_offset": "historical_rule_offset",
    "paragraph_rule_width": "rule_width",
    "paragraph_stroke": "stroke",
    "show_in_t_o_c_navigator": "show_in_toc_navigator",
    "shrink_text_to_fit": "shrink_to_fit",
    "default_paragraph_style": "paragraph_style",
    "toc_show_page_number": "show_page_number",
    "toc_page_number_style": "page_number_style",
    "list_font_color": "font_color",
    "list_label_geometry_array": "geometries",
    "list_label_image_data_array": "images",
    "list_label_indent_array": "indents",
    "list_label_number_array": "number_types",
    "list_label_tiered_number_array": "tiered_numbers",
    "list_label_string_array": "strings",
    "list_text_indent_array": "text_indents",
    "list_label_type_array": "label_types",
    "name": "background_name",
    "random_seed": "random_number_seed",
    "slide_transition": "transition",
    "banded_cell_fill": "banded_fill",
    "stroke_preset_list_object": "stroke_preset_list",
    "vertical_strokes_visible": "v_strokes_visible",
    "horizontal_strokes_visible": "h_strokes_visible",
    "header_row_sep_visible": "hr_separator_visible",
    "header_col_sep_visible": "hc_separator_visible",
    "footer_sep_visible": "footer_separator_visible",
    "border_strokes_visible": "table_border_visible",
}


def target(group, name):
    if group.startswith("TSCHSOS."):
        parts = re.fullmatch(r"TSCHSOS\.(.+?)(NonStyle|Style)", group)
        if not parts or parts[1] not in CHARTS:
            return None
        family, kind = parts.groups()
        owner, prefix = CHARTS[family]
        if family == "ChartSeries":
            name = re.sub(r"^(area|bar|column|line|pie)3d_", r"3d\1_", name)
        return f"TSCH.Generated.{owner}{kind}Archive", prefix + name.replace("_", "")
    if group == "TSTSOS.TableCellStyle" and name == "fill":
        name = "cell_fill"
    if group == "TSTSOS.TableStyle":
        if name.startswith("body_"):
            name = "table_" + name
        name = name.replace("de_emphasis", "deemphasis")
    if group in BLOCKS:
        return BLOCKS[group], ALIASES.get(name, name)
    return None


def note(item, meaning):
    # Field-specific guidance from the hand-written chapters takes precedence.
    if not item.meaning:
        item.basis = "Layout"
        item.meaning = meaning


def mask_note(item, group, sibling):
    note(
        item,
        f"Undefined flag for `{group}#{sibling.number}`. Preserve absent, false and true separately from an explicit reset.",
    )


def describe_spec(name, fields):
    reset = next(
        (f for f in fields.values() if f.name == "unset" and f.type == "bool"), None
    )
    for f in fields.values():
        if reset:
            if f is reset:
                note(
                    f,
                    "True requests a reset. False selects the supplied value, including zero or false.",
                )
            elif f.name.endswith("_undefined"):
                sibling = fields.get(f.number - 1)
                if sibling and f.name == sibling.name + "_undefined":
                    mask_note(f, name, sibling)
            else:
                note(
                    f,
                    f"Value for the operation when `{name}#{reset.number}` is false. Check the field's own presence and cardinality.",
                )
        elif f.name.startswith("spec_set_"):
            note(
                f,
                "Whole-property operation. Check the nested `unset` flag for a reset.",
            )
        elif f.name.startswith("spec_"):
            note(
                f,
                "Partial operation on the named component. Preserve other components when editing it.",
            )


def value_field(messages, operation):
    """Unwrap both the operation and its complete replacement, if unambiguous."""
    wrapper = messages[operation.type]
    setters = [x for x in wrapper.fields.values() if x.name.startswith("spec_set_")]
    if len(setters) != 1:
        return None
    fields = messages[setters[0].type].fields.values()
    values = [
        f for f in fields if f.name != "unset" and not f.name.endswith("_undefined")
    ]
    if len(values) != 1 or not any(
        f.name == "unset" and f.type == "bool" for f in fields
    ):
        return None
    return values[0]


def static_property(messages, group, key):
    target_name = target(group, key)
    if not target_name:
        return None
    name, prop = target_name
    # Generated chart names insert separators within numeric suffixes.
    # Only accept a unique match inside the expected owner and style block.
    if name not in messages:
        return None
    candidates = [
        f
        for f in messages[name].fields.values()
        if (f.name.replace("_", "") if name.startswith("TSCH.Generated.") else f.name)
        == prop
    ]
    return (name, candidates[0]) if len(candidates) == 1 else None


def annotate_properties(messages):
    for name, message in messages.items():
        if "SOS." not in name:
            continue
        if name.split(".")[-1].startswith("Spec"):
            describe_spec(name, message.fields)
        if not name.endswith(SUFFIX):
            continue
        for op in message.fields.values():
            if op.name == "super":
                note(
                    op,
                    "Inherited changes. Apply the field numbers of the embedded change set in its own scope.",
                )
                continue
            mask = message.fields.get(op.number + 1)
            if (
                not mask
                or mask.type != "bool"
                or mask.name != op.name + "_undefined"
                or op.kind != "message"
            ):
                continue
            mask_note(mask, name, op)
            op.related.append(f"{name}#{mask.number}")
            mask.related.append(f"{name}#{op.number}")
            meaning = f"Operation on `{op.name}`. Separate undefined flag in field {mask.number}."
            dest = static_property(messages, name.removesuffix(SUFFIX), op.name)
            value = value_field(messages, op)
            if not dest or not value:
                note(op, meaning + " No unique stored counterpart is identified.")
                continue
            owner, stored = dest
            address = f"{owner}#{stored.number}"
            op.related.append(address)
            stored.related.append(f"{name}#{op.number}")
            meaning += f" Corresponding stored field `{address}` (`{stored.name}`)."
            if value.type != stored.type:
                meaning += f" The setter uses `{value.type}` and the stored field uses `{stored.type}`. Check the target domain before conversion."
            note(op, meaning)
            note(
                stored,
                f"Stored value of `{op.name}`. Its change set carries a separate operation and undefined flag.",
            )
    annotate_chart_fields(messages)


# A generic chart property omits the role between the owner and key.
# Keep numeric qualifiers (1_0, 2_3) and the order of 3D qualifiers.
CHART_ROLES = {
    "Chart": "default area bar line pie column bubble scatter stackedarea stackedbar",
    "ChartAxis": "default category value polarcategory multidata",
    "ChartSeries": (
        "default area bubble scatter pie line radararea mixedarea mixedline bar "
        "mixedcolumn mixed stackedarea stackedbar radar 3darea 3dbar 3dcolumn "
        "3dline 3dpie donut column stacked"
    ),
    "Legend": "default",
    "ReferenceLine": "default",
}


def annotate_chart_fields(messages):
    """Link roles within a chart owner, and names within a legacy style block."""
    for owner, prefix in CHARTS.values():
        base = f"TSCH.Generated.{owner}"
        generic_name = base + "GenericPropertyMapArchive"
        if generic_name not in messages:
            continue
        generic = messages[generic_name]
        # Reject ambiguous matches, including new fields that differ only
        # in their underscore placement.
        keys = {}
        for field in generic.fields.values():
            if field.name.startswith(prefix):
                keys.setdefault(field.name.replace("_", ""), []).append(field)
        roles = {tag: [] for tag in generic.fields}
        for suffix in ("StyleArchive", "NonStyleArchive"):
            name = base + suffix
            legacy_name = f"TSCH.PreUFF.{owner}{suffix}"
            if name not in messages:
                continue
            current = messages[name]
            for tag, field in current.fields.items():
                matches = []
                for role in CHART_ROLES[owner].split():
                    full = field.name.replace("_", "")
                    if full.startswith(prefix + role):
                        key = prefix + full[len(prefix + role) :]
                        matches.extend((role, item) for item in keys.get(key, []))
                if len(matches) != 1:
                    continue
                role, item = matches[0]
                if item.type != field.type or item.label != field.label:
                    continue
                roles[item.number].append(role)
                item.related.append(f"{name}#{tag}")
                field.related.append(f"{generic_name}#{item.number}")
            if legacy_name in messages:
                legacy_chart_block(messages, prefix, legacy_name, name)
        for tag, item in generic.fields.items():
            owners = roles[tag]
            if owners:
                note(
                    item,
                    "Generic property key. Select the concrete field by role and style block. Matching roles include "
                    + ", ".join(owners)
                    + ".",
                )


def legacy_chart_block(messages, prefix, legacy_name, current_name):
    """Numbers are local to each declaration, including inherited properties."""
    current = {}
    for field in messages[current_name].fields.values():
        current.setdefault(field.name.replace("_", ""), []).append(field)
    for old in messages[legacy_name].fields.values():
        if not old.name.startswith(prefix):
            continue
        candidates = current.get(old.name.replace("_", ""), [])
        if len(candidates) != 1 or old.label != candidates[0].label:
            continue
        field = candidates[0]
        address = f"{current_name}#{field.number}"
        text = f"Legacy field corresponding by name to `{address}`."
        if field.type != old.type:
            text += f" Convert `{old.type}` to `{field.type}` before reusing the value."
        old.related.append(address)
        field.related.append(f"{legacy_name}#{old.number}")
        note(old, text)
