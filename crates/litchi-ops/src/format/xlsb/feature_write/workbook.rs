//! Workbook settings: calculation, dates, flags and the theme.

use super::*;

impl Xlsb {
    pub(in crate::format::xlsb) fn try_set_workbook(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        use super::super::spec::{BookSetting, WORKBOOK_TABLE};
        use xlsb::calc::{Delta, Mode};
        if !target.path().is_some_and(|path| path.path().is_root())
            || !props
                .iter()
                .any(|(key, _)| WORKBOOK_TABLE.lookup(key.as_str()).is_some())
        {
            return Ok(None);
        }
        // Document properties live in other parts. An unknown key is refused
        // there under its own name.
        let (mut settings, mut rest) = (Props::new(), Props::new());
        for (key, value) in props.iter() {
            let part = match WORKBOOK_TABLE.lookup(key.as_str()) {
                Some(_) => &mut settings,
                None => &mut rest,
            };
            part.push(key.reborrow(), value.reborrow());
        }
        if !rest.is_empty() {
            let (middle, prior) = self.apply_other_properties(target, &rest, limits)?;
            let Some(last) = middle.try_set_workbook(target, &settings, limits)? else {
                return Ok(None);
            };
            return self.combine(prior, last, limits).map(Some);
        }
        crate::format::xlsb::write::check_layout_limits(0, limits)?;
        let base = self.editor_for_write()?;
        let previous = crate::format::xlsb::projection(&base)?.calc();
        let mut calculation = previous.clone();
        let mut date = None;
        let mut flags = xlsb::workbook::Flags::default();
        let (mut colors, mut fonts) = ([None; 12], [const { None }; 4]);
        for (setter, key, value) in admit(&WORKBOOK_TABLE, Operation::Set, props)? {
            match (setter, value) {
                (BookSetting::Date1904, Arg::Bool(on)) => date = Some(on),
                (BookSetting::Mode, Arg::Text(mode)) => {
                    calculation.set_mode(match mode.as_str() {
                        "auto" => Mode::Auto,
                        "manual" => Mode::Manual,
                        "autoExceptTables" => Mode::AutoNoTables,
                        _ => return Err(invalid(key, "invalid calculation mode")),
                    });
                },
                (BookSetting::Switch(flag), Arg::Bool(on)) => {
                    calculation
                        .set_opt(flag, on)
                        .map_err(|_| invalid(key, "invalid calculation option"))?;
                },
                (BookSetting::Count, Arg::Int(n)) => {
                    calculation.set_iters(n as u32);
                },
                (BookSetting::Delta, Arg::Number(n)) => {
                    calculation.set_delta(
                        Delta::new(n).map_err(|_| invalid(key, "invalid iteration delta"))?,
                    );
                },
                (BookSetting::ThemeColor(slot), Arg::Color(color)) => {
                    colors[slot] = Some(
                        crate::format::workbook::settings::theme_rgb(&color)
                            .map_err(|error| error.with_property_wire(key))?,
                    );
                },
                (BookSetting::ThemeFont(slot), Arg::Text(name)) => {
                    litchi_drawingml::theme::direct::validate_typeface(slot, &name)
                        .map_err(|reason| invalid(key, reason))?;
                    fonts[slot] = Some(name);
                },
                (BookSetting::FilterPrivacy, Arg::Bool(on)) => flags.filter_privacy = Some(on),
                (BookSetting::LockStructure, Arg::Bool(on)) => flags.lock_structure = Some(on),
                (BookSetting::LockWindows, Arg::Bool(on)) => flags.lock_windows = Some(on),
                (BookSetting::ShowObjects, Arg::Text(show)) => {
                    use xlsb::workbook::ShowObjects;
                    flags.show_objects = Some(match show.as_str() {
                        "all" => ShowObjects::All,
                        "placeholders" => ShowObjects::Placeholders,
                        "none" => ShowObjects::None,
                        _ => return Err(invalid(key, "invalid object visibility")),
                    });
                },
                _ => return Err(invalid(key, "invalid workbook setting")),
            }
        }
        let changed = &calculation != previous;
        self.edit_settings(&base, limits, &mut |edit| {
            edit.set_workbook_settings(date, changed.then_some(&calculation))?;
            if flags != xlsb::workbook::Flags::default() {
                edit.set_workbook_flags(&flags)?;
            }
            if colors.iter().any(Option::is_some) || fonts.iter().any(Option::is_some) {
                edit.set_theme_fields(&colors, &fonts).map_err(|refusal| {
                    // The workbook has no theme that can hold the value.
                    let key = props.iter().map(|(key, _)| key.as_str()).find(|key| {
                        key.get(..6)
                            .is_some_and(|s| s.eq_ignore_ascii_case("theme."))
                    });
                    match (refusal, key) {
                        (xlsb::package::PackageError::Refused(refusal), Some(key)) => {
                            error(Code::UnsupportedProperty, refusal.reason())
                                .with_property_wire(key.to_owned())
                        },
                        (other, _) => native(other),
                    }
                })?;
            }
            Ok(())
        })
        .map(Some)
    }

    /// Publish one edit of the workbook and worksheet settings of `base`,
    /// this handle's editor.
    pub(in crate::format::xlsb) fn edit_settings(
        &self,
        base: &xlsb::Package,
        limits: &SemanticLimits,
        change: &mut dyn FnMut(&mut xlsb::sheet::settings::Edit) -> Result<()>,
    ) -> Result<Commit> {
        let mut edit = base.edit_worksheet_settings_with_options(feature_edit_options!(
            settings,
            limits.max_snapshot_bytes()
        ))?;
        change(&mut edit)?;
        self.publish(
            edit.commit().map_err(native)?,
            1,
            limits.max_snapshot_bytes(),
        )
    }
}
