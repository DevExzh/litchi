//! Sparse timing edits do not need to interpret the target's preset.
use super::index::{Edits, Index};
use super::{Playback, Result, unsupported};

impl Index<'_> {
    pub(super) fn change(
        &self,
        edits: &mut Edits,
        i: usize,
        old: &Playback,
        new: &Playback,
        id: &mut u32,
    ) -> Result<()> {
        let (a, b) = (&old.timing, &new.timing);
        if a.shape_id != b.shape_id
            || a.group_id != b.group_id
            || old.paragraph != new.paragraph
            || old.chart_build != new.chart_build
        {
            return Err(unsupported());
        }
        if a.delay != b.delay {
            self.set(edits, self.condition(i)?, "delay", b.delay.to_string());
        }
        if a.auto_reverse != b.auto_reverse {
            self.set(edits, i, "autoRev", u8::from(b.auto_reverse).to_string());
        }
        for (name, before, after) in [
            ("accel", a.acceleration, b.acceleration),
            ("decel", a.deceleration, b.deceleration),
        ] {
            if before != after {
                self.set(
                    edits,
                    i,
                    name,
                    after
                        .ok_or_else(unsupported)?
                        .thousandths_percent()
                        .to_string(),
                );
            }
        }
        if a.restart != b.restart {
            self.set(
                edits,
                i,
                "restart",
                b.restart.ok_or_else(unsupported)?.as_str().to_string(),
            );
        }
        if a.repeat != b.repeat {
            self.set(
                edits,
                i,
                "repeatCount",
                b.repeat.ok_or_else(unsupported)?.write_value(),
            );
        }
        if a.trigger != b.trigger {
            self.set(edits, i, "nodeType", b.trigger.node_type().into());
        }
        let preset = a.effect != b.effect
            || a.direction != b.direction
            || old.motion_path != new.motion_path;
        if !preset && a.duration == b.duration {
            return Ok(());
        }
        let list = self.child(i, b"p:childTnLst")?;
        let dur = b.duration.as_milliseconds().ok_or_else(unsupported)?;
        if self.attr(i, b"dur").is_some() || b.effect.preset_id() == 1 {
            self.set(edits, i, "dur", dur.to_string());
        }
        if preset {
            // Replacing a preset changes its playback primitives. Do not drop
            // application-specific behaviors or references to their time IDs.
            for j in self.children(list) {
                if !matches!(
                    self.tags[j].name,
                    b"p:set"
                        | b"p:anim"
                        | b"p:animScale"
                        | b"p:animRot"
                        | b"p:animEffect"
                        | b"p:animMotion"
                ) {
                    return Err(unsupported());
                }
            }
            let mut buf = String::new();
            new.write(&mut buf, id, dur)?;
            self.set(edits, i, "presetID", b.effect.preset_id().to_string());
            self.set(edits, i, "presetClass", b.effect.preset_class().into());
            self.set(edits, i, "presetSubtype", new.subtype()?.to_string());
            let (_, tail) = buf.split_once("<p:childTnLst>").ok_or_else(unsupported)?;
            let (body, _) = tail
                .rsplit_once("</p:childTnLst>")
                .ok_or_else(unsupported)?;
            edits.push((self.tags[list].body(), body.as_bytes().to_vec()));
        } else {
            let mut changed = false;
            for j in self.children(list) {
                let behavior = self.child(j, b"p:cBhvr")?;
                let ctn = self.child(behavior, b"p:cTn")?;
                if self.tags[j].name == b"p:set" {
                    if b.effect.preset_class() == "exit" {
                        self.set(
                            edits,
                            self.condition(ctn)?,
                            "delay",
                            dur.saturating_sub(1).to_string(),
                        );
                    }
                    if b.effect.preset_id() != 1 {
                        continue;
                    }
                    self.set(edits, ctn, "dur", "1".into());
                } else {
                    if !matches!(
                        self.tags[j].name,
                        b"p:anim"
                            | b"p:animScale"
                            | b"p:animRot"
                            | b"p:animEffect"
                            | b"p:animMotion"
                    ) || self
                        .attr(ctn, b"dur")
                        .and_then(|n| super::index::number(n).ok())
                        != a.duration.as_milliseconds()
                    {
                        return Err(unsupported());
                    }
                    self.set(edits, ctn, "dur", dur.to_string());
                }
                changed = true;
            }
            if !changed {
                return Err(unsupported());
            }
        }
        Ok(())
    }
}
