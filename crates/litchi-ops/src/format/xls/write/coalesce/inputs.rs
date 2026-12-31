//! Only scalar replacements that leave the other inputs in place can
//! share a best-effort publication. Let the ordinary command handle the rest.
use super::{Action, NativeValue, Plan, Run};

impl Plan {
    pub(crate) fn stored_scalar(&self) -> bool {
        self.target.present && !self.target.formula
    }
}

impl Run {
    pub(crate) fn stage_input(&mut self, mut plan: Plan, index: usize) -> Option<bool> {
        if !plan.stored_scalar() || self.requires_barrier(&plan, &self.limits) {
            return None;
        }
        let cell = self
            .edit
            .source_cell(plan.target.sheet, plan.target.reference)
            .ok()??;
        // Use the native number comparison, including the sign of zero.
        // Text replacements can change the order of the shared strings.
        plan.changed = match (cell.value(), &plan.action) {
            (NativeValue::Number(a), Action::Set(NativeValue::Number(b))) => {
                a.to_bits() != b.to_bits()
            },
            (NativeValue::Boolean(a), Action::Set(NativeValue::Boolean(b))) => a != b,
            _ => return None,
        };
        self.stage(plan, index).ok()
    }
}

#[test]
fn inputs_on_another_tab_do_not_materialize_the_workbook_for_tables() {
    use crate::{BatchItem, BatchMode, File, Props};
    for name in [
        "poi/test-data/spreadsheet/15228.xls",
        "ole/xls/FormulaEvalTestData.xls",
    ] {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(name);
        let file = crate::open(path).unwrap();
        let File::Xls(book) = &file else {
            unreachable!()
        };
        let items = ["/sheet[2]/F19", "/sheet[3]/B8"].map(|path| {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire([("value", 87.5)]));
            item
        });
        let commit = file.batch(items, BatchMode::BestEffort).unwrap();
        assert_eq!(commit.diagnostics().commits(), 1);
        assert!(book.0.table_rows.get().is_none(), "{name}");
    }
}
