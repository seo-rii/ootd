//! What cells hold after a macro writes to them.

use super::*;

struct Sheet {
    runtime: ExcelRuntime,
    sheet: ObjectHandle,
}

impl Sheet {
    fn new() -> Self {
        let mut runtime = ExcelRuntime::new();
        runtime
            .open_workbook(OpenWorkbookSpec {
                bytes: synthetic_workbook_bytes(),
                format_hint: Some(FileFormat::Xlsx),
                profile: ExcelProfile::Excel365,
                read_only: false,
            })
            .expect("open workbook");
        let sheet = expect_object_handle(
            runtime
                .dispatch_get(runtime.root_application(), "ActiveSheet", &[])
                .expect("ActiveSheet"),
        );
        Self { runtime, sheet }
    }

    fn range(&mut self, address: &str) -> ObjectHandle {
        expect_object_handle(
            self.runtime
                .dispatch_invoke(self.sheet, "Range", &[OmValue::Text(address.to_string())])
                .unwrap_or_else(|error| panic!("Range({address}): {error:?}")),
        )
    }

    fn set(&mut self, address: &str, member: &str, value: impl Into<OmValue>) {
        let range = self.range(address);
        self.runtime
            .dispatch_set(range, member, value.into(), &[])
            .unwrap_or_else(|error| panic!("{address}.{member}: {error:?}"));
    }

    fn get(&mut self, address: &str, member: &str) -> Vec<OmValue> {
        let range = self.range(address);
        match self.runtime.dispatch_get(range, member, &[]) {
            Ok(OmValue::Array(array)) => array.values,
            Ok(value) => vec![value],
            Err(error) => panic!("{address}.{member}: {error:?}"),
        }
    }
}

fn texts(values: &[&str]) -> Vec<OmValue> {
    values
        .iter()
        .map(|value| OmValue::Text(value.to_string()))
        .collect()
}

#[test]
fn one_formula_for_a_range_is_relative_to_its_first_cell() {
    let mut sheet = Sheet::new();
    for member in ["Formula", "Formula2", "FormulaLocal"] {
        sheet.set("K2:L3", member, OmValue::Text("=M2*$M$1+M$1".to_string()));
        assert_eq!(
            sheet.get("K2:L3", "Formula"),
            texts(&[
                "=M2*$M$1+M$1",
                "=N2*$M$1+N$1",
                "=M3*$M$1+M$1",
                "=N3*$M$1+N$1",
            ]),
            "{member}"
        );
        sheet.set("K2:L3", member, OmValue::Text("plain".to_string()));
    }
    // Several areas follow the first cell of the first one.
    sheet.set("K5:K6,L8", "Formula", OmValue::Text("=M5".to_string()));
    assert_eq!(sheet.get("K5:K6", "Formula"), texts(&["=M5", "=M6"]));
    assert_eq!(sheet.get("L8", "Formula"), texts(&["=N8"]));
    sheet.set(
        "K10:K11",
        "FormulaR1C1",
        OmValue::Text("=RC[1]".to_string()),
    );
    assert_eq!(sheet.get("K10:K11", "Formula"), texts(&["=L10", "=L11"]));
}
