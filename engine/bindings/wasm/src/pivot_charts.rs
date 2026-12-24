use crate::{to_js_value, Workbook};
use duke_sheets_core::pivot_chart::{create_pivot_chart, PivotChartOptions};
use wasm_bindgen::prelude::*;

#[wasm_bindgen]
impl Workbook {
    #[wasm_bindgen(js_name = modifiedPivotCharts)]
    pub fn modified_pivot_charts(&self) -> Result<JsValue, JsError> {
        let workbook = self.inner.borrow();
        let mut modified = Vec::new();
        for sheet in workbook.worksheets() {
            for chart in sheet.charts().filter(|chart| chart.payload.pivot_modified) {
                if let Some(name) = &chart.meta.name {
                    modified.push(serde_json::json!({ "sheet": sheet.name(), "name": name, "sourceName": chart.payload.pivot_source.as_ref().map(|source| &source.name), "formatId": chart.payload.pivot_source.as_ref().map(|source| source.format_id) }));
                }
            }
        }
        for sheet in workbook
            .chartsheets()
            .iter()
            .filter(|sheet| sheet.chart.pivot_modified)
        {
            modified.push(serde_json::json!({ "sheet": sheet.name, "name": "", "sourceName": sheet.chart.pivot_source.as_ref().map(|source| &source.name), "formatId": sheet.chart.pivot_source.as_ref().map(|source| source.format_id) }));
        }
        to_js_value(&modified)
    }

    #[wasm_bindgen(js_name = createPivotChart)]
    pub fn create_pivot_chart(&self, id: &str, options: JsValue) -> Result<JsValue, JsError> {
        let options: PivotChartOptions = serde_wasm_bindgen::from_value(options)
            .map_err(|error| JsError::new(&error.to_string()))?;
        let binding = create_pivot_chart(&mut self.inner.borrow_mut(), id, options)
            .map_err(|error| JsError::new(&error.to_string()))?;
        to_js_value(&binding)
    }
}

#[derive(serde::Deserialize)]
#[serde(rename_all = "camelCase")]
struct PivotChartPatch {
    title: Option<String>,
    chart_type: Option<String>,
    anchor: Option<crate::drawings::WasmDrawingAnchor>,
}

#[wasm_bindgen]
impl Workbook {
    #[wasm_bindgen(js_name = updatePivotChart)]
    pub fn update_pivot_chart(
        &self,
        sheet: &str,
        name: &str,
        patch: JsValue,
    ) -> Result<(), JsError> {
        let patch: PivotChartPatch = serde_wasm_bindgen::from_value(patch)
            .map_err(|error| JsError::new(&error.to_string()))?;
        let anchor = patch
            .anchor
            .map(TryInto::try_into)
            .transpose()
            .map_err(|error: String| JsError::new(&error))?;
        duke_sheets_core::pivot_chart::update_pivot_chart(
            &mut self.inner.borrow_mut(),
            sheet,
            name,
            patch.title,
            patch.chart_type,
            anchor,
        )
        .map_err(|error| JsError::new(&error.to_string()))
    }
}
