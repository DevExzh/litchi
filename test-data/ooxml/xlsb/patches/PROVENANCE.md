# Saved XLSB workbook patches

| Files | Source project | Upstream path | License |
| --- | --- | --- | --- |
| `rotate-formula-sheets.patch` rotates the first three tabs of an Excel workbook. | Litchi at `0f54092699` | `test-data/ooxml/xlsb/line-edit-formulas.xlsb` | Apache-2.0 |
| `exchange-formatted-sheets.patch` swaps the tabs and `remove-detail.patch` removes Detail. | Litchi at `0f54092699` | `test-data/workbook-display/formatted-sheets.xlsb` | Apache-2.0 |
| `remove-range-end.patch` removes the last tab of a three-sheet workbook with overlapping ranges. | Litchi at `0f54092699` | Original synthetic workbook embedded in the patch | Apache-2.0 |
| `rotate-range.patch` rotates three sheets and `remove-range-start.patch` removes a range endpoint in a four-sheet workbook. | Litchi at `55ed210155` | Original synthetic workbooks embedded in the patches | Apache-2.0 |
| `insert-before-summary.patch` inserts a tab ahead of Summary. | Litchi at `55ed210155` | `test-data/workbook-display/formatted-sheets.xlsb` | Apache-2.0 |
| `rename-with-readers.patch` renames a sheet in a workbook with dependent formulas. | Litchi | Original synthetic workbook saved by Microsoft Excel 2024, embedded in the patch | Apache-2.0 |
| `retarget-with-readers.patch` changes a defined name in a workbook with dependent formulas. | Litchi | Original synthetic workbook saved by Microsoft Excel 2024, embedded in the patch | Apache-2.0 |
