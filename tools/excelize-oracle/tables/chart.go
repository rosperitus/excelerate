package main

import "github.com/xuri/excelize/v2"

// makeChart writes a workbook whose sheet carries a chart reading a column of
// it, so that an edit to the grid has something to move and something to
// repoint.
func makeChart(path string) error {
	f := excelize.NewFile()
	for i, row := range [][]interface{}{
		{"Quarter", "Sales"},
		{"Q1", 120},
		{"Q2", 140},
		{"Q3", 90},
		{"Q4", 115},
	} {
		cell, _ := excelize.CoordinatesToCellName(1, i+1)
		if err := f.SetSheetRow("Sheet1", cell, &row); err != nil {
			return err
		}
	}
	if err := f.AddChart("Sheet1", "D2", &excelize.Chart{
		Type: excelize.Col,
		Series: []excelize.ChartSeries{{
			Name:       "Sheet1!$B$1",
			Categories: "Sheet1!$A$2:$A$5",
			Values:     "Sheet1!$B$2:$B$5",
		}},
	}); err != nil {
		return err
	}
	return f.SaveAs(path)
}
