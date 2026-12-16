// Command tables makes a workbook holding a table, and reads the tables back
// out of a workbook we wrote. It is the third-party side of the check: the
// fixture is excelize's own file, not ours, and so is the verdict on our
// output.
package main

import (
	"fmt"
	"os"

	"github.com/xuri/excelize/v2"
)

func main() {
	if len(os.Args) != 3 {
		fmt.Fprintln(os.Stderr, "usage: tables make|chart|read <file.xlsx>")
		os.Exit(2)
	}
	if os.Args[1] == "chart" {
		if err := makeChart(os.Args[2]); err != nil {
			fmt.Fprintln(os.Stderr, err)
			os.Exit(1)
		}
		return
	}
	if os.Args[1] == "make" {
		if err := make_(os.Args[2]); err != nil {
			fmt.Fprintln(os.Stderr, err)
			os.Exit(1)
		}
		return
	}
	if err := read(os.Args[2]); err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
}

func make_(path string) error {
	f := excelize.NewFile()
	rows := [][]interface{}{
		{"Region", "Quarter", "Sales"},
		{"North", "Q1", 120},
		{"North", "Q2", 140},
		{"South", "Q1", 90},
		{"South", "Q2", 115},
	}
	for i, row := range rows {
		cell, _ := excelize.CoordinatesToCellName(1, i+1)
		if err := f.SetSheetRow("Sheet1", cell, &row); err != nil {
			return err
		}
	}
	show := true
	if err := f.AddTable("Sheet1", &excelize.Table{
		Range:             "A1:C5",
		Name:              "Sales",
		StyleName:         "TableStyleMedium2",
		ShowFirstColumn:   true,
		ShowRowStripes:    &show,
		ShowColumnStripes: false,
	}); err != nil {
		return err
	}
	return f.SaveAs(path)
}

func read(path string) error {
	f, err := excelize.OpenFile(path)
	if err != nil {
		return err
	}
	defer f.Close()
	for _, sheet := range f.GetSheetList() {
		tables, err := f.GetTables(sheet)
		if err != nil {
			return err
		}
		for _, t := range tables {
			fmt.Printf("%s\t%s\t%s\t%s\tfirst=%v stripes=%v\n",
				sheet, t.Name, t.Range, t.StyleName, t.ShowFirstColumn, t.ShowRowStripes != nil && *t.ShowRowStripes)
		}
	}
	return nil
}
