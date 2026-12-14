// Computes formulas through excelize, an engine written independently of this
// crate. Reads one formula per line, writes TSV of the result.
package main

import (
	"bufio"
	"fmt"
	"os"
	"strings"

	"github.com/xuri/excelize/v2"
)

func main() {
	f := excelize.NewFile()
	defer f.Close()
	sheet := f.GetSheetName(0)
	// The table excelize's own calc_test.go sets up, so that its expectations
	// and examples/xcheck.rs both line up with this cell for cell.
	cells := [][]interface{}{
		{1, 4, nil, "Month", "Team", "Sales"},
		{2, 5, nil, "Jan", "North 1", 36693, 4},
		{3, nil, nil, "Jan", "North 2", 22100, 2},
		{0, nil, nil, "Jan", "South 1", 53321},
		{nil, nil, nil, "Jan", "South 2", 34440},
		{nil, nil, nil, "Feb", "North 1", 29889},
		{nil, nil, nil, "Feb", "North 2", 50090},
		{nil, nil, nil, "Feb", "South 1", 32080},
		{nil, nil, nil, "Feb", "South 2", 45500},
	}
	for r, row := range cells {
		for c, value := range row {
			if value == nil {
				continue
			}
			name, err := excelize.CoordinatesToCellName(c+1, r+1)
			if err != nil {
				continue
			}
			f.SetCellValue(sheet, name, value)
		}
	}

	in := bufio.NewScanner(os.Stdin)
	in.Buffer(make([]byte, 1024*1024), 1024*1024)
	out := bufio.NewWriter(os.Stdout)
	defer out.Flush()
	for in.Scan() {
		formula := strings.TrimSpace(in.Text())
		if formula == "" {
			continue
		}
		if err := f.SetCellFormula(sheet, "Z100", "="+formula); err != nil {
			fmt.Fprintf(out, "%s\tSETERR\t%v\n", formula, err)
			continue
		}
		value, err := f.CalcCellValue(sheet, "Z100")
		if err != nil {
			fmt.Fprintf(out, "%s\tERR\t%v\n", formula, err)
			continue
		}
		fmt.Fprintf(out, "%s\tOK\t%s\n", formula, value)
	}
}
