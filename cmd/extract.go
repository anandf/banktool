package cmd

import (
	"flag"
	"fmt"
	"log"
	"os"
	"regexp"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
)

func RunExtract(args []string) {
	extractCmd := flag.NewFlagSet("extract", flag.ExitOnError)
	sheetIdx := extractCmd.Int("index", 0, "0-based index of source worksheet (default 0)")
	targetSheet := extractCmd.String("target-sheet", "MaintenancePayments", "Name of target output worksheet")
	dateColIdx := extractCmd.Int("date-col-idx", 0, "0-based index for Date column (0 = 1st column)")
	descColIdx := extractCmd.Int("desc-col-idx", 2, "0-based index for Description column (2 = 3rd column)")
	patternInput := extractCmd.String("pattern", `.*(Nobroker|VIVISH).*`, "Regex pattern to match description")

	extractCmd.Usage = func() {
		fmt.Printf("Usage: %s extract [options] <path-to-excel-file>\n\nOptions:\n", os.Args[0])
		extractCmd.PrintDefaults()
	}

	extractCmd.Parse(args)

	if extractCmd.NArg() < 1 {
		fmt.Println("Error: Missing required Excel file path argument.")
		extractCmd.Usage()
		os.Exit(1)
	}
	filePath := extractCmd.Arg(0)

	if !FileExists(filePath) {
		log.Fatalf("Error: File '%s' does not exist.", filePath)
	}

	re, err := regexp.Compile(*patternInput)
	if err != nil {
		log.Fatalf("Invalid regex pattern '%s': %v", *patternInput, err)
	}

	f, err := excelize.OpenFile(filePath)
	if err != nil {
		log.Fatalf("Failed to open file '%s': %v", filePath, err)
	}
	defer func() {
		if err := f.Close(); err != nil {
			log.Println("Error closing workbook:", err)
		}
	}()

	sheets := f.GetSheetList()
	if *sheetIdx < 0 || *sheetIdx >= len(sheets) {
		log.Fatalf("Invalid sheet index %d. File has %d sheets: %v", *sheetIdx, len(sheets), sheets)
	}
	sourceSheet := sheets[*sheetIdx]

	rows, err := f.GetRows(sourceSheet)
	if err != nil {
		log.Fatalf("Failed to read sheet '%s': %v", sourceSheet, err)
	}
	if len(rows) < 2 {
		log.Fatal("Sheet contains no data rows.")
	}

	existingKeys := make(map[string]bool)
	targetRowCounter := 1

	targetIdx, err := f.GetSheetIndex(*targetSheet)
	if err == nil && targetIdx != -1 {
		existingRows, err := f.GetRows(*targetSheet)
		if err == nil && len(existingRows) > 0 {
			targetRowCounter = len(existingRows) + 1
			for i := 1; i < len(existingRows); i++ {
				key := BuildRowKey(existingRows[i], *descColIdx, *dateColIdx)
				if key != "||" {
					existingKeys[key] = true
				}
			}
		}
	} else {
		f.NewSheet(*targetSheet)
		headerRow := rows[0]
		for colIdx, val := range headerRow {
			cell, _ := excelize.CoordinatesToCellName(colIdx+1, 1)
			f.SetCellValue(*targetSheet, cell, val)
		}
		targetRowCounter = 2
	}

	matchedCount := 0
	skippedCount := 0

	fmt.Printf("row count...%d\n", len(rows))
	for i := 1; i < len(rows); i++ {
		row := rows[i]

		if len(row) <= *descColIdx {
			continue
		}

		desc := row[*descColIdx]

		if re.MatchString(desc) {
			rowKey := BuildRowKey(row, *descColIdx, *dateColIdx)

			if existingKeys[rowKey] {
				skippedCount++
				continue
			}

			for colIdx, val := range row {
				cell, _ := excelize.CoordinatesToCellName(colIdx+1, targetRowCounter)
				fmt.Printf("initial cell %s value %s\n", cell, val)
				val = strings.ReplaceAll(val, "₹", "")
				val = strings.ReplaceAll(val, "'", "")
				val = strings.ReplaceAll(val, ",", "")
				val = strings.TrimSpace(val)
				floatVal, err := strconv.ParseFloat(val, 64)
				if err != nil {
					fmt.Printf("error converting amount to float %s\n", err.Error())
					fmt.Printf("setting cell %s value %s\n", cell, val)
					f.SetCellStr(*targetSheet, cell, val)
				} else {
					f.SetCellValue(*targetSheet, cell, floatVal)
				}
			}

			existingKeys[rowKey] = true
			targetRowCounter++
			matchedCount++
		}
	}

	if matchedCount > 0 {
		if err := f.Save(); err != nil {
			log.Fatalf("Failed to save changes: %v", err)
		}
		fmt.Printf("Success! Appended %d matching row(s) (skipped %d duplicates) to '%s'.\n", matchedCount, skippedCount, *targetSheet)
	} else {
		fmt.Printf("No new matching rows found (skipped %d duplicates).\n", skippedCount)
	}
}
