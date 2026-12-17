package cmd

import (
	"bufio"
	"flag"
	"fmt"
	"log"
	"os"
	"path/filepath"
	"regexp"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
)

func RunClean(args []string) {
	cleanCmd := flag.NewFlagSet("clean", flag.ExitOnError)
	skipMetadataRows := cleanCmd.Int("skip", 19, "Number of metadata rows to skip before header row")
	targetSheet := cleanCmd.String("target-sheet", "Clean Data", "Output worksheet name")

	var outputPath string
	cleanCmd.StringVar(&outputPath, "output", "", "Path for output .xlsx file (shorthand -o)")
	cleanCmd.StringVar(&outputPath, "o", "", "Path for output .xlsx file (shorthand -o)")

	cleanCmd.Parse(args)

	if cleanCmd.NArg() < 1 {
		fmt.Println("Error: Missing required input file argument.")
		os.Exit(1)
	}
	inputPath := cleanCmd.Arg(0)

	if !FileExists(inputPath) {
		log.Fatalf("Error: Input file '%s' does not exist.", inputPath)
	}

	if outputPath == "" {
		outputPath = strings.TrimSuffix(inputPath, filepath.Ext(inputPath)) + "_clean.xlsx"
	}

	file, err := os.Open(inputPath)
	if err != nil {
		log.Fatalf("Failed to open file: %v", err)
	}
	defer file.Close()

	scanner := bufio.NewScanner(file)
	var allRows [][]string

	for scanner.Scan() {
		line := scanner.Text()
		fields := strings.Split(line, "\t")

		cleanFields := make([]string, len(fields))
		for i, field := range fields {
			val := strings.TrimSpace(field)
			val = strings.TrimPrefix(val, "'")
			val = strings.TrimPrefix(val, "_")
			cleanFields[i] = val
		}
		allRows = append(allRows, cleanFields)
	}

	if len(allRows) <= *skipMetadataRows {
		log.Fatalf("Error: File contains %d rows, but configured to skip %d rows.", len(allRows), *skipMetadataRows)
	}

	xlsxOut := excelize.NewFile()
	xlsxOut.SetSheetName("Sheet1", *targetSheet)

	// Styles
	inrStyle, err := xlsxOut.NewStyle(&excelize.Style{
		CustomNumFmt: strPtr("₹#,##0.00"),
	})
	if err != nil {
		log.Fatalf("Failed to create INR currency style: %v", err)
	}

	wrapTextStyle, err := xlsxOut.NewStyle(&excelize.Style{
		Alignment: &excelize.Alignment{
			WrapText: true,
			Vertical: "top",
		},
	})
	if err != nil {
		log.Fatalf("Failed to create text wrap style: %v", err)
	}

	disclaimerRegex := regexp.MustCompile(`(?i)^\s*\*\*.*computer\s*generated.*`)
	colWidths := make(map[int]int)

	// 1. Process Headers
	headerRow := allRows[*skipMetadataRows]
	amountColIndices := make(map[int]bool)

	for colIdx, val := range headerRow {
		colNum := colIdx + 1
		cellName, _ := excelize.CoordinatesToCellName(colNum, 1)

		cleanHeader := strings.TrimSpace(strings.TrimPrefix(val, "'"))
		xlsxOut.SetCellValue(*targetSheet, cellName, cleanHeader)
		colWidths[colNum] = len(cleanHeader)

		// Identify Debit, Credit, and Balance columns specifically
		lowerHeader := strings.ToLower(cleanHeader)
		if strings.Contains(lowerHeader, "debit") || strings.Contains(lowerHeader, "credit") || strings.Contains(lowerHeader, "balance") {
			amountColIndices[colIdx] = true
		}
	}

	// 2. Process Data Rows
	outCounter := 2
	for r := *skipMetadataRows + 1; r < len(allRows); r++ {
		row := allRows[r]

		firstCell := ""
		if len(row) > 0 {
			firstCell = row[0]
		}
		if disclaimerRegex.MatchString(firstCell) || strings.HasPrefix(firstCell, "**") || len(row) < 2 {
			continue // Skip computer generated statement footers & empty lines
		}

		hasData := false

		for colIdx, val := range row {
			colNum := colIdx + 1
			cellName, _ := excelize.CoordinatesToCellName(colNum, outCounter)

			cleanedVal := strings.TrimSpace(strings.TrimPrefix(val, "'"))
			cleanedVal = strings.TrimPrefix(cleanedVal, "_")

			if cleanedVal != "" {
				hasData = true
			}

			// ONLY parse numbers for Debit, Credit, and Balance columns
			if amountColIndices[colIdx] && cleanedVal != "" {
				numCheckStr := strings.ReplaceAll(cleanedVal, ",", "")
				numVal, parseErr := strconv.ParseFloat(numCheckStr, 64)

				if parseErr == nil {
					xlsxOut.SetCellValue(*targetSheet, cellName, numVal)
					xlsxOut.SetCellStyle(*targetSheet, cellName, cellName, inrStyle)

					formattedLen := len(fmt.Sprintf("₹%.2f", numVal)) + 4
					if formattedLen > colWidths[colNum] {
						colWidths[colNum] = formattedLen
					}
					continue
				}
			}

			// For all other text fields (Date, Description, Branch Code, Ref No)
			xlsxOut.SetCellValue(*targetSheet, cellName, cleanedVal)
			xlsxOut.SetCellStyle(*targetSheet, cellName, cellName, wrapTextStyle)

			if len(cleanedVal) > colWidths[colNum] {
				colWidths[colNum] = len(cleanedVal)
			}
		}

		if hasData {
			outCounter++
		}
	}

	// 3. Precise Column Widths
	for colNum, maxLen := range colWidths {
		colName, _ := excelize.ColumnNumberToName(colNum)
		width := float64(maxLen) + 3.0

		if width > 50.0 {
			width = 50.0
		}
		if width < 8.0 {
			width = 8.0
		}

		xlsxOut.SetColWidth(*targetSheet, colName, colName, width)
	}

	if err := xlsxOut.SaveAs(outputPath); err != nil {
		log.Fatalf("Failed to save output file: %v", err)
	}

	fmt.Printf("Success! Processed file and saved to '%s'.\n", outputPath)
}

func strPtr(s string) *string {
	return &s
}