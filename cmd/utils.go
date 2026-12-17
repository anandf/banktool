package cmd

import (
	"fmt"
	"os"
	"strings"
)

// FileExists checks if a given file path exists and is a valid file.
func FileExists(filename string) bool {
	info, err := os.Stat(filename)
	if os.IsNotExist(err) {
		return false
	}
	return !info.IsDir()
}

// BuildRowKey creates a composite key (DATE|DESCRIPTION|AMOUNT) to prevent duplicates.
func BuildRowKey(row []string, descIdx, dateIdx int) string {
	dateVal, descVal, amountVal := "", "", ""
	if dateIdx >= 0 && dateIdx < len(row) {
		dateVal = strings.TrimSpace(row[dateIdx])
	}
	if descIdx >= 0 && descIdx < len(row) {
		descVal = strings.TrimSpace(row[descIdx])
	}
	return fmt.Sprintf("%s|%s|%s", dateVal, descVal, amountVal)
}
