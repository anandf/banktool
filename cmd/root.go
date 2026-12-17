package cmd

import (
	"fmt"
	"os"
)

func Execute() {
	if len(os.Args) < 2 {
		PrintMainHelp()
		os.Exit(1)
	}

	subcommand := os.Args[1]

	switch subcommand {
	case "clean":
		RunClean(os.Args[2:])
	case "extract":
		RunExtract(os.Args[2:])
	case "-h", "--help", "help":
		PrintMainHelp()
	default:
		fmt.Printf("Error: Unknown command '%s'\n\n", subcommand)
		PrintMainHelp()
		os.Exit(1)
	}
}

func PrintMainHelp() {
	fmt.Println("Usage: banktool <command> [options] <file-path>")
	fmt.Println("\nAvailable Commands:")
	fmt.Println("  clean    Strips metadata rows from a .xls file and outputs a clean .xlsx workbook")
	fmt.Println("  extract  Extracts credit rows matching a regex pattern to a target sheet")
	fmt.Println("\nRun 'banktool <command> -h' for command-specific flags.")
}
