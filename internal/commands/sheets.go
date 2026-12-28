package commands

import (
	"fmt"
	"io"
	"os"

	"github.com/evrenverse/xlsx-tool/internal/format"
	"github.com/spf13/cobra"
)

func NewSheetsCmd() *cobra.Command {
	var jsonOut bool

	cmd := &cobra.Command{
		Use:   "sheets <file>",
		Short: "List sheet names in an Excel file",
		Long: `Print each sheet name in the workbook, one per line.

Useful for scripting — pipe the output to other commands or use it
to discover which sheet names to pass to 'read' or 'write'.`,
		Example: `  # List all sheets
  xlsx-tool sheets report.xlsx

  # Read every sheet: one call, no loop
  xlsx-tool read report.xlsx --all-sheets --json`,
		Args: cobra.ExactArgs(1),
		RunE: func(cmd *cobra.Command, args []string) error {
			return runSheets(args[0], jsonOut, os.Stdout)
		},
	}

	cmd.Flags().BoolVar(&jsonOut, "json", false, "Output as JSON instead of plain text")

	return cmd
}

func runSheets(filePath string, jsonOut bool, w io.Writer) error {
	f, err := openWorkbook(filePath, false)
	if err != nil {
		return fmt.Errorf("open file: %w", err)
	}
	defer f.Close()

	if jsonOut {
		return format.WriteIndentedJSON(w, map[string][]string{"sheets": f.GetSheetList()})
	}

	for _, name := range f.GetSheetList() {
		fmt.Fprintln(w, name)
	}
	return nil
}
