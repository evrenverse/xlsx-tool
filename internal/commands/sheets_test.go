package commands

import (
	"bytes"
	"encoding/json"
	"slices"
	"strings"
	"testing"

	"github.com/evrenverse/xlsx-tool/internal/testutil"
)

func TestSheetsCommand(t *testing.T) {
	path := testutil.CreateSimpleFixture(t)

	var stdout bytes.Buffer
	err := runSheets(path, false, &stdout)
	if err != nil {
		t.Fatalf("unexpected error: %v", err)
	}

	output := stdout.String()
	if !strings.Contains(output, "Sheet1") {
		t.Errorf("expected 'Sheet1' in output, got:\n%s", output)
	}
	if !strings.Contains(output, "Data") {
		t.Errorf("expected 'Data' in output, got:\n%s", output)
	}
}

func TestSheetsCommand_JSON(t *testing.T) {
	if NewSheetsCmd().Flags().Lookup("json") == nil {
		t.Fatal("sheets must define --json, as the capabilities contract says")
	}

	var stdout bytes.Buffer
	if err := runSheets(testutil.CreateSimpleFixture(t), true, &stdout); err != nil {
		t.Fatalf("unexpected error: %v", err)
	}

	var result struct {
		Sheets []string `json:"sheets"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &result); err != nil {
		t.Fatalf("output should be valid JSON: %v\n%s", err, stdout.String())
	}
	if want := []string{"Sheet1", "Data"}; !slices.Equal(result.Sheets, want) {
		t.Errorf("expected sheets %v, got %v", want, result.Sheets)
	}
}

func TestSheetsCommand_FileNotFound(t *testing.T) {
	var stdout bytes.Buffer
	err := runSheets("/nonexistent/file.xlsx", false, &stdout)
	if err == nil {
		t.Fatal("expected error for nonexistent file")
	}
}
