package commands

import (
	"bytes"
	"encoding/json"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/evrenverse/xlsx-tool/internal/format"
	"github.com/evrenverse/xlsx-tool/internal/testutil"
	"github.com/xuri/excelize/v2"
)

// createNotesFixture creates a sheet with a comment thread, an input rule with
// a message and drawn shapes, one of them a formula, which Excel stores twice.
func createNotesFixture(t *testing.T) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	if err := f.SetCellValue("Sheet1", "A1", "Rooms"); err != nil {
		t.Fatal(err)
	}
	for cell, text := range map[string]string{
		"C9": "Only in\nwinter",
		"B2": "[Threaded comment]\n\nYour version of Excel allows you to read this. Learn more: " +
			"https://go.microsoft.com/fwlink/?linkid=870924\n\nComment:\n    Without the hall",
	} {
		if err := f.AddComment("Sheet1", excelize.Comment{Cell: cell, Author: "Buyer", Text: text}); err != nil {
			t.Fatal(err)
		}
	}
	rule := excelize.NewDataValidation(true)
	rule.Sqref = "D4 D6:D7"
	rule.SetInput("", "At most 600_x000a_characters")
	if err := f.AddDataValidation("Sheet1", rule); err != nil {
		t.Fatal(err)
	}
	// Excelize adds the drawing with its relationship and content type.
	if err := f.AddShape("Sheet1", &excelize.Shape{Cell: "F3", Type: "rect"}); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "notes.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	anchor := func(cells, content string) string {
		n := strings.Fields(cells)
		return `<xdr:twoCellAnchor><xdr:from><xdr:col>` + n[0] + `</xdr:col><xdr:row>` + n[1] +
			`</xdr:row></xdr:from><xdr:to><xdr:col>` + n[2] + `</xdr:col><xdr:row>` + n[3] +
			`</xdr:row></xdr:to>` + content + `<xdr:clientData/></xdr:twoCellAnchor>`
	}
	shape := func(body string) string { return `<xdr:sp><xdr:txBody>` + body + `</xdr:txBody></xdr:sp>` }
	testutil.PatchPackage(t, path, map[string]func(string) string{
		"xl/drawings/drawing1.xml": func(string) string {
			return `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"` +
				` xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"` +
				` xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"` +
				` xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"` +
				` xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">` +
				anchor("0 9 4 14", shape(`<a:p><a:r><a:t>The low</a:t></a:r><a:r><a:t>est price</a:t></a:r></a:p>`+
					`<a:p><a:r><a:t>wins.</a:t></a:r></a:p>`)) +
				anchor("2 1 2 1", `<mc:AlternateContent><mc:Choice Requires="a14">`+
					shape(`<a:p><a14:m><m:r><m:t>x=a/b</m:t></m:r></a14:m></a:p>`)+`</mc:Choice><mc:Fallback>`+
					shape(`<a:p><a:r><a:t>x=a/b</a:t></a:r></a:p>`)+`</mc:Fallback></mc:AlternateContent>`) +
				`<mc:AlternateContent><mc:Choice Requires="a14">` + anchor("5 5 6 6",
				`<xdr:sp><a14:compatExt spid="_x0000_s1025"/><xdr:txBody><a:p><a:r><a:t>Button</a:t></a:r></a:p>`+
					`</xdr:txBody></xdr:sp>`) + `</mc:Choice><mc:Fallback/></mc:AlternateContent>` +
				anchor("7 7 8 8", `<xdr:pic/>`) +
				`</xdr:wsDr>`
		},
	})
	return path
}

func TestReadListsTheNotes(t *testing.T) {
	path := createNotesFixture(t)

	var out bytes.Buffer
	if err := runRead(path, "Sheet1", readOptions{jsonOut: true}, &out); err != nil {
		t.Fatal(err)
	}
	var sheet struct{ Notes []format.Note }
	if err := json.Unmarshal(out.Bytes(), &sheet); err != nil {
		t.Fatal(err)
	}
	want := []format.Note{
		{Kind: "comment", Range: "B2", Text: "Comment: Without the hall"},
		{Kind: "text box", Range: "C2", Text: "x=a/b"},
		{Kind: "input rule", Range: "D4 D6:D7", Text: "At most 600 characters"},
		{Kind: "comment", Range: "C9", Text: "Only in winter"},
		{Kind: "text box", Range: "A10:E15", Text: "The lowest price wins."},
	}
	if !slices.Equal(sheet.Notes, want) {
		t.Errorf("got %+v\nwant %+v", sheet.Notes, want)
	}

	out.Reset()
	if err := runRead(path, "", readOptions{allSheets: true, cellRange: "D7:E9"}, &out); err != nil {
		t.Fatal(err)
	}
	if got := out.String(); !strings.HasSuffix(got, "Notes:\n  input rule at D4 D6:D7: At most 600 characters\n") {
		t.Errorf("a range shows the notes that touch it, got:\n%s", got)
	}
}
