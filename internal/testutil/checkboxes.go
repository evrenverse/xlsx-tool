package testutil

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// PatchPackage rewrites the parts of an XLSX file in place. A part named in
// edits is passed through its function; one the package does not have is added.
func PatchPackage(t *testing.T, path string, edits map[string]func(string) string) {
	t.Helper()
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	pkg, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	var out bytes.Buffer
	w := zip.NewWriter(&out)
	put := func(name, content string) {
		part, err := w.Create(name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := io.WriteString(part, content); err != nil {
			t.Fatal(err)
		}
	}
	seen := map[string]bool{}
	for _, file := range pkg.File {
		content := ReadPart(t, path, file.Name)
		if edit, ok := edits[file.Name]; ok {
			content = edit(content)
		}
		seen[file.Name] = true
		put(file.Name, content)
	}
	for name, edit := range edits {
		if !seen[name] {
			put(name, edit(""))
		}
	}
	if err := w.Close(); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, out.Bytes(), 0o644); err != nil {
		t.Fatal(err)
	}
}

// ReadPart returns one part of an XLSX package.
func ReadPart(t *testing.T, path, name string) string {
	t.Helper()
	pkg, err := zip.OpenReader(path)
	if err != nil {
		t.Fatal(err)
	}
	defer pkg.Close()
	file, err := pkg.Open(name)
	if err != nil {
		t.Fatalf("open part %s: %v", name, err)
	}
	defer file.Close()
	content, err := io.ReadAll(file)
	if err != nil {
		t.Fatal(err)
	}
	return string(content)
}

// checkboxShape is one check box as Excel draws it into the sheet's VML part.
// The text is HTML that is not well-formed XML: Excel does not close its <br>.
func checkboxShape(id, col, row int, text, clientData string) string {
	return fmt.Sprintf(` <v:shape id="_x0000_s%d" type="#_x0000_t201" style='position:absolute;
  margin-left:23pt' filled="f" o:insetmode="auto">
  <v:textbox o:singleclick="f">
   <div style='text-align:left'><font face="Calibri" size="240">%s</font></div>
  </v:textbox>
  <x:ClientData ObjectType="Checkbox">
   <x:SizeWithCells/>
   <x:Anchor>
    %d, 4, %d, 8, %d, 20, %d, 3</x:Anchor>
   <x:TextVAlign>Center</x:TextVAlign>%s
   <x:NoThreeD/>
  </x:ClientData>
 </v:shape>`, id, text, col, row, col+1, row+1, clientData)
}

// CreateCheckboxFixture creates a protected sheet with form-control check boxes
// the way Excel stores them: every box stands in the sheet's VML drawing, and
// since Excel 2010 also in a ctrlProps part that the sheet names it in.
//
//	Form: "Check Box 1" at B3:C4, empty, not linked
//	      "Check Box 2" at B5:C6, ticked, linked to D5 (unlocked, TRUE),
//	                    itself unlocked as well
//	      "Check Box 3" at B7:C8, empty, linked to D7 (locked)
//
// Without ctrlProps the boxes are those of an older Excel, which have no name
// but the number of their shape: 1025, 1026 and 1027.
func CreateCheckboxFixture(t *testing.T, withControlParts bool) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	if err := f.SetSheetName("Sheet1", "Form"); err != nil {
		t.Fatal(err)
	}
	unlocked, err := f.NewStyle(&excelize.Style{Protection: &excelize.Protection{Locked: false}})
	if err != nil {
		t.Fatal(err)
	}
	for cell, value := range map[string]any{"A1": "Declarations", "D5": true, "D7": false, "B9": nil} {
		if err := f.SetCellValue("Form", cell, value); err != nil {
			t.Fatal(err)
		}
	}
	for _, cell := range []string{"D5", "B9"} {
		if err := f.SetCellStyle("Form", cell, cell, unlocked); err != nil {
			t.Fatal(err)
		}
	}
	// Excelize adds the drawing with its relationship and content type.
	if err := f.AddFormControl("Form", excelize.FormControl{
		Cell: "B3", Type: excelize.FormControlCheckBox,
	}); err != nil {
		t.Fatal(err)
	}
	if err := f.ProtectSheet("Form", &excelize.SheetProtectionOptions{Password: "x"}); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "checkboxes.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}

	edits := map[string]func(string) string{
		"xl/drawings/vmlDrawing1.vml": func(string) string {
			return `<xml xmlns:v="urn:schemas-microsoft-com:vml"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel">` +
				checkboxShape(1025, 1, 2, "I confirm that<br>\n      </font><font>§</font><font> 1 &amp; 2 apply.", "") +
				checkboxShape(1026, 1, 4, "I am\n   registered.",
					"\n   <x:Locked>False</x:Locked>\n   <x:Checked>1</x:Checked>\n   <x:FmlaLink>$D$5</x:FmlaLink>") +
				checkboxShape(1027, 1, 6, "I am insured.", "\n   <x:FmlaLink>D7</x:FmlaLink>") +
				`</xml>`
		},
	}
	if withControlParts {
		var controls, rels, types strings.Builder
		for i, attrs := range []string{``, ` checked="Checked" fmlaLink="$D$5"`, ` fmlaLink="D7"`} {
			n := i + 1
			fmt.Fprintf(&controls, `<mc:AlternateContent><mc:Choice Requires="x14">`+
				`<control shapeId="%d" r:id="rIdBox%d" name="Check Box %d"><controlPr defaultSize="0"/></control>`+
				`</mc:Choice></mc:AlternateContent>`, 1024+n, n, n)
			fmt.Fprintf(&rels, `<Relationship Id="rIdBox%d" Type="http://schemas.openxmlformats.org/`+
				`officeDocument/2006/relationships/ctrlProp" Target="../ctrlProps/ctrlProp%d.xml"/>`, n, n)
			fmt.Fprintf(&types, `<Override PartName="/xl/ctrlProps/ctrlProp%d.xml" `+
				`ContentType="application/vnd.ms-excel.controlproperties+xml"/>`, n)
			edits[fmt.Sprintf("xl/ctrlProps/ctrlProp%d.xml", n)] = func(string) string {
				return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\r\n" +
					`<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" ` +
					`objectType="CheckBox"` + attrs + ` lockText="1" noThreeD="1"/>`
			}
		}
		edits["xl/worksheets/sheet1.xml"] = func(s string) string {
			return strings.Replace(s, "</worksheet>",
				`<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">`+
					`<mc:Choice Requires="x14"><controls>`+controls.String()+
					`</controls></mc:Choice></mc:AlternateContent></worksheet>`, 1)
		}
		edits["xl/worksheets/_rels/sheet1.xml.rels"] = func(s string) string {
			return strings.Replace(s, "</Relationships>", rels.String()+"</Relationships>", 1)
		}
		edits["[Content_Types].xml"] = func(s string) string {
			return strings.Replace(s, "</Types>", types.String()+"</Types>", 1)
		}
	}
	PatchPackage(t, path, edits)
	return path
}
