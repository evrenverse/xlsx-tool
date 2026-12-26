package commands

import (
	"bytes"
	"encoding/json"
	"os"
	"regexp"
	"strings"
	"testing"

	"github.com/evrenverse/xlsx-tool/internal/format"
	"github.com/evrenverse/xlsx-tool/internal/testutil"
)

func batchJSON(t *testing.T, path, changes string) (writeResultJSON, error) {
	t.Helper()
	var out bytes.Buffer
	err := runBatchFromReaderOpts(path, strings.NewReader(changes), batchOptions{jsonOut: true}, &out)
	var result writeResultJSON
	if err == nil {
		if jsonErr := json.Unmarshal(out.Bytes(), &result); jsonErr != nil {
			t.Fatal(jsonErr)
		}
	}
	return result, err
}

func TestReadListsTheCheckboxes(t *testing.T) {
	path := testutil.CreateCheckboxFixture(t, true)

	var out bytes.Buffer
	if err := runRead(path, "Form", readOptions{jsonOut: true}, &out); err != nil {
		t.Fatal(err)
	}
	var sheet struct{ Checkboxes []format.Checkbox }
	if err := json.Unmarshal(out.Bytes(), &sheet); err != nil {
		t.Fatal(err)
	}
	want := []format.Checkbox{
		{Name: "Check Box 1", Range: "B3:C4", Label: "I confirm that § 1 & 2 apply.", Locked: true},
		{Name: "Check Box 2", Range: "B5:C6", Label: "I am registered.", Checked: true, LinkedCell: "D5"},
		{Name: "Check Box 3", Range: "B7:C8", Label: "I am insured.", LinkedCell: "D7", Locked: true},
	}
	if len(sheet.Checkboxes) != len(want) {
		t.Fatalf("got %+v", sheet.Checkboxes)
	}
	for i, box := range sheet.Checkboxes {
		if box != want[i] {
			t.Errorf("box %d: got %+v, want %+v", i, box, want[i])
		}
	}

	out.Reset()
	if err := runRead(path, "Form", readOptions{cellRange: "A5:B5"}, &out); err != nil {
		t.Fatal(err)
	}
	if got := out.String(); !strings.Contains(got, "[x] \"Check Box 2\" at B5:C6: I am registered.\n") ||
		strings.Contains(got, "Check Box 1") {
		t.Errorf("a range shows the boxes that touch it, got:\n%s", got)
	}

	out.Reset()
	if err := runRead(path, "Form", readOptions{cellRange: "A3:B3"}, &out); err != nil {
		t.Fatal(err)
	}
	if got := out.String(); !strings.Contains(got, "[ ] \"Check Box 1\" at B3:C4 (locked): I confirm") {
		t.Errorf("a box nobody can click in Excel is not marked:\n%s", got)
	}

	out.Reset()
	if err := runInfo(path, true, &out); err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(out.String(), `"checkboxes": 3`) {
		t.Errorf("info does not count the boxes:\n%s", out.String())
	}
}

func TestCheckboxesAreLockedOnlyWithTheSheetsObjects(t *testing.T) {
	for name, protection := range map[string]string{
		"no protection":   "",
		"objects allowed": `<sheetProtection sheet="1"/>`,
	} {
		path := testutil.CreateCheckboxFixture(t, true)
		testutil.PatchPackage(t, path, map[string]func(string) string{
			"xl/worksheets/sheet1.xml": func(s string) string {
				return regexp.MustCompile(`<sheetProtection[^>]*>(</sheetProtection>)?`).ReplaceAllString(s, protection)
			},
		})
		boxes, err := workbookCheckboxes(path)
		if err != nil {
			t.Fatal(err)
		}
		for _, box := range boxes["Form"] {
			if box.Locked {
				t.Errorf("%s: %q is locked", name, box.Name)
			}
		}
	}
}

func TestBatchTicksACheckbox(t *testing.T) {
	path := testutil.CreateCheckboxFixture(t, true)

	result, err := batchJSON(t, path, `[
		{"sheet": "Form", "checkbox": "Check Box 1", "value": true},
		{"sheet": "Form", "checkbox": "Check Box 2", "value": false},
		{"sheet": "Form", "checkbox": "Check Box 3", "value": true},
		{"sheet": "Form", "cell": "B9", "value": "Example Ltd"}
	]`)
	if err != nil {
		t.Fatal(err)
	}
	if len(result.Written) != 3 || result.Written[0].Checkbox != "Check Box 1" || result.Written[0].Value != true {
		t.Errorf("written: %+v", result.Written)
	}
	// Excel refuses a click on a box whose linked cell is locked.
	if len(result.SkippedLocked) != 1 || result.SkippedLocked[0].Checkbox != "Check Box 3" {
		t.Errorf("skipped: %+v", result.SkippedLocked)
	}

	var states []bool
	boxes, err := workbookCheckboxes(path)
	if err != nil {
		t.Fatal(err)
	}
	for _, box := range boxes["Form"] {
		states = append(states, box.Checked)
	}
	if len(states) != 3 || !states[0] || states[1] || states[2] {
		t.Errorf("states: %v", states)
	}
	if got := testutil.ReadCellValue(t, path, "Form", "D5"); got != "FALSE" {
		t.Errorf("linked cell of an unticked box: %q", got)
	}

	// Excel keeps the state twice and both have to agree.
	drawing := testutil.ReadPart(t, path, "xl/drawings/vmlDrawing1.vml")
	if n := strings.Count(drawing, "<x:Checked>1</x:Checked>"); n != 1 ||
		strings.Index(drawing, "<x:Checked>") > strings.Index(drawing, "_x0000_s1026") {
		t.Errorf("drawing: %d boxes ticked\n%s", n, drawing)
	}
	for part, ticked := range map[string]bool{"1": true, "2": false, "3": false} {
		content := testutil.ReadPart(t, path, "xl/ctrlProps/ctrlProp"+part+".xml")
		if strings.Contains(content, `checked="Checked"`) != ticked || !strings.Contains(content, `lockText="1"`) {
			t.Errorf("control %s: %s", part, content)
		}
	}
}

func TestBatchTicksACheckboxOfAnOlderExcel(t *testing.T) {
	path := testutil.CreateCheckboxFixture(t, false)

	if _, err := batchJSON(t, path, `[{"sheet": "Form", "checkbox": "1025", "value": true}]`); err != nil {
		t.Fatal(err)
	}
	boxes, err := workbookCheckboxes(path)
	if err != nil {
		t.Fatal(err)
	}
	if got := boxes["Form"]; len(got) != 3 || got[0].Name != "1025" || !got[0].Checked || !got[1].Checked {
		t.Errorf("boxes: %+v", got)
	}
}

func TestBatchRefusesAWrongCheckboxChange(t *testing.T) {
	path := testutil.CreateCheckboxFixture(t, true)
	before, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	for name, change := range map[string]struct{ json, message string }{
		"unknown box":  {`{"sheet": "Form", "checkbox": "Check Box 9", "value": true}`, `"Check Box 1", "Check Box 2"`},
		"no boolean":   {`{"sheet": "Form", "checkbox": "Check Box 1", "value": "x"}`, "true or false"},
		"formula":      {`{"sheet": "Form", "checkbox": "Check Box 1", "formula": "A1"}`, "true or false"},
		"box and cell": {`{"sheet": "Form", "checkbox": "Check Box 1", "cell": "B9", "value": true}`, "not both"},
	} {
		t.Run(name, func(t *testing.T) {
			_, err := batchJSON(t, path, `[{"sheet": "Form", "cell": "B9", "value": 1}, `+change.json+`]`)
			if err == nil || !strings.Contains(err.Error(), change.message) {
				t.Errorf("error: %v", err)
			}
		})
	}
	after, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Equal(before, after) {
		t.Error("a refused batch changed the file")
	}
}

// Two boxes of one sheet may share their name, for instance after a copy.
func TestBatchAsksForTheNumberOfAnAmbiguousCheckbox(t *testing.T) {
	path := testutil.CreateCheckboxFixture(t, true)
	testutil.PatchPackage(t, path, map[string]func(string) string{
		"xl/worksheets/sheet1.xml": func(s string) string {
			return strings.Replace(s, `name="Check Box 3"`, `name="Check Box 1"`, 1)
		},
	})
	_, err := batchJSON(t, path, `[{"sheet": "Form", "checkbox": "Check Box 1", "value": true}]`)
	if err == nil || !strings.Contains(err.Error(), "1025") || !strings.Contains(err.Error(), "1027") {
		t.Fatalf("error: %v", err)
	}
	if _, err := batchJSON(t, path, `[{"sheet": "Form", "checkbox": "1025", "value": true}]`); err != nil {
		t.Fatal(err)
	}
}

// Excelize drops what it does not know. These are the losses that real
// workbooks show; each of them changes what a user can do in Excel.
func TestWriteKeepsWhatExcelizeDrops(t *testing.T) {
	const (
		tickable = `<extLst><ext uri="{C7286773-470A-42A8-94C5-96B5CB345126}" ` +
			`xmlns:xfpb="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag">` +
			`<xfpb:xfComplement i="0"/></ext></extLst>`
		list = `<mc:AlternateContent xmlns:x12ac="http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac" ` +
			`xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x12ac">` +
			`<x12ac:list>1,"2,5",3</x12ac:list></mc:Choice><mc:Fallback><formula1>"1,2,5,3"</formula1></mc:Fallback>` +
			`</mc:AlternateContent>`
		password = `workbookPassword="CC7D"`
	)
	path := testutil.CreateSheetProtectionFixture(t, `<dataValidations count="2">`+
		`<dataValidation type="whole" sqref="A1"><formula1>1</formula1></dataValidation>`+
		`<dataValidation type="list" allowBlank="1" sqref="B1">`+list+`</dataValidation></dataValidations>`)
	testutil.PatchPackage(t, path, map[string]func(string) string{
		"xl/styles.xml": func(s string) string {
			end := strings.Index(s, "</cellXfs>")
			last := strings.LastIndex(s[:end], "</xf>")
			return s[:last] + tickable + s[last:]
		},
		"xl/workbook.xml": func(s string) string {
			return strings.Replace(s, "<sheets>", `<workbookProtection `+password+` lockStructure="1"/><sheets>`, 1)
		},
	})

	if err := runWrite(path, "Sheet1", "B1", "3", &bytes.Buffer{}); err != nil {
		t.Fatal(err)
	}
	styles := testutil.ReadPart(t, path, "xl/styles.xml")
	end := strings.Index(styles, "</cellXfs>")
	if !strings.HasSuffix(styles[:end], tickable+"</xf>") || strings.Count(styles, "xfComplement") != 1 {
		t.Errorf("the tick box of the cell is lost: %s", styles[:end])
	}
	if sheet := testutil.ReadPart(t, path, "xl/worksheets/sheet1.xml"); !strings.Contains(sheet, list+"</dataValidation>") {
		t.Errorf("the list is lost: %s", sheet)
	}
	if workbook := testutil.ReadPart(t, path, "xl/workbook.xml"); !strings.Contains(workbook, password) {
		t.Errorf("the password is lost: %s", workbook)
	}
}
