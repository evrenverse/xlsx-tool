package commands

import (
	"archive/zip"
	"bytes"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

const (
	packageRels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
		`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`
	workbookRels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
		`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/Sheet1.xml"/>` +
		`<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>`
	workbookXML = `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
		`<sheets><sheet name="A &amp; B" sheetId="1" r:id="rId1"/><sheet name="Chart" sheetId="2" r:id="rId2"/></sheets></workbook>`
)

// writePackage writes a minimal workbook package around one worksheet part.
func writePackage(t *testing.T, sheet string, extra map[string]string) string {
	t.Helper()
	path := filepath.Join(t.TempDir(), "book.xlsx")
	file, err := os.Create(path)
	if err != nil {
		t.Fatal(err)
	}
	defer file.Close()
	parts := map[string]string{
		"_rels/.rels":                packageRels,
		"xl/workbook.xml":            workbookXML,
		"xl/_rels/workbook.xml.rels": workbookRels,
		"xl/worksheets/sheet1.xml":   sheet,
		"xl/chartsheets/sheet1.xml":  "<chartsheet/>",
	}
	for name, content := range extra {
		parts[name] = content
	}
	writer := zip.NewWriter(file)
	for name, content := range parts {
		part, err := writer.Create(name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := io.WriteString(part, content); err != nil {
			t.Fatal(err)
		}
	}
	if err := writer.Close(); err != nil {
		t.Fatal(err)
	}
	return path
}

func mergedParts(t *testing.T, original, recalculated string) map[string]string {
	t.Helper()
	var out bytes.Buffer
	if err := mergeFormulaCaches(&out, original, recalculated); err != nil {
		t.Fatal(err)
	}
	reader, err := zip.NewReader(bytes.NewReader(out.Bytes()), int64(out.Len()))
	if err != nil {
		t.Fatal(err)
	}
	parts := map[string]string{}
	for _, file := range reader.File {
		data, err := readPart(reader, file.Name)
		if err != nil {
			t.Fatal(err)
		}
		parts[file.Name] = string(data)
	}
	return parts
}

func TestMergeFormulaCachesReplacesResultsOnly(t *testing.T) {
	const head = `<worksheet xmlns="main"><sheetPr/><sheetData>`
	tests := map[string]struct{ original, recalculated, want string }{
		"number": {
			`<row r="1" ht="15"><c r="A1" s="3"><f>SUM(B1:B1)</f><v>1</v></c><c r="B1"><v>7</v></c></row>`,
			`<row r="1"><c r="A1" s="9" t="n"><f aca="false">SUM(B1)</f><v>7</v></c><c r="B1" t="n"><v>99</v></c></row>`,
			`<row r="1" ht="15"><c r="A1" s="3"><f>SUM(B1:B1)</f><v>7</v></c><c r="B1"><v>7</v></c></row>`,
		},
		"text, boolean and error": {
			`<row r="1"><c r="A1"><f>"a&amp;b"</f></c><c r="B1" t="str"><f>TRUE</f><v>old</v></c><c r="C1" vm="2"><f>1/0</f><v>0</v></c></row>`,
			`<row r="1"><c r="A1" t="str"><f>x</f><v>a&amp;b</v></c><c r="B1" t="b"><f>x</f><v>1</v></c><c r="C1" t="e"><f>x</f><v>#DIV/0!</v></c></row>`,
			`<row r="1"><c r="A1" t="str"><f>"a&amp;b"</f><v>a&amp;b</v></c><c r="B1" t="b"><f>TRUE</f><v>1</v></c><c r="C1" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>`,
		},
		"an empty text is a result": {
			`<row r="1"><c r="A1"><f>""</f><v>5</v></c></row>`,
			`<row r="1"><c r="A1" t="str"><f>""</f><v></v></c></row>`,
			`<row r="1"><c r="A1" t="str"><f>""</f><v></v></c></row>`,
		},
		"shared formula": {
			`<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">B1*2</f><v>0</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>0</v></c></row>`,
			`<row r="1"><c r="A1"><f>B1*2</f><v>2</v></c></row><row r="2"><c r="A2"><f>B2*2</f><v>4</v></c></row>`,
			`<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">B1*2</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>4</v></c></row>`,
		},
		"the bare cells of an array formula": {
			`<row r="1"><c r="A1"><f t="array" ref="A1:A2">B1:B2</f><v>0</v></c><c r="C1"><v>5</v></c></row><row r="2"><c r="A2"><v>0</v></c><c r="C2"><v>5</v></c></row>`,
			`<row r="1"><c r="A1"><f>x</f><v>1</v></c><c r="C1"><v>9</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="C2"><v>9</v></c></row>`,
			`<row r="1"><c r="A1"><f t="array" ref="A1:A2">B1:B2</f><v>1</v></c><c r="C1"><v>5</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="C2"><v>5</v></c></row>`,
		},
		"addresses left out": {
			`<row><c><v>1</v></c><c><f>A1+1</f><v>0</v></c></row><row><c><f>A1+2</f></c></row>`,
			`<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>x</f><v>2</v></c></row><row r="2"><c r="A2"><f>x</f><v>3</v></c></row>`,
			`<row><c><v>1</v></c><c><f>A1+1</f><v>2</v></c></row><row><c><f>A1+2</f><v>3</v></c></row>`,
		},
		"a stale result goes when there is no new one": {
			`<row r="1"><c r="A1" t="str"><f>NEW()</f><v>old</v></c></row>`,
			`<row r="1"/>`,
			`<row r="1"><c r="A1"><f>NEW()</f></c></row>`,
		},
	}
	for name, test := range tests {
		t.Run(name, func(t *testing.T) {
			const tail = `</sheetData><c r="A1"><f>not a cell</f></c></worksheet>`
			original := writePackage(t, head+test.original+tail, map[string]string{
				"xl/printerSettings/printerSettings1.bin": "kept",
			})
			recalculated := writePackage(t, head+test.recalculated+tail, nil)
			parts := mergedParts(t, original, recalculated)
			if got, want := parts["xl/worksheets/sheet1.xml"], head+test.want+tail; got != want {
				t.Errorf("sheet:\n got %s\nwant %s", got, want)
			}
			if parts["xl/printerSettings/printerSettings1.bin"] != "kept" {
				t.Error("a part without formulas was not copied")
			}
		})
	}
}

func TestMergeFormulaCachesKeepsTheNamespacePrefix(t *testing.T) {
	original := writePackage(t, `<x:worksheet xmlns:x="main"><x:sheetData><x:row r="1">`+
		`<x:c r="A1"><x:f>1+1</x:f><x:v>0</x:v></x:c></x:row></x:sheetData></x:worksheet>`, nil)
	recalculated := writePackage(t, `<worksheet><sheetData><row r="1">`+
		`<c r="A1" t="n"><f>1+1</f><v>2</v></c></row></sheetData></worksheet>`, nil)
	got := mergedParts(t, original, recalculated)["xl/worksheets/sheet1.xml"]
	if !strings.Contains(got, `<x:c r="A1"><x:f>1+1</x:f><x:v>2</x:v></x:c>`) {
		t.Errorf("got %s", got)
	}
}

func TestMergeFormulaCachesRefusesWhatItCannotRead(t *testing.T) {
	const sheet = `<worksheet><sheetData><row r="1"><c r="A1"><f>1</f></c></row></sheetData></worksheet>`
	good := writePackage(t, sheet, nil)
	tests := map[string]struct{ original, recalculated string }{
		"a sheet is gone": {good, writePackage(t, sheet, map[string]string{
			"xl/workbook.xml": strings.Replace(workbookXML, "A &amp; B", "Other", 1),
		})},
		"a shared string as result": {good, writePackage(t,
			strings.Replace(sheet, `r="A1"`, `r="A1" t="s"`, 1), nil)},
		"broken XML":    {writePackage(t, `<worksheet><sheetData><row r="1"><c r="A1"`, nil), good},
		"a bad address": {writePackage(t, strings.Replace(sheet, `r="A1"`, `r="1A"`, 1), nil), good},
		"no workbook": {writePackage(t, sheet, map[string]string{
			"_rels/.rels": `<Relationships/>`,
		}), good},
	}
	for name, test := range tests {
		t.Run(name, func(t *testing.T) {
			if err := mergeFormulaCaches(io.Discard, test.original, test.recalculated); err == nil {
				t.Fatal("expected an error")
			}
		})
	}
}

// TestRecalcKeepsTheWorkbook is the reason for the merge: LibreOffice's own
// export writes FALSE() and SUM(B1), and replaces formats and colors.
func TestRecalcKeepsTheWorkbook(t *testing.T) {
	if _, err := findLibreOffice(); err != nil {
		t.Skip("LibreOffice is not installed")
	}
	path := filepath.Join(t.TempDir(), "template.xlsx")
	workbook := excelize.NewFile()
	formulas := map[string]string{
		"C1": "VLOOKUP(2,A1:B2,2,FALSE)",
		"C2": "SUM(B1:B1)",
		"C3": `IF(B1>5,"yes & no","")`,
	}
	for cell, value := range map[string]int{"A1": 1, "B1": 10, "A2": 2, "B2": 20} {
		if err := workbook.SetCellValue("Sheet1", cell, value); err != nil {
			t.Fatal(err)
		}
	}
	for cell, formula := range formulas {
		if err := workbook.SetCellFormula("Sheet1", cell, formula); err != nil {
			t.Fatal(err)
		}
	}
	if err := workbook.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	if err := workbook.Close(); err != nil {
		t.Fatal(err)
	}
	before, err := zip.OpenReader(path)
	if err != nil {
		t.Fatal(err)
	}
	defer before.Close()
	styles, err := readPart(&before.Reader, "xl/styles.xml")
	if err != nil {
		t.Fatal(err)
	}

	if err := recalcWithLibreOffice(path); err != nil {
		t.Fatal(err)
	}

	after, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer after.Close()
	for cell, formula := range formulas {
		if got, err := after.GetCellFormula("Sheet1", cell); err != nil || got != formula {
			t.Errorf("%s: formula %q became %q (%v)", cell, formula, got, err)
		}
	}
	for cell, want := range map[string]string{"C1": "20", "C2": "10", "C3": "yes & no"} {
		if got, err := after.GetCellValue("Sheet1", cell); err != nil || got != want {
			t.Errorf("%s: value %q, want %q (%v)", cell, got, want, err)
		}
	}
	afterPackage, err := zip.OpenReader(path)
	if err != nil {
		t.Fatal(err)
	}
	defer afterPackage.Close()
	if got, err := readPart(&afterPackage.Reader, "xl/styles.xml"); err != nil || !bytes.Equal(got, styles) {
		t.Errorf("the styles were rewritten (%v)", err)
	}
}

// TestRecalcKeepsLineBreaksOfTexts: LibreOffice drops them when a formula
// refers to the cell, so a template that splits an address at CHAR(10) got
// #VALUE! for a total Excel can calculate.
func TestRecalcKeepsLineBreaksOfTexts(t *testing.T) {
	if _, err := findLibreOffice(); err != nil {
		t.Skip("LibreOffice is not installed")
	}
	path := filepath.Join(t.TempDir(), "template.xlsx")
	workbook := excelize.NewFile()
	long := strings.Repeat("ä \"quoted\" & <text> ", 100) + "\nend"
	for cell, value := range map[string]string{"A1": "Hall\nMain Street 1", "A2": long} {
		if err := workbook.SetCellValue("Sheet1", cell, value); err != nil {
			t.Fatal(err)
		}
	}
	if err := workbook.SetCellRichText("Sheet1", "A3", []excelize.RichTextRun{
		{Text: "bold", Font: &excelize.Font{Bold: true}}, {Text: "\nplain"},
	}); err != nil {
		t.Fatal(err)
	}
	formulas := map[string]string{
		"B1": "LEFT(A1,SEARCH(CHAR(10),A1)-1)", "B2": `SUBSTITUTE(A2,CHAR(10),"|")`, "B3": "LEN(A3)",
	}
	for cell, formula := range formulas {
		if err := workbook.SetCellFormula("Sheet1", cell, formula); err != nil {
			t.Fatal(err)
		}
	}
	if err := workbook.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	if err := workbook.Close(); err != nil {
		t.Fatal(err)
	}

	if err := recalcWithLibreOffice(path); err != nil {
		t.Fatal(err)
	}

	after, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer after.Close()
	for cell, want := range map[string]string{
		"A1": "Hall\nMain Street 1", "A2": long, "A3": "bold\nplain",
		"B1": "Hall", "B2": strings.ReplaceAll(long, "\n", "|"), "B3": "10",
	} {
		if got, err := after.GetCellValue("Sheet1", cell); err != nil || got != want {
			t.Errorf("%s: value %.80q, want %.80q (%v)", cell, got, want, err)
		}
	}
	for _, cell := range []string{"A1", "A2", "A3"} {
		if formula, err := after.GetCellFormula("Sheet1", cell); err != nil || formula != "" {
			t.Errorf("%s: the text became the formula %q (%v)", cell, formula, err)
		}
	}
}

func TestSpellOutLineBreaksWritesTheTextAsFormula(t *testing.T) {
	path := writePackage(t, `<x:worksheet xmlns:x="m"><x:sheetData><x:row r="1">`+
		`<x:c r="A1" s="3" t="s"><x:v>1</x:v></x:c><x:c r="B1" t="s"><x:v>0</x:v></x:c>`+
		`<x:c r="C1" t="inlineStr"><x:is><x:t>a "b"&#10;c</x:t></x:is></x:c><x:c r="D1" t="s"><x:v>9</x:v></x:c>`+
		`</x:row></x:sheetData></x:worksheet>`,
		map[string]string{
			"xl/_rels/workbook.xml.rels": strings.Replace(workbookRels, "</Relationships>",
				`<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>`, 1),
			"xl/sharedStrings.xml": "<sst><si><t>plain</t></si><si><r><t>x\r\n</t></r><r><t>&amp;</t></r><rPh><t>no</t></rPh></si></sst>",
		})
	var out bytes.Buffer
	if err := spellOutLineBreaks(&out, path); err != nil {
		t.Fatal(err)
	}
	reader, err := zip.NewReader(bytes.NewReader(out.Bytes()), int64(out.Len()))
	if err != nil {
		t.Fatal(err)
	}
	sheet, err := readPart(reader, "xl/worksheets/sheet1.xml")
	if err != nil {
		t.Fatal(err)
	}
	for _, want := range []string{
		`<x:c r="A1" s="3"><x:f>&#34;x&#34;&amp;CHAR(10)&amp;&#34;&amp;&#34;</x:f></x:c>`,
		`<x:c r="B1" t="s"><x:v>0</x:v></x:c>`,
		`<x:c r="C1"><x:f>&#34;a &#34;&#34;b&#34;&#34;&#34;&amp;CHAR(10)&amp;&#34;c&#34;</x:f></x:c>`,
		`<x:c r="D1" t="s"><x:v>9</x:v></x:c>`,
	} {
		if !strings.Contains(string(sheet), want) {
			t.Errorf("missing %s in %s", want, sheet)
		}
	}
}

// withExcelTableNames copies a workbook with the line breaks of its table column
// names written the way Excel does, as _x000a_. LibreOffice does not read that
// and takes the name from the header cell.
func withExcelTableNames(t *testing.T, path string) string {
	t.Helper()
	source, err := openPackage(path)
	if err != nil {
		t.Fatal(err)
	}
	defer source.Close()
	copied := filepath.Join(t.TempDir(), "excel.xlsx")
	file, err := os.Create(copied)
	if err != nil {
		t.Fatal(err)
	}
	defer file.Close()
	writer, replaced := zip.NewWriter(file), false
	for _, item := range source.File {
		data, err := readPart(&source.Reader, item.Name)
		if err != nil {
			t.Fatal(err)
		}
		if strings.HasPrefix(item.Name, "xl/tables/") {
			before := len(data)
			data = bytes.ReplaceAll(data, []byte("&#xA;"), []byte("_x000a_"))
			replaced = replaced || len(data) != before
		}
		part, err := writer.Create(item.Name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := part.Write(data); err != nil {
			t.Fatal(err)
		}
	}
	if err := writer.Close(); err != nil {
		t.Fatal(err)
	}
	if !replaced {
		t.Fatal("no table column name with a line break; the test proves nothing")
	}
	return copied
}

// TestRecalcKeepsTableHeadersWithLineBreaks: a formula names a table column by
// its header text, so a header must stay a text in the calculated copy.
func TestRecalcKeepsTableHeadersWithLineBreaks(t *testing.T) {
	if _, err := findLibreOffice(); err != nil {
		t.Skip("LibreOffice is not installed")
	}
	path := filepath.Join(t.TempDir(), "table.xlsx")
	workbook := excelize.NewFile()
	for cell, value := range map[string]any{
		"A3": "Room", "B3": "Price\nper hour", "A4": "Hall\nground floor", "B4": 20, "A5": "Office", "B5": 5,
	} {
		if err := workbook.SetCellValue("Sheet1", cell, value); err != nil {
			t.Fatal(err)
		}
	}
	if err := workbook.AddTable("Sheet1", &excelize.Table{Range: "A3:B5", Name: "Prices"}); err != nil {
		t.Fatal(err)
	}
	for cell, formula := range map[string]string{
		"A1": "SUM(Prices[Price\nper hour])", "B1": "LEFT(A4,SEARCH(CHAR(10),A4)-1)",
	} {
		if err := workbook.SetCellFormula("Sheet1", cell, formula); err != nil {
			t.Fatal(err)
		}
	}
	if err := workbook.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	if err := workbook.Close(); err != nil {
		t.Fatal(err)
	}
	path = withExcelTableNames(t, path)

	if err := recalcWithLibreOffice(path); err != nil {
		t.Fatal(err)
	}

	after, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer after.Close()
	for cell, want := range map[string]string{"A1": "25", "B1": "Hall"} {
		if got, err := after.GetCellValue("Sheet1", cell); err != nil || got != want {
			t.Errorf("%s: value %q, want %q (%v)", cell, got, want, err)
		}
	}
}
