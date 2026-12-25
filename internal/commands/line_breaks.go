package commands

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"path"
	"slices"
	"strconv"
	"strings"
)

// textItem is a string item (<si>, <is>): plain text or formatted runs.
type textItem struct {
	Text string `xml:"t"`
	Runs []struct {
		Text string `xml:"t"`
	} `xml:"r"`
}

func (item textItem) String() string {
	text := item.Text
	for _, run := range item.Runs {
		text += run.Text
	}
	return text
}

// spellOutLineBreaks writes the workbook at path to dst with every text that
// has a line break turned into a formula for the same text: "a"&CHAR(10)&"b".
//
// LibreOffice (seen in 26.8) loses the line breaks of a text cell as soon as a
// formula refers to it: LEN(A1) is short and SEARCH(CHAR(10),A1) fails. It
// keeps those a formula returns. Write only the copy it calculates this way.
//
// The header cells of tables stay as they are: LibreOffice takes a column name
// with a line break from them, and a formula that names the column needs it.
func spellOutLineBreaks(dst io.Writer, workbookPath string) error {
	workbook, err := openPackage(workbookPath)
	if err != nil {
		return fmt.Errorf("open workbook package: %w", err)
	}
	defer workbook.Close()
	shared, err := sharedTexts(&workbook.Reader)
	if err != nil {
		return err
	}
	sheets, err := worksheetParts(&workbook.Reader)
	if err != nil {
		return fmt.Errorf("list worksheets: %w", err)
	}
	return rewriteSheets(dst, &workbook.Reader, func(name string, data []byte) ([]byte, error) {
		headers, err := tableHeaders(&workbook.Reader, sheets[name])
		if err != nil {
			return nil, err
		}
		var out bytes.Buffer
		var copied int64
		err = eachCell(data, func(cell sheetCell) error {
			var text string
			switch attrValue(cell.attrs, "t") {
			case "s":
				if index, err := strconv.Atoi(cell.value); err == nil && index >= 0 && index < len(shared) {
					text = shared[index]
				}
			case "inlineStr":
				var inline struct {
					Item textItem `xml:"is"`
				}
				if err := xml.Unmarshal(data[cell.from:cell.to], &inline); err != nil {
					return fmt.Errorf("cell %s: %w", cell.ref, err)
				}
				text = inline.Item.String()
			}
			if !strings.Contains(text, "\n") ||
				slices.ContainsFunc(headers, func(r cellRange) bool { return r.contains(cell) }) {
				return nil
			}
			out.Write(data[copied:cell.from])
			out.WriteString("<" + cell.tag)
			for _, attr := range cell.attrs {
				if name := rawName(attr.Name); name != "t" {
					writeAttr(&out, name, attr.Value)
				}
			}
			tag := strings.TrimSuffix(cell.tag, "c") + "f"
			out.WriteString("><" + tag + ">")
			_ = xml.EscapeText(&out, []byte(textFormula(text))) // a bytes.Buffer never fails
			out.WriteString("</" + tag + "></" + cell.tag + ">")
			copied = cell.to
			return nil
		})
		if err != nil {
			return nil, err
		}
		out.Write(data[copied:])
		return out.Bytes(), nil
	})
}

// textFormula returns a formula for text, with literals no longer than the 255
// characters a spreadsheet application takes.
func textFormula(text string) string {
	var parts []string
	for i, line := range strings.Split(text, "\n") {
		if i > 0 {
			parts = append(parts, "CHAR(10)")
		}
		for runes := []rune(line); len(runes) > 0; {
			size := min(len(runes), 255)
			parts = append(parts, `"`+strings.ReplaceAll(string(runes[:size]), `"`, `""`)+`"`)
			runes = runes[size:]
		}
	}
	return strings.Join(parts, "&")
}

// tableHeaders returns the header rows of the tables on a worksheet.
func tableHeaders(pkg *zip.Reader, sheetPart string) ([]cellRange, error) {
	dir, base := path.Split(sheetPart)
	rels := dir + "_rels/" + base + ".rels"
	if !slices.ContainsFunc(pkg.File, func(file *zip.File) bool {
		return strings.EqualFold(file.Name, rels)
	}) {
		return nil, nil // a sheet without tables, pictures or links has no such part
	}
	tables, err := relatedParts(pkg, sheetPart, "table")
	if err != nil {
		return nil, err
	}
	var headers []cellRange
	for _, part := range tables {
		data, err := readPart(pkg, part)
		if err != nil {
			return nil, err
		}
		var table struct {
			Ref        string `xml:"ref,attr"`
			HeaderRows string `xml:"headerRowCount,attr"`
		}
		if err := xml.Unmarshal(data, &table); err != nil {
			return nil, fmt.Errorf("parse %s: %w", part, err)
		}
		if table.HeaderRows == "0" {
			continue
		}
		header, err := parseCellRange(table.Ref)
		if err != nil {
			return nil, fmt.Errorf("table range %q: %w", table.Ref, err)
		}
		header.toRow = header.fromRow
		headers = append(headers, header)
	}
	return headers, nil
}

// sharedTexts returns the shared strings of a workbook by index, nil without any.
func sharedTexts(pkg *zip.Reader) ([]string, error) {
	documents, err := relatedParts(pkg, "", "officeDocument")
	if err != nil {
		return nil, err
	}
	var texts []string
	for _, workbookPart := range documents {
		tables, err := relatedParts(pkg, workbookPart, "sharedStrings")
		if err != nil {
			return nil, err
		}
		for _, part := range tables {
			data, err := readPart(pkg, part)
			if err != nil {
				return nil, err
			}
			var table struct {
				Items []textItem `xml:"si"`
			}
			if err := xml.Unmarshal(data, &table); err != nil {
				return nil, fmt.Errorf("parse %s: %w", part, err)
			}
			for _, item := range table.Items {
				texts = append(texts, item.String())
			}
		}
	}
	return texts, nil
}
