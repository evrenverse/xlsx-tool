package commands

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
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
func spellOutLineBreaks(dst io.Writer, path string) error {
	workbook, err := openPackage(path)
	if err != nil {
		return fmt.Errorf("open workbook package: %w", err)
	}
	defer workbook.Close()
	shared, err := sharedTexts(&workbook.Reader)
	if err != nil {
		return err
	}
	return rewriteSheets(dst, &workbook.Reader, func(_ string, data []byte) ([]byte, error) {
		var out bytes.Buffer
		var copied int64
		err := eachCell(data, func(cell sheetCell) error {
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
			if !strings.Contains(text, "\n") {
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
