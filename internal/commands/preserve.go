package commands

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"regexp"
	"slices"

	"github.com/xuri/excelize/v2"
)

// writeWorkbook writes the workbook to dst, with what Excelize (seen in 2.11.1)
// loses of the file at originalPath put back and the ticks set.
func writeWorkbook(dst io.Writer, f *excelize.File, originalPath string, ticks []tick) error {
	reader, err := openPackage(originalPath)
	if err != nil {
		return err
	}
	defer reader.Close()
	original := &reader.Reader
	before, err := worksheetParts(original)
	if err != nil {
		return err
	}

	var buffer bytes.Buffer
	if _, err := f.WriteTo(&buffer); err != nil {
		return err
	}
	saved, err := zip.NewReader(bytes.NewReader(buffer.Bytes()), int64(buffer.Len()))
	if err != nil {
		return err
	}
	after, err := worksheetParts(saved)
	if err != nil {
		return err
	}

	edits := partEdits{}
	// restore compares a saved part with the part it came from.
	restore := func(savedPart, originalPart string, apply func(saved, original []byte) []byte) {
		edits.add(savedPart, func(data []byte) ([]byte, error) {
			source, err := readPart(original, originalPart)
			if err != nil {
				return nil, err
			}
			return apply(data, source), nil
		})
	}
	for name, part := range after {
		if _, ok := before[name]; !ok {
			return fmt.Errorf("sheet %q is not in the original file", name)
		}
		restore(part, before[name], func(saved, original []byte) []byte {
			return restoreLists(restoreAttributes(sheetProtectionTag, saved, original), original)
		})
	}
	workbook, err := workbookPart(original)
	if err != nil {
		return err
	}
	restore(workbook, workbook, func(saved, original []byte) []byte {
		return restoreAttributes(workbookProtectionTag, saved, original)
	})
	styles, err := relatedParts(original, workbook, "styles")
	if err != nil {
		return err
	}
	for _, part := range styles {
		restore(part, part, restoreCellControls)
	}
	for _, t := range ticks {
		edits.add(t.drawingPart, t.drawing)
		if t.controlPart != "" {
			edits.add(t.controlPart, t.control)
		}
	}
	return rewriteParts(dst, saved, edits)
}

// The start tag of a protection element; the second group holds the attributes.
var (
	sheetProtectionTag    = regexp.MustCompile(`(<(?:[\w.-]+:)?sheetProtection)(\s[^>]*?)?(/?>)`)
	workbookProtectionTag = regexp.MustCompile(`(<(?:[\w.-]+:)?workbookProtection)(\s[^>]*?)?(/?>)`)
)

// restoreAttributes gives a protection element its original attributes back.
//
// A sheet names only the options that differ from the default, which is
// "locked" for formatting cells, inserting rows and the like. Excelize reads a
// missing option as false and writes it out, so a saved sheet allowed all of
// them. It does not know the older password of a workbook's structure at all.
func restoreAttributes(tag *regexp.Regexp, saved, original []byte) []byte {
	written, source := tag.FindSubmatchIndex(saved), tag.FindSubmatch(original)
	if written == nil || source == nil {
		return saved
	}
	return slices.Concat(saved[:written[3]], source[2], saved[written[6]:])
}

var (
	validation      = regexp.MustCompile(`(?s)<dataValidation\s([^>]*[^>/])>(.*?)</dataValidation>`)
	validationCells = regexp.MustCompile(`\bsqref="([^"]*)"`)
)

// restoreLists puts back drop-down lists whose entries contain a comma. Excel
// writes such a list as an alternative that Excelize drops, and the cell then
// has a list without entries.
func restoreLists(saved, original []byte) []byte {
	lists := map[string][]byte{}
	for _, m := range validation.FindAllSubmatch(original, -1) {
		if bytes.Contains(m[2], []byte("AlternateContent")) {
			lists[submatch(validationCells, m[1])] = m[2]
		}
	}
	if len(lists) == 0 {
		return saved
	}
	return validation.ReplaceAllFunc(saved, func(element []byte) []byte {
		m := validation.FindSubmatch(element)
		list, ok := lists[submatch(validationCells, m[1])]
		if !ok {
			return element
		}
		return slices.Concat([]byte("<dataValidation "), m[1], []byte(">"), list, []byte("</dataValidation>"))
	})
}

var (
	cellFormats     = regexp.MustCompile(`(?s)<cellXfs[^>]*>.*?</cellXfs>`)
	cellFormat      = regexp.MustCompile(`(?s)<xf(?:\s[^>]*)?/>|<xf(?:\s[^>]*[^/])?>.*?</xf>`)
	formatExtension = regexp.MustCompile(`(?s)<extLst>.*?</extLst>`)
)

// restoreCellControls puts the extensions of the cell formats back. The check
// box inside a cell is one: without it the cell shows TRUE or FALSE as text.
// Excelize keeps the order of the formats and adds new ones at the end.
func restoreCellControls(saved, original []byte) []byte {
	formats := cellFormat.FindAll(cellFormats.Find(original), -1)
	if !slices.ContainsFunc(formats, func(xf []byte) bool { return formatExtension.Match(xf) }) {
		return saved
	}
	return cellFormats.ReplaceAllFunc(saved, func(section []byte) []byte {
		i := -1
		return cellFormat.ReplaceAllFunc(section, func(xf []byte) []byte {
			i++
			if i >= len(formats) || formatExtension.Match(xf) {
				return xf
			}
			extension := formatExtension.Find(formats[i])
			if extension == nil {
				return xf
			}
			if start, empty := bytes.CutSuffix(xf, []byte("/>")); empty {
				return slices.Concat(start, []byte(">"), extension, []byte("</xf>"))
			}
			return slices.Concat(bytes.TrimSuffix(xf, []byte("</xf>")), extension, []byte("</xf>"))
		})
	})
}
