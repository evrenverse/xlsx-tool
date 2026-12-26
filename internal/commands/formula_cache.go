package commands

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"path"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
)

// cachedResult is what a spreadsheet application stored as the result of a
// formula: the OOXML cell type ("" or "n", "str", "b", "e") and its text.
type cachedResult struct {
	cellType string
	value    string
}

// mergeFormulaCaches writes the workbook at originalPath to dst with the
// results of its formulas taken from recalculatedPath, the same workbook after
// a LibreOffice round trip.
//
// Only the cached results are taken over. LibreOffice rewrites everything else
// on export: formula text (FALSE becomes FALSE(), SUM(B1:B1) becomes SUM(B1)),
// number formats, colors, fonts, page setup and printer settings. A template
// that forbids changed formulas must come back the way its author made it, so
// every other byte of the original package is copied as it is.
func mergeFormulaCaches(dst io.Writer, originalPath, recalculatedPath string) error {
	original, err := openPackage(originalPath)
	if err != nil {
		return fmt.Errorf("open workbook package: %w", err)
	}
	defer original.Close()
	recalculated, err := openPackage(recalculatedPath)
	if err != nil {
		return fmt.Errorf("open recalculated package: %w", err)
	}
	defer recalculated.Close()

	resultSheets, err := worksheetParts(&recalculated.Reader)
	if err != nil {
		return fmt.Errorf("list recalculated worksheets: %w", err)
	}
	return rewriteSheets(dst, &original.Reader, func(name string, data []byte) ([]byte, error) {
		return mergeSheet(data, func() (map[string]cachedResult, error) {
			part, ok := resultSheets[name]
			if !ok {
				return nil, fmt.Errorf("sheet %q is missing after recalculation", name)
			}
			return readCachedResults(&recalculated.Reader, part)
		})
	})
}

// partEdits are the parts of a package to rewrite, by lower-cased part name.
type partEdits map[string][]func(data []byte) ([]byte, error)

func (e partEdits) add(part string, edit func(data []byte) ([]byte, error)) {
	key := strings.ToLower(part)
	e[key] = append(e[key], edit)
}

// rewriteSheets writes pkg to dst with every worksheet part passed through
// rewrite, which gets the sheet's name; all other parts are copied as they are.
func rewriteSheets(
	dst io.Writer, pkg *zip.Reader, rewrite func(name string, data []byte) ([]byte, error),
) error {
	sheets, err := worksheetParts(pkg)
	if err != nil {
		return fmt.Errorf("list worksheets: %w", err)
	}
	edits := partEdits{}
	for name, part := range sheets {
		edits.add(part, func(data []byte) ([]byte, error) {
			rewritten, err := rewrite(name, data)
			if err != nil {
				return nil, fmt.Errorf("sheet %q: %w", name, err)
			}
			return rewritten, nil
		})
	}
	return rewriteParts(dst, pkg, edits)
}

// rewriteParts writes pkg to dst with the edits applied to their parts; all
// other parts are copied as they are.
func rewriteParts(dst io.Writer, pkg *zip.Reader, edits partEdits) error {
	out := zip.NewWriter(dst)
	for _, file := range pkg.File {
		partEdits := edits[strings.ToLower(file.Name)]
		if len(partEdits) == 0 {
			if err := out.Copy(file); err != nil {
				return fmt.Errorf("copy %s: %w", file.Name, err)
			}
			continue
		}
		data, err := readPart(pkg, file.Name)
		if err != nil {
			return err
		}
		for _, edit := range partEdits {
			if data, err = edit(data); err != nil {
				return err
			}
		}
		writer, err := out.CreateHeader(&zip.FileHeader{
			Name: file.Name, Method: zip.Deflate, Modified: file.Modified,
		})
		if err != nil {
			return fmt.Errorf("write %s: %w", file.Name, err)
		}
		if _, err := writer.Write(data); err != nil {
			return fmt.Errorf("write %s: %w", file.Name, err)
		}
	}
	return out.Close()
}

// openPackage opens a ZIP package under the same expansion limit as openWorkbook.
func openPackage(path string) (*zip.ReadCloser, error) {
	reader, err := zip.OpenReader(path)
	if err != nil {
		return nil, err
	}
	var expanded uint64
	for _, file := range reader.File {
		expanded += file.UncompressedSize64
		if expanded > maxWorkbookExpandedBytes {
			reader.Close()
			return nil, fmt.Errorf("package expands to more than %d bytes", maxWorkbookExpandedBytes)
		}
	}
	return reader, nil
}

// errNoPart says that a package has no part of the asked name.
var errNoPart = errors.New("package part is missing")

// readPart returns a part by name; part names do not differ by case alone.
func readPart(pkg *zip.Reader, name string) ([]byte, error) {
	for _, file := range pkg.File {
		if !strings.EqualFold(file.Name, name) {
			continue
		}
		source, err := file.Open()
		if err != nil {
			return nil, fmt.Errorf("open %s: %w", name, err)
		}
		defer source.Close()
		// The declared size is checked by openPackage; archive/zip fails on more.
		data, err := io.ReadAll(source)
		if err != nil {
			return nil, fmt.Errorf("read %s: %w", name, err)
		}
		return data, nil
	}
	return nil, fmt.Errorf("%w: %s", errNoPart, name)
}

type relationships struct {
	Items []struct {
		ID     string `xml:"Id,attr"`
		Type   string `xml:"Type,attr"`
		Target string `xml:"Target,attr"`
	} `xml:"Relationship"`
}

// relatedParts returns the parts that the relationships of source point to and
// whose type ends in kind, by relationship id. An empty source is the package.
func relatedParts(pkg *zip.Reader, source, kind string) (map[string]string, error) {
	dir, base := path.Split(source)
	data, err := readPart(pkg, dir+"_rels/"+base+".rels")
	if err != nil {
		return nil, err
	}
	var rels relationships
	if err := xml.Unmarshal(data, &rels); err != nil {
		return nil, fmt.Errorf("parse relationships of %q: %w", source, err)
	}
	parts := map[string]string{}
	for _, rel := range rels.Items {
		if !strings.HasSuffix(rel.Type, "/"+kind) {
			continue
		}
		if strings.HasPrefix(rel.Target, "/") {
			parts[rel.ID] = strings.TrimPrefix(rel.Target, "/")
		} else {
			parts[rel.ID] = path.Join(dir, rel.Target)
		}
	}
	return parts, nil
}

// workbookPart names the main part of the package.
func workbookPart(pkg *zip.Reader) (string, error) {
	documents, err := relatedParts(pkg, "", "officeDocument")
	if err != nil {
		return "", err
	}
	for _, part := range documents {
		return part, nil
	}
	return "", errors.New("package names no workbook")
}

// worksheetParts maps the name of every worksheet to its part in the package.
func worksheetParts(pkg *zip.Reader) (map[string]string, error) {
	part, err := workbookPart(pkg)
	if err != nil {
		return nil, err
	}
	targets, err := relatedParts(pkg, part, "worksheet")
	if err != nil {
		return nil, err
	}
	data, err := readPart(pkg, part)
	if err != nil {
		return nil, err
	}
	var workbook struct {
		Sheets []struct {
			Attrs []xml.Attr `xml:",any,attr"`
		} `xml:"sheets>sheet"`
	}
	if err := xml.Unmarshal(data, &workbook); err != nil {
		return nil, fmt.Errorf("parse %s: %w", part, err)
	}
	parts := make(map[string]string, len(workbook.Sheets))
	for _, sheet := range workbook.Sheets {
		var name, id string
		for _, attr := range sheet.Attrs {
			switch {
			case attr.Name.Local == "name" && attr.Name.Space == "":
				name = attr.Value
			case attr.Name.Local == "id" && attr.Name.Space != "":
				id = attr.Value
			}
		}
		// A chart sheet has no cells and is not among the targets.
		if target, ok := targets[id]; ok {
			parts[name] = target
		}
	}
	return parts, nil
}

// sheetCell is one <c> element of a worksheet part and where its bytes stand.
type sheetCell struct {
	ref      string
	col, row int
	tag      string // element name as written, with a namespace prefix if any
	attrs    []xml.Attr
	value    string

	from, to               int64 // the whole element
	formulaFrom, formulaTo int64 // its <f> element; equal when there is none
	formulaAttrs           []xml.Attr
}

func attrValue(attrs []xml.Attr, name string) string {
	for _, attr := range attrs {
		if attr.Name.Space == "" && attr.Name.Local == name {
			return attr.Value
		}
	}
	return ""
}

func rawName(name xml.Name) string {
	if name.Space == "" {
		return name.Local
	}
	return name.Space + ":" + name.Local
}

// eachCell calls visit for every cell of a worksheet part, in document order.
func eachCell(data []byte, visit func(sheetCell) error) error {
	decoder := xml.NewDecoder(bytes.NewReader(data))
	var (
		cell      sheetCell
		inData    bool // inside <sheetData>
		depth     int  // open elements inside the current cell, 0 outside a cell
		inValue   bool
		row, col  int
		valueText strings.Builder
	)
	for {
		before := decoder.InputOffset()
		token, err := decoder.RawToken()
		if errors.Is(err, io.EOF) {
			return nil
		}
		if err != nil {
			return fmt.Errorf("parse worksheet: %w", err)
		}
		switch t := token.(type) {
		case xml.StartElement:
			if depth > 0 {
				depth++
				if depth == 2 && t.Name.Local == "f" {
					cell.formulaFrom = before
					cell.formulaAttrs = append([]xml.Attr(nil), t.Attr...)
				}
				inValue = depth == 2 && t.Name.Local == "v"
				continue
			}
			if !inData {
				inData = t.Name.Local == "sheetData"
				continue
			}
			switch t.Name.Local {
			case "row":
				// The number may be left out: the row then follows the last one.
				row, col = row+1, 0
				if number := attrValue(t.Attr, "r"); number != "" {
					if row, err = strconv.Atoi(number); err != nil {
						return fmt.Errorf("row number %q: %w", number, err)
					}
				}
			case "c":
				depth = 1
				valueText.Reset()
				cell = sheetCell{
					tag:   rawName(t.Name),
					attrs: append([]xml.Attr(nil), t.Attr...),
					from:  before,
				}
				// So may the address of a cell.
				if ref := attrValue(t.Attr, "r"); ref == "" {
					col++
				} else if col, _, err = excelize.CellNameToCoordinates(ref); err != nil {
					return err
				}
				cell.col, cell.row = col, row
				if cell.ref, err = excelize.CoordinatesToCellName(col, row); err != nil {
					return err
				}
			}
		case xml.CharData:
			if inValue {
				valueText.Write(t)
			}
		case xml.EndElement:
			if depth == 0 {
				if t.Name.Local == "sheetData" {
					return nil
				}
				continue
			}
			depth--
			switch {
			case depth == 1 && t.Name.Local == "f":
				cell.formulaTo = decoder.InputOffset()
			case depth == 0:
				cell.to, cell.value = decoder.InputOffset(), valueText.String()
				if err := visit(cell); err != nil {
					return err
				}
			}
			inValue = false
		}
	}
}

func readCachedResults(pkg *zip.Reader, part string) (map[string]cachedResult, error) {
	data, err := readPart(pkg, part)
	if err != nil {
		return nil, err
	}
	results := map[string]cachedResult{}
	err = eachCell(data, func(cell sheetCell) error {
		results[cell.ref] = cachedResult{cellType: attrValue(cell.attrs, "t"), value: cell.value}
		return nil
	})
	return results, err
}

type cellRange struct{ fromCol, fromRow, toCol, toRow int }

func parseCellRange(ref string) (cellRange, error) {
	from, to, _ := strings.Cut(ref, ":")
	var r cellRange
	var err error
	if r.fromCol, r.fromRow, err = excelize.CellNameToCoordinates(from); err != nil {
		return r, err
	}
	r.toCol, r.toRow, err = excelize.CellNameToCoordinates(to)
	return r, err
}

func (r cellRange) contains(cell sheetCell) bool {
	return cell.col >= r.fromCol && cell.col <= r.toCol &&
		cell.row >= r.fromRow && cell.row <= r.toRow
}

// mergeSheet returns a worksheet part with fresh results in its formula cells.
// load is called only when the sheet has a formula.
func mergeSheet(data []byte, load func() (map[string]cachedResult, error)) ([]byte, error) {
	var (
		out     bytes.Buffer
		copied  int64
		arrays  []cellRange
		results map[string]cachedResult
	)
	err := eachCell(data, func(cell sheetCell) error {
		hasFormula := cell.formulaTo > cell.formulaFrom
		// Only the first cell of an array formula or data table carries it; the
		// others in its range hold bare results.
		ref := attrValue(cell.formulaAttrs, "ref")
		if hasFormula && strings.Contains(ref, ":") && attrValue(cell.formulaAttrs, "t") != "shared" {
			array, err := parseCellRange(ref)
			if err != nil {
				return fmt.Errorf("array formula range %q: %w", ref, err)
			}
			arrays = append(arrays, array)
		}
		inArray := slices.ContainsFunc(arrays, func(r cellRange) bool { return r.contains(cell) })
		if !hasFormula && !inArray {
			return nil
		}
		if results == nil {
			var err error
			if results, err = load(); err != nil {
				return err
			}
		}
		result, known := results[cell.ref]
		if known && (result.cellType == "s" || result.cellType == "inlineStr") {
			return fmt.Errorf("cell %s: unexpected result type %q", cell.ref, result.cellType)
		}
		out.Write(data[copied:cell.from])
		writeCell(&out, data, cell, result, known)
		copied = cell.to
		return nil
	})
	if err != nil {
		return nil, err
	}
	out.Write(data[copied:])
	return out.Bytes(), nil
}

// writeCell writes cell with its own attributes and formula and the new result.
// A cell the recalculation does not know keeps its formula and loses the stale
// result.
func writeCell(out *bytes.Buffer, data []byte, cell sheetCell, result cachedResult, known bool) {
	out.WriteString("<" + cell.tag)
	for _, attr := range cell.attrs {
		// t belongs to the old result, and so does vm, the metadata of its value.
		if name := rawName(attr.Name); name != "t" && name != "vm" {
			writeAttr(out, name, attr.Value)
		}
	}
	if known && result.cellType != "" && result.cellType != "n" {
		writeAttr(out, "t", result.cellType)
	}
	out.WriteString(">")
	out.Write(data[cell.formulaFrom:cell.formulaTo])
	// An empty text is a result, an empty number is none.
	if known && (result.value != "" || result.cellType == "str") {
		tag := strings.TrimSuffix(cell.tag, "c") + "v"
		out.WriteString("<" + tag + ">")
		_ = xml.EscapeText(out, []byte(result.value)) // a bytes.Buffer never fails
		out.WriteString("</" + tag + ">")
	}
	out.WriteString("</" + cell.tag + ">")
}

func writeAttr(out *bytes.Buffer, name, value string) {
	out.WriteString(" " + name + `="`)
	_ = xml.EscapeText(out, []byte(value))
	out.WriteString(`"`)
}
