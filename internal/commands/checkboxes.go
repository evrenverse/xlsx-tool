package commands

import (
	"archive/zip"
	"bytes"
	"errors"
	"fmt"
	"html"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/evrenverse/xlsx-tool/internal/format"
	"github.com/xuri/excelize/v2"
)

// checkbox is a form-control check box that lies over the cells of a sheet.
// It is no cell: Excel keeps it in the sheet's VML drawing and, since Excel
// 2010, a second time in a control part. A box may be linked to a cell, which
// then holds TRUE or FALSE.
//
// The newer check boxes that live inside a cell need nothing of this: such a
// cell is a TRUE/FALSE cell with a style (see restoreCellControls).
type checkbox struct {
	format.Checkbox
	shape       string // number of its shape, unique in the sheet
	drawingPart string
	controlPart string // "" when the workbook has none
}

// The drawing is matched as text: Excel writes HTML into it, with <br> left
// open, so it is not well-formed XML.
var (
	drawnShape   = regexp.MustCompile(`(?s)<v:shape\s[^>]*>.*?</v:shape>`)
	shapeNumber  = regexp.MustCompile(`\b(?:o:spid|id)="_x0000_s(\d+)"`)
	shapeID      = regexp.MustCompile(`\sid="([^"]*)"`)
	shapeText    = regexp.MustCompile(`(?s)<v:textbox[^>]*>(.*?)</v:textbox>`)
	lineBreakTag = regexp.MustCompile(`<br\s*/?>`)
	anyTag       = regexp.MustCompile(`<[^>]*>`)
	escapedChar  = regexp.MustCompile(`_x([0-9A-Fa-f]{4})_`)

	checkboxData = regexp.MustCompile(`(?s)<x:ClientData\s[^>]*ObjectType="Checkbox"[^>]*>.*?</x:ClientData>`)
	dataAnchor   = regexp.MustCompile(`<x:Anchor>([^<]*)</x:Anchor>`)
	dataLink     = regexp.MustCompile(`<x:FmlaLink>([^<]*)</x:FmlaLink>`)
	dataUnlocked = regexp.MustCompile(`<x:Locked>\s*[Ff]`)
	dataChecked  = regexp.MustCompile(`\s*<x:Checked(?:\s*/>|>\s*(\d*)\s*</x:Checked>)`)

	sheetProtection  = regexp.MustCompile(`<(?:\w+:)?sheetProtection\s[^>]*>`)
	protectsSheet    = regexp.MustCompile(`\ssheet="(?:1|true)"`)
	protectsControls = regexp.MustCompile(`\sobjects="(?:1|true)"`)

	controlTag     = regexp.MustCompile(`<control\s[^>]*>`)
	controlShape   = regexp.MustCompile(`\sshapeId="(\d+)"`)
	controlName    = regexp.MustCompile(`\sname="([^"]*)"`)
	controlRef     = regexp.MustCompile(`\s\w+:id="([^"]*)"`)
	controlProps   = regexp.MustCompile(`<(?:\w+:)?formControlPr\b[^>]*>`)
	controlChecked = regexp.MustCompile(`\schecked="([^"]*)"`)
)

func submatch(re *regexp.Regexp, data []byte) string {
	if m := re.FindSubmatch(data); m != nil {
		return html.UnescapeString(string(m[1]))
	}
	return ""
}

// workbookCheckboxes returns the check boxes of every sheet that has some, in
// the order of the drawing.
func workbookCheckboxes(path string) (map[string][]checkbox, error) {
	return eachSheet(path, sheetCheckboxes)
}

// eachSheet reads something that lies over the cells of every sheet; a sheet
// that has none of it is left out.
func eachSheet[T any](
	path string, read func(pkg *zip.Reader, sheetPart string) ([]T, error),
) (map[string][]T, error) {
	reader, err := openPackage(path)
	if err != nil {
		return nil, err
	}
	defer reader.Close()
	pkg := &reader.Reader
	sheets, err := worksheetParts(pkg)
	if err != nil {
		return nil, err
	}
	all := map[string][]T{}
	for name, part := range sheets {
		found, err := read(pkg, part)
		if err != nil {
			return nil, fmt.Errorf("sheet %q: %w", name, err)
		}
		if len(found) > 0 {
			all[name] = found
		}
	}
	return all, nil
}

func sheetCheckboxes(pkg *zip.Reader, sheetPart string) ([]checkbox, error) {
	drawings, err := relatedParts(pkg, sheetPart, "vmlDrawing")
	if errors.Is(err, errNoPart) {
		return nil, nil // a sheet without relationships has no drawing
	}
	if err != nil {
		return nil, err
	}
	var boxes []checkbox
	for _, part := range drawings {
		data, err := readPart(pkg, part)
		if err != nil {
			return nil, err
		}
		for _, shape := range drawnShape.FindAll(data, -1) {
			box, ok, err := drawnCheckbox(shape)
			if err != nil {
				return nil, err
			}
			if ok {
				box.drawingPart = part
				boxes = append(boxes, box)
			}
		}
	}
	if len(boxes) == 0 {
		return nil, nil
	}

	controls, err := relatedParts(pkg, sheetPart, "ctrlProp")
	if err != nil {
		return nil, err
	}
	sheet, err := readPart(pkg, sheetPart)
	if err != nil {
		return nil, err
	}
	if protection := sheetProtection.Find(sheet); !protectsSheet.Match(protection) ||
		!protectsControls.Match(protection) {
		for i := range boxes {
			boxes[i].Locked = false
		}
	}
	for _, tag := range controlTag.FindAll(sheet, -1) {
		number := submatch(controlShape, tag)
		i := slices.IndexFunc(boxes, func(b checkbox) bool { return b.shape == number })
		part, known := controls[submatch(controlRef, tag)]
		if i < 0 || !known {
			continue
		}
		data, err := readPart(pkg, part)
		if err != nil {
			return nil, err
		}
		if name := submatch(controlName, tag); name != "" {
			boxes[i].Name = name
		}
		boxes[i].controlPart = part
		boxes[i].Checked = submatch(controlChecked, controlProps.Find(data)) == "Checked"
	}
	return boxes, nil
}

// drawnCheckbox reads one shape of a VML drawing; ok is false when it is no
// check box.
func drawnCheckbox(shape []byte) (box checkbox, ok bool, err error) {
	data := checkboxData.Find(shape)
	if data == nil {
		return box, false, nil
	}
	start := shape[:bytes.IndexByte(shape, '>')+1]
	box.shape = submatch(shapeNumber, start)
	if box.shape == "" {
		return box, false, fmt.Errorf("check box without a shape number: %s", start)
	}
	box.Name = box.shape
	// A shape that got a name carries it as its id, with "_x0020_" for a space.
	if id := submatch(shapeID, start); id != "" && !strings.HasPrefix(id, "_x0000_s") {
		box.Name = unescape(id)
	}
	text := lineBreakTag.ReplaceAllString(submatchRaw(shapeText, shape), " ")
	box.Label = strings.Join(strings.Fields(html.UnescapeString(anyTag.ReplaceAllString(text, ""))), " ")
	box.LinkedCell = strings.ReplaceAll(submatch(dataLink, data), "$", "")
	box.Checked = submatch(dataChecked, data) == "1" // 2 is the grey "mixed"
	box.Locked = !dataUnlocked.Match(data)           // takes effect with the sheet's protection

	// left column, offset, top row, offset, right column, offset, bottom row, offset
	anchor := strings.Split(submatch(dataAnchor, data), ",")
	if len(anchor) != 8 {
		return box, false, fmt.Errorf("check box %s has no anchor", box.shape)
	}
	var corner [4]int
	for i := range corner {
		if corner[i], err = strconv.Atoi(strings.TrimSpace(anchor[2*i])); err != nil {
			return box, false, fmt.Errorf("anchor of check box %s: %w", box.shape, err)
		}
	}
	from, err := excelize.CoordinatesToCellName(corner[0]+1, corner[1]+1)
	if err != nil {
		return box, false, err
	}
	to, err := excelize.CoordinatesToCellName(corner[2]+1, corner[3]+1)
	if err != nil {
		return box, false, err
	}
	box.Range = from + ":" + to
	return box, true, nil
}

func submatchRaw(re *regexp.Regexp, data []byte) string {
	if m := re.FindSubmatch(data); m != nil {
		return string(m[1])
	}
	return ""
}

// touching returns the boxes that lie over a cell of the range, all of them
// for an empty range.
func touching(boxes []checkbox, cellRange string) ([]format.Checkbox, error) {
	var found []format.Checkbox
	for _, box := range boxes {
		if cellRange != "" {
			if touches, err := overlap(box.Range, cellRange); err != nil {
				return nil, err
			} else if !touches {
				continue
			}
		}
		found = append(found, box.Checkbox)
	}
	return found, nil
}

func overlap(a, b string) (bool, error) {
	x, err := rangeCorners(a)
	if err != nil {
		return false, err
	}
	y, err := rangeCorners(b)
	if err != nil {
		return false, err
	}
	return x[0] <= y[2] && y[0] <= x[2] && x[1] <= y[3] && y[1] <= x[3], nil
}

// rangeCorners returns the left column, top row, right column and bottom row.
func rangeCorners(cellRange string) (corners [4]int, err error) {
	from, to, isRange := strings.Cut(cellRange, ":")
	if !isRange {
		to = from
	}
	c1, r1, err := excelize.CellNameToCoordinates(from)
	if err != nil {
		return corners, err
	}
	c2, r2, err := excelize.CellNameToCoordinates(to)
	if err != nil {
		return corners, err
	}
	return [4]int{min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2)}, nil
}

// findCheckbox finds a box by its name or, when a name occurs twice, by the
// number of its shape.
func findCheckbox(boxes []checkbox, key string) (checkbox, error) {
	var named []checkbox
	var known, numbers []string
	for _, box := range boxes {
		if box.shape == key {
			return box, nil
		}
		if box.Name == key {
			named = append(named, box)
			numbers = append(numbers, fmt.Sprintf("%s at %s", box.shape, box.Range))
		}
		known = append(known, strconv.Quote(box.Name))
	}
	switch len(named) {
	case 1:
		return named[0], nil
	case 0:
		return checkbox{}, fmt.Errorf("no such check box; the sheet has: %s", strings.Join(known, ", "))
	default:
		return checkbox{}, fmt.Errorf("the name occurs %d times; use the number instead: %s",
			len(named), strings.Join(numbers, ", "))
	}
}

// linkedCell resolves the cell a box is linked to; both are "" without a link.
func (b checkbox) linkedCell(sheet string) (string, string, error) {
	if b.LinkedCell == "" {
		return "", "", nil
	}
	cell := b.LinkedCell
	if i := strings.LastIndexByte(cell, '!'); i >= 0 {
		sheet, cell = strings.ReplaceAll(strings.Trim(cell[:i], "'"), "''", "'"), cell[i+1:]
	}
	if _, _, err := excelize.CellNameToCoordinates(cell); err != nil {
		return "", "", fmt.Errorf("check box %q is linked to %q, which is no cell", b.Name, b.LinkedCell)
	}
	return sheet, cell, nil
}

// tick is a new state for a check box.
type tick struct {
	checkbox
	checked bool
}

// drawing sets the state in the VML drawing of the sheet.
func (t tick) drawing(data []byte) ([]byte, error) {
	return drawnShape.ReplaceAllFunc(data, func(shape []byte) []byte {
		if submatch(shapeNumber, shape[:bytes.IndexByte(shape, '>')+1]) != t.shape {
			return shape
		}
		return checkboxData.ReplaceAllFunc(shape, func(client []byte) []byte {
			client = dataChecked.ReplaceAll(client, nil)
			if !t.checked {
				return client
			}
			return bytes.Replace(client, []byte("</x:ClientData>"),
				[]byte("<x:Checked>1</x:Checked></x:ClientData>"), 1)
		})
	}), nil
}

// control sets the state in the control part.
func (t tick) control(data []byte) ([]byte, error) {
	return controlProps.ReplaceAllFunc(data, func(tag []byte) []byte {
		tag = controlChecked.ReplaceAll(tag, nil)
		if !t.checked {
			return tag
		}
		name := bytes.IndexAny(tag, " \t\r\n/>")
		return slices.Concat(tag[:name], []byte(` checked="Checked"`), tag[name:])
	}), nil
}
