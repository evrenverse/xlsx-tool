package commands

import (
	"archive/zip"
	"encoding/xml"
	"errors"
	"fmt"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/evrenverse/xlsx-tool/internal/format"
	"github.com/xuri/excelize/v2"
)

// threadNotice is what Excel puts in front of a comment thread for versions
// that cannot show one.
var threadNotice = regexp.MustCompile(`(?s)^\[[^\]]*\].*?linkid=870924\s*`)

// overlays holds what lies over the cells of a workbook, by sheet name.
type overlays struct {
	checkboxes map[string][]checkbox
	textBoxes  map[string][]format.Note
}

func readOverlays(path string) (o overlays, err error) {
	if o.checkboxes, err = workbookCheckboxes(path); err != nil {
		return o, fmt.Errorf("read check boxes: %w", err)
	}
	if o.textBoxes, err = eachSheet(path, sheetTextBoxes); err != nil {
		return o, fmt.Errorf("read text boxes: %w", err)
	}
	return o, nil
}

// notes returns what the sheet tells beside its cells, in reading order: its
// comments, the messages of its input rules and its text boxes. A range keeps
// those that touch it.
func (o overlays) notes(f *excelize.File, sheet, cellRange string) ([]format.Note, error) {
	notes := slices.Clone(o.textBoxes[sheet])
	comments, err := f.GetComments(sheet)
	if err != nil {
		return nil, fmt.Errorf("read comments: %w", err)
	}
	for _, comment := range comments {
		text := comment.Text
		for _, run := range comment.Paragraph {
			text += run.Text
		}
		text = threadNotice.ReplaceAllString(text, "")
		notes = append(notes, format.Note{Kind: "comment", Range: comment.Cell, Text: text})
	}
	rules, err := f.GetDataValidations(sheet)
	if err != nil {
		return nil, fmt.Errorf("read input rules: %w", err)
	}
	for _, rule := range rules {
		text := rule.Prompt
		if text == nil {
			text = rule.Error
		}
		if text != nil {
			notes = append(notes, format.Note{Kind: "input rule", Range: rule.Sqref, Text: unescape(*text)})
		}
	}

	corners := map[string][4]int{} // of the first cells of a note
	kept := notes[:0]
	for _, note := range notes {
		note.Text = strings.Join(strings.Fields(note.Text), " ")
		ranges := strings.Fields(note.Range)
		touches := cellRange == ""
		for i, r := range ranges {
			box, err := rangeCorners(r)
			if err != nil {
				return nil, fmt.Errorf("%s at %q: %w", note.Kind, note.Range, err)
			}
			if i == 0 {
				corners[note.Range] = box
			}
			if !touches {
				if touches, err = overlap(r, cellRange); err != nil {
					return nil, err
				}
			}
		}
		if touches && note.Text != "" && len(ranges) > 0 {
			kept = append(kept, note)
		}
	}
	slices.SortStableFunc(kept, func(a, b format.Note) int {
		x, y := corners[a.Range], corners[b.Range]
		if x[1] != y[1] {
			return x[1] - y[1]
		}
		return x[0] - y[0]
	})
	return kept, nil
}

// unescape resolves the characters that Excel stores as "_x000a_".
func unescape(text string) string {
	return escapedChar.ReplaceAllStringFunc(text, func(s string) string {
		code, _ := strconv.ParseUint(s[2:6], 16, 16) // four hex digits
		return string(rune(code))
	})
}

// element is a node of an XML tree.
type element struct {
	XMLName  xml.Name
	Text     string    `xml:",chardata"`
	Children []element `xml:",any"`
}

// find returns the first node with the name below e, nil without one.
func (e *element) find(name string) *element {
	for i := range e.Children {
		child := &e.Children[i]
		if child.XMLName.Local == name {
			return child
		}
		if found := child.find(name); found != nil {
			return found
		}
	}
	return nil
}

// drawnText returns the text of the shapes below e, with a space between two
// paragraphs. Excel stores a formula twice: as math, and as plain text in the
// fallback for programs that cannot set math.
func (e *element) drawnText() string {
	switch e.XMLName.Local {
	case "t":
		return e.Text
	case "br":
		return " "
	case "AlternateContent":
		for i := range e.Children {
			if child := &e.Children[i]; child.XMLName.Local == "Fallback" && child.find("t") != nil {
				return child.drawnText()
			}
		}
	}
	var text strings.Builder
	for i := range e.Children {
		text.WriteString(e.Children[i].drawnText())
	}
	if e.XMLName.Local == "p" {
		text.WriteByte(' ')
	}
	return text.String()
}

func sheetTextBoxes(pkg *zip.Reader, sheetPart string) ([]format.Note, error) {
	drawings, err := relatedParts(pkg, sheetPart, "drawing")
	if errors.Is(err, errNoPart) {
		return nil, nil // a sheet without relationships has no drawing
	}
	if err != nil {
		return nil, err
	}
	var notes []format.Note
	for _, part := range drawings {
		data, err := readPart(pkg, part)
		if err != nil {
			return nil, err
		}
		var root element
		if err := xml.Unmarshal(data, &root); err != nil {
			return nil, fmt.Errorf("parse %s: %w", part, err)
		}
		for i := range root.Children {
			anchor := &root.Children[i]
			// A control's caption belongs to the control, which Excel wraps
			// into an AlternateContent of its own.
			if anchor.find("from") == nil || anchor.find("compatExt") != nil {
				continue
			}
			text := anchor.drawnText()
			if strings.TrimSpace(text) == "" {
				continue
			}
			cells, err := anchoredRange(anchor)
			if err != nil {
				return nil, fmt.Errorf("%s: %w", part, err)
			}
			notes = append(notes, format.Note{Kind: "text box", Range: cells, Text: text})
		}
	}
	return notes, nil
}

func anchoredRange(anchor *element) (string, error) {
	from, to := anchor.find("from"), anchor.find("to")
	if to == nil {
		to = from // oneCellAnchor
	}
	var names [2]string
	for i, corner := range []*element{from, to} {
		column, row := corner.find("col"), corner.find("row")
		if column == nil || row == nil {
			return "", errors.New("anchor without a cell")
		}
		c, err := strconv.Atoi(strings.TrimSpace(column.Text))
		if err != nil {
			return "", err
		}
		r, err := strconv.Atoi(strings.TrimSpace(row.Text))
		if err != nil {
			return "", err
		}
		if names[i], err = excelize.CoordinatesToCellName(c+1, r+1); err != nil {
			return "", err
		}
	}
	if names[0] == names[1] {
		return names[0], nil
	}
	return names[0] + ":" + names[1], nil
}
