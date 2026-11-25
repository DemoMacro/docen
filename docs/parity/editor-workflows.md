# Office editor workflows

The three demos use the same workspace, title bar, ribbon renderer, document area and status bar. The domain editor owns its commands and canvas. Verify edits through the demo, then save and reopen the file with the corresponding `office-open` codec.

| Priority | Surface                       | Implementation and acceptance                                                                                                                                                                                                                                                                                              |
| -------- | ----------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| 1        | Workbook ribbon               | Keep large commands beside stacks of compact controls. Switch all seven tabs in English and Chinese. Check that the formula bar stays in place and that a command reached through Home, its domain tab or command search edits the same selection.                                                                         |
| 2        | Excel / WPS cell editing      | Check double-click, F2, direct typing, IME composition, formula-bar edits, Enter, Tab, Escape and undo. Exercise single, rectangular, discontiguous, hidden and merged ranges. Navigate to XFD1048576 on a sparse sheet and check both scroll axes. Save and reopen formulas, cached values, themed fills and font colors. |
| 3        | Workbook objects              | Insert/delete rows and columns around formulas, charts, page breaks, comments and anchored objects. Compare the resulting references and anchors after reopen. Test scatter and bubble series with distinct X, Y and size arrays.                                                                                          |
| 4        | Word / WPS Writer             | Edit a styled paragraph and nested table across a portrait/landscape section boundary. Move an anchored picture, undo, save and reopen. Compare pagination, line breaks and object bounds with the existing PDF oracle.                                                                                                    |
| 5        | PowerPoint / WPS Presentation | Select, group, move, resize and reorder shapes, edit text and chart series, then undo and reopen. Compare text bounds, stacking order and inherited master/layout formatting with the slide oracle.                                                                                                                        |

Use the existing Word and PowerPoint corpus and oracle scripts. Keep projection results, actual desktop PDF comparisons and files without a reference export separate in reports. Run Office COM exports serially. For ribbon changes, record viewport size, locale, active tab and measured bounds from the actual demo in a browser.

## Shared shell and format-specific controls

Keep ribbon display modes, tab navigation, command search and group layout in the shared workspace components. Each editor supplies the commands, selection state and document operations for its file type. The spreadsheet formula bar and sheet tabs belong to the workbook surface. Word pagination and PowerPoint slide navigation have their own surfaces.

At 1366 × 850 in desktop Chrome, double-click an active tab in each demo, click a tab to reveal its commands, and press Ctrl+F1 to pin them again. The collapsed ribbon measures 45 px across all three demos. Expanded ribbon heights in this viewport are 166 px for the document and 163 px for the workbook and presentation.

In the workbook demo, check a text value, a numeric value and a formula returning the same number. General alignment places text at the left and numbers at the right. Both numeric results use the cell font color. Check that row and column headings track a discontiguous selection. Press Ctrl+Shift+% and undo to verify the stored value survives the format change.

In Home → Font, select B2:D4 and choose Outside borders. Select F7 and repeat the command with the main Borders button. Choose No border, undo, save and reopen. The eight perimeter cells and F7 should retain their borders while C3 stays empty. For a merged range, check a bottom border stored on the middle perimeter cell and a right border stored on the bottom corner. Each segment should cover only its own cell edge.

Open a workbook on its second sheet. Use Home → Cells → Insert → New sheet or Shift+F11 to insert before the active sheet. The plus button appends a sheet. After undo, redo and XLSX reopen, verify the active tab, the original sheet contents and the scope of any sheet-local names.

## Acceptance order

1. Exercise the three Home tabs at the same viewport and locale. Compare the title bar, search, ribbon tab strip and status bar together. Compare the command groups separately against Word, Excel and PowerPoint. In Excel, test both the main action and the arrow on Paste and Merge & Center.
2. Trace one workbook selection from pointer or keyboard input through formula entry, formatting, copy, undo and XLSX reopen. Include a protected destination and a range containing blank cells. Format an empty column, enter `0.125` in its last row, save and reopen. Check both its percentage display and its stored value. Rectangular fills and per-cell formatting support up to 100,000 cells per operation.
3. For Word, use a document with a section break, an anchored picture and a table across pages. For PowerPoint, use a layout placeholder and grouped shapes. Edit in the canvas, undo, reopen and compare the affected pages or slides with the corresponding desktop exports. Record the Office application actually used to produce each PDF.

## Product references

- [Excel worksheet borders](https://support.microsoft.com/en-us/excel/apply-or-remove-cell-borders-on-a-worksheet)
- [Excel worksheet insertion](https://support.microsoft.com/en-us/excel/get-started/insert-or-delete-a-worksheet)
- [Office font size ranges and increments](https://support.microsoft.com/en-us/office/fonts/change-the-font-size) and [WPS Spreadsheet font controls](https://wps.com/academy/how-to-change-font-size-font-colour-and-font-style-in-excel-quick-tutorials-1865334)
- [Excel cell merging](https://support.microsoft.com/en-gb/excel/get-started/merge-and-unmerge-cells-in-excel) and [WPS Spreadsheet merge options](https://wps.com/academy/multiple-methods-of-merging-cells/1861390)
- [Excel number formats](https://support.microsoft.com/en-us/excel/display-dates-times-currency-fractions-or-percentages)
- [PowerPoint layout placeholders](https://support.microsoft.com/en-us/powerpoint/add-edit-or-remove-a-placeholder-on-a-slide-layout)
- [Word font-size steps for mixed selections](https://learn.microsoft.com/en-us/office/vba/api/word.font.shrink)
- [Microsoft Excel basic tasks](https://support.microsoft.com/en-us/excel/basic-tasks-in-excel)
- [Excel paste options](https://support.microsoft.com/en-us/excel/paste-options)
- [WPS Spreadsheet cell alignment](https://wps.com/academy/how-to-set-the-cell-alignment-in-wps-spreadsheet/1861441)
- [WPS Spreadsheet keyboard editing](https://wps.com/academy/how-to-press-enter-in-wps-spreadsheet-step-by-step-guide-quick-tutorials-1878683)
- [Microsoft Office ribbon display and shortcuts](https://support.microsoft.com/en-us/office/foundations-experiences/show-or-hide-the-ribbon-in-office)
- [Excel percentage formats](https://support.microsoft.com/en-us/excel/format-numbers-as-percentages-in-excel)
