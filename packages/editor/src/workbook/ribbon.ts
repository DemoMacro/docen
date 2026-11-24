import type { RibbonControlOrLayout, RibbonTab } from "../ui";
import { localizeWorkbookRibbon } from "./i18n";

const row = (controls: readonly RibbonControlOrLayout[]) => ({
  type: "layout" as const,
  layout: "row" as const,
  controls,
});

const column = (controls: readonly RibbonControlOrLayout[]) => ({
  type: "layout" as const,
  layout: "column" as const,
  controls,
});

function alignButton(
  event: "horizontal-align" | "vertical-align",
  value: string,
  icon: string,
  label: string,
): RibbonControlOrLayout {
  return { type: "button", event, value, icon, label, iconOnly: true, toggle: true };
}

const WORKBOOK_RIBBON_TABS: readonly RibbonTab[] = [
  {
    id: "home",
    label: "Home",
    groups: [
      {
        id: "clipboard",
        label: "Clipboard",
        controls: [
          {
            type: "split",
            event: "paste",
            icon: "paste",
            label: "Paste",
            size: "large",
            items: [
              { text: "Paste", value: "all" },
              { text: "Paste values", value: "values" },
              { text: "Paste formulas", value: "formulas" },
            ],
          },
          column([
            { type: "button", event: "cut", icon: "cut", label: "Cut", iconOnly: true },
            { type: "button", event: "copy", icon: "copy", label: "Copy", iconOnly: true },
          ]),
        ],
      },
      {
        id: "font",
        label: "Font",
        controls: [
          column([
            row([
              {
                type: "combobox",
                event: "font-name",
                value: "Calibri",
                source: "local-fonts",
                items: [{ text: "Calibri" }, { text: "Arial" }, { text: "Times New Roman" }],
              },
              {
                type: "combobox",
                event: "font-size",
                value: "11",
                comboboxSize: "short",
                items: [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72].map(
                  (size) => ({ text: String(size) }),
                ),
              },
              {
                type: "button",
                event: "grow-font",
                icon: "grow-font",
                label: "Increase font size",
                iconOnly: true,
              },
              {
                type: "button",
                event: "shrink-font",
                icon: "shrink-font",
                label: "Decrease font size",
                iconOnly: true,
              },
            ]),
            row([
              {
                type: "button",
                event: "bold",
                icon: "bold",
                label: "Bold",
                iconOnly: true,
                toggle: true,
              },
              {
                type: "button",
                event: "italic",
                icon: "italic",
                label: "Italic",
                iconOnly: true,
                toggle: true,
              },
              {
                type: "button",
                event: "underline",
                icon: "underline",
                label: "Underline",
                iconOnly: true,
                toggle: true,
              },
              {
                type: "split",
                event: "cell-border",
                icon: "border",
                label: "Borders",
                iconOnly: true,
                items: [
                  { text: "Bottom border", value: "bottom" },
                  { text: "Top border", value: "top" },
                  { text: "Left border", value: "left" },
                  { text: "Right border", value: "right" },
                  { text: "No border", value: "none" },
                  { text: "All borders", value: "all" },
                  { text: "Outside borders", value: "outside" },
                ],
              },
              {
                type: "color-picker",
                event: "font-color",
                icon: "font-color",
                label: "Font color",
                iconOnly: true,
              },
              {
                type: "color-picker",
                event: "cell-fill",
                icon: "shading",
                label: "Fill Color",
                iconOnly: true,
              },
            ]),
          ]),
        ],
      },
      {
        id: "alignment",
        label: "Alignment",
        controls: [
          column([
            row([
              alignButton("vertical-align", "top", "align-top", "Top"),
              alignButton("vertical-align", "center", "align-middle", "Middle"),
              alignButton("vertical-align", "bottom", "align-bottom", "Bottom"),
              {
                type: "button",
                event: "wrap-text",
                icon: "wrap",
                label: "Wrap text",
                iconOnly: true,
                toggle: true,
              },
            ]),
            row([
              alignButton("horizontal-align", "left", "align-left", "Align left"),
              alignButton("horizontal-align", "center", "align-center", "Center"),
              alignButton("horizontal-align", "right", "align-right", "Align right"),
              {
                type: "split",
                event: "merge-cells",
                icon: "merge-cells",
                label: "Merge & Center",
                items: [
                  { text: "Merge & Center", value: "center" },
                  { text: "Merge cells", value: "merge" },
                  { text: "Unmerge cells", value: "unmerge" },
                ],
              },
            ]),
          ]),
        ],
      },
      {
        id: "number",
        label: "Number",
        controls: [
          column([
            row([
              {
                type: "combobox",
                event: "number-format",
                value: "General",
                items: [
                  { text: "General", value: "General" },
                  { text: "Number", value: "#,##0.00" },
                  { text: "Currency", value: "$#,##0.00" },
                  { text: "Percent", value: "0%" },
                  { text: "Date", value: "m/d/yy" },
                ],
              },
            ]),
            row([
              {
                type: "button",
                event: "percent-style",
                icon: "percent",
                label: "Percent",
                iconOnly: true,
              },
              {
                type: "button",
                event: "comma-style",
                icon: "comma",
                label: "Comma",
                iconOnly: true,
              },
            ]),
          ]),
        ],
      },
      {
        id: "cells",
        label: "Cells",
        controls: [
          column([
            {
              type: "menu",
              event: "axis-structure",
              icon: "table-add",
              label: "Insert",
              items: [
                { text: "Insert rows", value: "insert-rows" },
                { text: "Insert columns", value: "insert-columns" },
              ],
            },
            {
              type: "menu",
              event: "axis-structure",
              icon: "table-delete-row",
              label: "Delete",
              items: [
                { text: "Delete rows", value: "delete-rows" },
                { text: "Delete columns", value: "delete-columns" },
              ],
            },
            {
              type: "menu",
              event: "axis-visibility",
              icon: "table",
              label: "Format",
              items: [
                { text: "Hide rows", value: "hide-rows" },
                { text: "Unhide rows", value: "unhide-rows" },
                { text: "Hide columns", value: "hide-columns" },
                { text: "Unhide columns", value: "unhide-columns" },
              ],
            },
          ]),
        ],
      },
      {
        id: "editing",
        label: "Editing",
        controls: [
          column([
            { type: "button", event: "auto-sum", icon: "equation", label: "AutoSum" },
            { type: "button", event: "clear-cell", icon: "eraser", label: "Clear" },
          ]),
          { type: "button", event: "find", icon: "search", label: "Find", size: "large" },
        ],
      },
    ],
  },
  {
    id: "insert",
    label: "Insert",
    groups: [
      {
        id: "tables",
        label: "Tables",
        controls: [
          {
            type: "button",
            event: "add-sheet",
            icon: "table-add",
            label: "New sheet",
            size: "large",
          },
          { type: "button", event: "insert-table", icon: "table", label: "Table", size: "large" },
        ],
      },
      {
        id: "illustrations",
        label: "Illustrations",
        controls: [
          {
            type: "button",
            event: "insert-picture",
            icon: "insert-picture",
            label: "Picture",
            size: "large",
          },
          {
            type: "menu",
            event: "insert-shape",
            icon: "shapes",
            label: "Shapes",
            items: [
              { text: "Rectangle", value: "rect" },
              { text: "Ellipse", value: "ellipse" },
            ],
          },
        ],
      },
      {
        id: "charts",
        label: "Charts",
        controls: [
          { type: "button", event: "insert-chart", icon: "chart", label: "Chart", size: "large" },
        ],
      },
      {
        id: "links",
        label: "Links",
        controls: [
          { type: "button", event: "insert-link", icon: "link", label: "Link", size: "large" },
        ],
      },
    ],
  },
  {
    id: "page-layout",
    label: "Page Layout",
    groups: [
      {
        id: "sheet-options",
        label: "Sheet options",
        controls: [
          { type: "checkbox", event: "gridlines", label: "Gridlines", checked: true },
          { type: "checkbox", event: "headings", label: "Headings", checked: true },
        ],
      },
      {
        id: "page-setup",
        label: "Page setup",
        controls: [
          {
            type: "menu",
            event: "page-margins",
            icon: "margins",
            label: "Margins",
            size: "large",
            items: [
              { text: "Normal", value: "normal" },
              { text: "Narrow", value: "narrow" },
            ],
          },
          column([
            {
              type: "menu",
              event: "page-orientation",
              icon: "orientation",
              label: "Orientation",
              items: [
                { text: "Portrait", value: "portrait" },
                { text: "Landscape", value: "landscape" },
              ],
            },
            {
              type: "menu",
              event: "page-size",
              icon: "page-size",
              label: "Size",
              items: [
                { text: "Letter", value: "letter" },
                { text: "A4", value: "a4" },
              ],
            },
          ]),
        ],
      },
    ],
  },
  {
    id: "formulas",
    label: "Formulas",
    groups: [
      {
        id: "function-library",
        label: "Function library",
        controls: [
          {
            type: "button",
            event: "open-formula-dialog",
            icon: "equation",
            label: "Insert function",
            size: "large",
          },
          {
            type: "button",
            event: "auto-sum",
            icon: "equation",
            label: "AutoSum",
            size: "large",
          },
        ],
      },
      {
        id: "calculation",
        label: "Calculation",
        controls: [
          {
            type: "button",
            event: "recalculate",
            icon: "repeat",
            label: "Recalculate",
          },
        ],
      },
    ],
  },
  {
    id: "data",
    label: "Data",
    groups: [
      {
        id: "sort-filter",
        label: "Sort & Filter",
        controls: [
          {
            type: "menu",
            event: "filter",
            icon: "filter",
            label: "Filter",
            size: "large",
            items: [
              { text: "Turn on filter", value: "toggle" },
              { text: "Clear filters", value: "clear" },
            ],
          },
          {
            type: "menu",
            event: "sort",
            icon: "sort",
            label: "Sort",
            size: "large",
            items: [
              { text: "Sort ascending", value: "ascending" },
              { text: "Sort descending", value: "descending" },
            ],
          },
        ],
      },
      {
        id: "data-tools",
        label: "Data tools",
        controls: [
          {
            type: "menu",
            event: "text-to-columns",
            icon: "columns",
            label: "Text to columns",
            items: [
              { text: "Comma", value: "comma" },
              { text: "Tab", value: "tab" },
              { text: "Semicolon", value: "semicolon" },
              { text: "Space", value: "space" },
            ],
          },
          {
            type: "button",
            event: "remove-duplicates",
            icon: "table-delete",
            label: "Remove duplicates",
          },
        ],
      },
    ],
  },
  {
    id: "review",
    label: "Review",
    groups: [
      {
        id: "proofing",
        label: "Proofing",
        controls: [
          {
            type: "button",
            event: "spelling",
            icon: "spell-check",
            label: "Spelling",
            disabled: true,
          },
        ],
      },
      {
        id: "comments",
        label: "Comments",
        controls: [
          {
            type: "button",
            event: "new-comment",
            icon: "comment-add",
            label: "New comment",
          },
          {
            type: "button",
            event: "show-comments",
            icon: "comment",
            label: "Show comments",
          },
        ],
      },
    ],
  },
  {
    id: "view",
    label: "View",
    groups: [
      {
        id: "show",
        label: "Show",
        controls: [
          { type: "checkbox", event: "gridlines", label: "Gridlines", checked: true },
          { type: "checkbox", event: "headings", label: "Headings", checked: true },
        ],
      },
      {
        id: "zoom",
        label: "Zoom",
        controls: [
          { type: "button", event: "zoom-out", icon: "zoom-out", label: "Zoom out" },
          { type: "button", event: "zoom-in", icon: "zoom-in", label: "Zoom in" },
        ],
      },
      {
        id: "window",
        label: "Window",
        controls: [
          {
            type: "menu",
            event: "freeze-panes",
            icon: "grid",
            label: "Freeze panes",
            items: [
              { text: "Freeze panes", value: "freeze" },
              { text: "Freeze top row", value: "top-row" },
              { text: "Freeze first column", value: "first-column" },
              { text: "Unfreeze panes", value: "unfreeze" },
            ],
          },
        ],
      },
    ],
  },
];

export function workbookRibbonTabs(): readonly RibbonTab[] {
  return localizeWorkbookRibbon(WORKBOOK_RIBBON_TABS);
}
