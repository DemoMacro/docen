import type { RibbonTab } from "../ui";

const WORKBOOK_RIBBON_TABS: readonly RibbonTab[] = [
  {
    id: "home",
    label: "Home",
    groups: [
      {
        id: "clipboard",
        label: "Clipboard",
        controls: [
          { type: "button", event: "paste", icon: "paste", label: "Paste", disabled: true },
          { type: "button", event: "cut", icon: "cut", label: "Cut", disabled: true },
          { type: "button", event: "copy", icon: "copy", label: "Copy", disabled: true },
        ],
      },
      {
        id: "font",
        label: "Font",
        controls: [
          { type: "button", icon: "bold", label: "Bold", disabled: true },
          { type: "button", icon: "italic", label: "Italic", disabled: true },
          { type: "button", icon: "underline", label: "Underline", disabled: true },
        ],
      },
      {
        id: "alignment",
        label: "Alignment",
        controls: [
          { type: "button", icon: "align-left", label: "Align left", disabled: true },
          { type: "button", icon: "align-center", label: "Center", disabled: true },
          { type: "button", icon: "align-right", label: "Align right", disabled: true },
        ],
      },
      {
        id: "number",
        label: "Number",
        controls: [
          {
            type: "button",
            event: "format-number",
            icon: "number-symbol",
            label: "Number format",
            disabled: true,
          },
          {
            type: "button",
            event: "format-percent",
            icon: "number-symbol",
            label: "Percent style",
            disabled: true,
          },
        ],
      },
      {
        id: "editing",
        label: "Editing",
        controls: [
          { type: "button", event: "clear-cell", icon: "eraser", label: "Clear" },
          { type: "button", event: "filter", icon: "search", label: "Filter", disabled: true },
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
        controls: [{ type: "button", event: "add-sheet", icon: "table-add", label: "New sheet" }],
      },
      {
        id: "illustrations",
        label: "Illustrations",
        controls: [
          { type: "button", icon: "insert-picture", label: "Picture", disabled: true },
          { type: "button", icon: "shapes", label: "Shapes", disabled: true },
          { type: "button", icon: "chart", label: "Chart", disabled: true },
        ],
      },
      {
        id: "links",
        label: "Links",
        controls: [{ type: "button", icon: "link", label: "Link", disabled: true }],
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
          { type: "button", icon: "grid", label: "Gridlines", disabled: true },
          { type: "button", icon: "numbering", label: "Headings", disabled: true },
        ],
      },
      {
        id: "page-setup",
        label: "Page setup",
        controls: [
          { type: "button", icon: "margins", label: "Margins", disabled: true },
          { type: "button", icon: "orientation", label: "Orientation", disabled: true },
          { type: "button", icon: "page-size", label: "Size", disabled: true },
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
          { type: "button", icon: "equation", label: "Insert function", disabled: true },
          { type: "button", icon: "equation", label: "AutoSum", disabled: true },
        ],
      },
      {
        id: "calculation",
        label: "Calculation",
        controls: [{ type: "button", icon: "repeat", label: "Recalculate", disabled: true }],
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
          { type: "button", event: "filter", icon: "search", label: "Filter", disabled: true },
          { type: "button", icon: "sort", label: "Sort", disabled: true },
        ],
      },
      {
        id: "data-tools",
        label: "Data tools",
        controls: [
          { type: "button", icon: "columns", label: "Text to columns", disabled: true },
          { type: "button", icon: "table-delete", label: "Remove duplicates", disabled: true },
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
        controls: [{ type: "button", icon: "spell-check", label: "Spelling", disabled: true }],
      },
      {
        id: "comments",
        label: "Comments",
        controls: [{ type: "button", icon: "comment-add", label: "New comment", disabled: true }],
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
          { type: "button", icon: "grid", label: "Gridlines", disabled: true },
          { type: "button", icon: "numbering", label: "Headings", disabled: true },
        ],
      },
      {
        id: "zoom",
        label: "Zoom",
        controls: [{ type: "button", icon: "zoom-in", label: "Zoom", disabled: true }],
      },
    ],
  },
];

export function workbookRibbonTabs(): readonly RibbonTab[] {
  return WORKBOOK_RIBBON_TABS;
}
