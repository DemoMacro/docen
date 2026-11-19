interface WorkbookRibbonButton {
  event?: string;
  icon: string;
  label: string;
  disabled?: boolean;
}

interface WorkbookRibbonGroup {
  label: string;
  buttons: readonly WorkbookRibbonButton[];
}

interface WorkbookRibbonTab {
  id: string;
  label: string;
  groups: readonly WorkbookRibbonGroup[];
}

const workbookRibbonTabs: readonly WorkbookRibbonTab[] = [
  {
    id: "home",
    label: "Home",
    groups: [
      {
        label: "Clipboard",
        buttons: [
          { event: "paste", icon: "paste", label: "Paste", disabled: true },
          { event: "cut", icon: "cut", label: "Cut", disabled: true },
          { event: "copy", icon: "copy", label: "Copy", disabled: true },
        ],
      },
      {
        label: "Font",
        buttons: [
          { icon: "bold", label: "Bold", disabled: true },
          { icon: "italic", label: "Italic", disabled: true },
          { icon: "underline", label: "Underline", disabled: true },
        ],
      },
      {
        label: "Alignment",
        buttons: [
          { icon: "align-left", label: "Align left", disabled: true },
          { icon: "align-center", label: "Center", disabled: true },
          { icon: "align-right", label: "Align right", disabled: true },
        ],
      },
      {
        label: "Number",
        buttons: [
          { event: "format-number", icon: "number-symbol", label: "Number format", disabled: true },
          {
            event: "format-percent",
            icon: "number-symbol",
            label: "Percent style",
            disabled: true,
          },
        ],
      },
      {
        label: "Editing",
        buttons: [
          { event: "clear-cell", icon: "eraser", label: "Clear" },
          { event: "filter", icon: "search", label: "Filter", disabled: true },
        ],
      },
    ],
  },
  {
    id: "insert",
    label: "Insert",
    groups: [
      {
        label: "Tables",
        buttons: [{ event: "add-sheet", icon: "table-add", label: "New sheet" }],
      },
      {
        label: "Illustrations",
        buttons: [
          { icon: "insert-picture", label: "Picture", disabled: true },
          { icon: "shapes", label: "Shapes", disabled: true },
          { icon: "chart", label: "Chart", disabled: true },
        ],
      },
      {
        label: "Links",
        buttons: [{ icon: "link", label: "Link", disabled: true }],
      },
    ],
  },
  {
    id: "page-layout",
    label: "Page Layout",
    groups: [
      {
        label: "Sheet options",
        buttons: [
          { icon: "grid", label: "Gridlines", disabled: true },
          { icon: "numbering", label: "Headings", disabled: true },
        ],
      },
      {
        label: "Page setup",
        buttons: [
          { icon: "margins", label: "Margins", disabled: true },
          { icon: "orientation", label: "Orientation", disabled: true },
          { icon: "page-size", label: "Size", disabled: true },
        ],
      },
    ],
  },
  {
    id: "formulas",
    label: "Formulas",
    groups: [
      {
        label: "Function library",
        buttons: [
          { icon: "equation", label: "Insert function", disabled: true },
          { icon: "equation", label: "AutoSum", disabled: true },
        ],
      },
      {
        label: "Calculation",
        buttons: [{ icon: "repeat", label: "Recalculate", disabled: true }],
      },
    ],
  },
  {
    id: "data",
    label: "Data",
    groups: [
      {
        label: "Sort & Filter",
        buttons: [
          { event: "filter", icon: "search", label: "Filter", disabled: true },
          { icon: "sort", label: "Sort", disabled: true },
        ],
      },
      {
        label: "Data tools",
        buttons: [
          { icon: "columns", label: "Text to columns", disabled: true },
          { icon: "table-delete", label: "Remove duplicates", disabled: true },
        ],
      },
    ],
  },
  {
    id: "review",
    label: "Review",
    groups: [
      {
        label: "Proofing",
        buttons: [{ icon: "spell-check", label: "Spelling", disabled: true }],
      },
      {
        label: "Comments",
        buttons: [{ icon: "comment-add", label: "New comment", disabled: true }],
      },
    ],
  },
  {
    id: "view",
    label: "View",
    groups: [
      {
        label: "Show",
        buttons: [
          { icon: "grid", label: "Gridlines", disabled: true },
          { icon: "numbering", label: "Headings", disabled: true },
        ],
      },
      {
        label: "Zoom",
        buttons: [{ icon: "zoom-in", label: "Zoom", disabled: true }],
      },
    ],
  },
];

function createButton(button: WorkbookRibbonButton): HTMLElement {
  const element = document.createElement("docen-ribbon-button");
  element.setAttribute("icon", button.icon);
  element.setAttribute("label", button.label);
  if (button.event) {
    element.setAttribute("event", button.event);
    element.dataset.action = button.event;
  }
  if (button.disabled) element.setAttribute("disabled", "");
  return element;
}

function createRibbon(): DocumentFragment {
  const fragment = document.createDocumentFragment();
  const tablist = document.createElement("fluent-tablist");
  tablist.setAttribute("slot", "tabs");
  tablist.setAttribute("appearance", "transparent");
  tablist.setAttribute("activeid", workbookRibbonTabs[0]!.id);
  fragment.append(tablist);

  for (const tab of workbookRibbonTabs) {
    const tabElement = document.createElement("docen-ribbon-tab");
    tabElement.id = tab.id;
    tabElement.setAttribute("slot", "tab");
    tabElement.textContent = tab.label;
    tablist.append(tabElement);

    const panel = document.createElement("docen-ribbon-panel");
    panel.setAttribute("value", tab.id);
    for (const group of tab.groups) {
      const groupElement = document.createElement("docen-ribbon-group");
      groupElement.setAttribute("label", group.label);
      for (const button of group.buttons) groupElement.append(createButton(button));
      panel.append(groupElement);
    }
    fragment.append(panel);
  }
  return fragment;
}

export function renderWorkbookRibbon(): DocumentFragment {
  return createRibbon();
}
