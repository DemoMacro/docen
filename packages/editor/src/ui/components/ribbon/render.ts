import type {
  RibbonControl,
  RibbonControlOrLayout,
  RibbonControlSize,
  RibbonGroup,
  RibbonLayout,
  RibbonMenuItem,
  RibbonTab,
} from "../../addin/types";
import { t } from "../../i18n";

export function renderRibbonFromSchema(
  tabs: readonly RibbonTab[],
  actions: readonly RibbonControl[] = [],
  scope: Element = document.documentElement,
  activeTab?: string | null,
): DocumentFragment {
  const fragment = document.createDocumentFragment();
  const tabList = document.createElement("fluent-tablist");
  tabList.setAttribute("slot", "tabs");
  tabList.setAttribute("appearance", "transparent");
  const visibleTabs = tabs.filter((tab) => !tab.contextual);
  const activeId = visibleTabs.find((tab) => tab.id === activeTab)?.id ?? visibleTabs[0]?.id;
  if (activeId) tabList.setAttribute("activeid", activeId);
  fragment.append(tabList);

  for (const tab of visibleTabs) {
    const built = buildContextualTab(tab, scope);
    tabList.append(built.tab);
    fragment.append(built.panel);
  }
  for (const control of actions) {
    const element = buildControl(control, scope);
    element.setAttribute("slot", "actions");
    fragment.append(element);
  }
  return fragment;
}

export function buildContextualTab(
  tab: RibbonTab,
  scope: Element = document.documentElement,
): { tab: HTMLElement; panel: HTMLElement } {
  const tabElement = document.createElement("docen-ribbon-tab");
  tabElement.setAttribute("slot", "tab");
  tabElement.id = tab.id;
  tabElement.textContent = t(tab.label, scope);
  const panel = document.createElement("docen-ribbon-panel");
  panel.setAttribute("value", tab.id);
  for (const group of tab.groups) panel.append(buildGroup(group, scope));
  return { tab: tabElement, panel };
}

function buildGroup(group: RibbonGroup, scope: Element): HTMLElement {
  const element = document.createElement("docen-ribbon-group");
  element.setAttribute("label", t(group.label, scope));
  if (group.launcher) element.setAttribute("launcher", group.launcher);
  for (const control of group.controls) element.append(buildControlOrLayout(control, scope));
  return element;
}

function buildControlOrLayout(control: RibbonControlOrLayout, scope: Element): HTMLElement {
  return control.type === "layout" ? buildLayout(control, scope) : buildControl(control, scope);
}

function buildLayout(layout: RibbonLayout, scope: Element): HTMLElement {
  const element = document.createElement("div");
  element.className =
    layout.layout === "column" ? "rb-col" : layout.layout === "row" ? "rb-row" : "rb-grid";
  if (layout.layout === "grid" && layout.columns) {
    element.dataset.columns = "";
    element.style.setProperty("--rb-grid-cols", String(layout.columns));
  }
  for (const control of layout.controls) element.append(buildControlOrLayout(control, scope));
  return element;
}

function applyBase(
  element: HTMLElement,
  control: {
    icon?: string;
    label?: string;
    event?: string;
    value?: string;
    iconOnly?: boolean;
    size?: RibbonControlSize;
    disabled?: boolean;
  },
  scope: Element,
): void {
  if (control.icon) element.setAttribute("icon", control.icon);
  if (control.label) element.setAttribute("label", t(control.label, scope));
  if (control.event) element.setAttribute("event", control.event);
  if (control.value) element.setAttribute("value", control.value);
  if (control.iconOnly) element.setAttribute("icon-only", "");
  if (control.size) element.setAttribute("size", control.size);
  if (control.disabled) element.setAttribute("disabled", "");
}

function translateItems(items: readonly RibbonMenuItem[], scope: Element): RibbonMenuItem[] {
  return items.map((item) => ({
    ...item,
    text: item.text ? t(item.text, scope) : item.text,
  }));
}

function buildControl(control: RibbonControl, scope: Element): HTMLElement {
  switch (control.type) {
    case "separator": {
      const element = document.createElement("span");
      element.className = "rb-vsep";
      return element;
    }
    case "button": {
      const element = document.createElement(
        control.toggle ? "docen-ribbon-toggle-button" : "docen-ribbon-button",
      );
      applyBase(element, control, scope);
      return element;
    }
    case "checkbox": {
      const element = document.createElement("docen-ribbon-checkbox");
      applyBase(element, control, scope);
      if (control.checked) element.setAttribute("checked", "");
      return element;
    }
    case "menu": {
      const element = document.createElement("docen-ribbon-menu");
      applyBase(element, control, scope);
      element.setAttribute("items", JSON.stringify(translateItems(control.items ?? [], scope)));
      return element;
    }
    case "split": {
      const element = document.createElement("docen-ribbon-split-button");
      applyBase(element, control, scope);
      element.setAttribute("items", JSON.stringify(translateItems(control.items ?? [], scope)));
      if (control.toggle) element.setAttribute("pressed-face", "");
      return element;
    }
    case "combobox": {
      const element = document.createElement("docen-ribbon-combobox");
      applyBase(element, control, scope);
      if (control.value != null) element.setAttribute("value", control.value);
      element.setAttribute("items", JSON.stringify(translateItems(control.items ?? [], scope)));
      if (control.source) element.setAttribute("source", control.source);
      if (control.comboboxSize === "short") element.setAttribute("size", "short");
      return element;
    }
    case "input": {
      const element = document.createElement("docen-ribbon-input");
      applyBase(element, control, scope);
      if (control.value != null) element.setAttribute("value", control.value);
      return element;
    }
    case "color-picker": {
      const element = document.createElement("docen-color-picker");
      applyBase(element, control, scope);
      if (control.defaultColor) element.setAttribute("default-color", control.defaultColor);
      if (control.palette) element.setAttribute("palette", control.palette);
      if (control.panel) element.setAttribute("panel", control.panel);
      return element;
    }
    case "gallery": {
      const element = document.createElement("docen-ribbon-gallery");
      applyBase(element, control, scope);
      element.setAttribute("items", JSON.stringify(translateItems(control.items ?? [], scope)));
      if (control.visibleCount != null)
        element.setAttribute("visible-count", String(control.visibleCount));
      return element;
    }
  }
}
