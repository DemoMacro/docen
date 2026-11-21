import type { RibbonControlOrLayout, RibbonMenuItem, RibbonTab } from "../ui/addin/types";
import { registerTranslation } from "../ui/i18n";

const TEXTS: Readonly<Record<string, string>> = {
  Home: "开始",
  Insert: "插入",
  "Page Layout": "页面布局",
  Formulas: "公式",
  Data: "数据",
  Review: "审阅",
  View: "视图",
  Clipboard: "剪贴板",
  Font: "字体",
  Alignment: "对齐方式",
  Number: "数字",
  Editing: "编辑",
  Tables: "表格",
  Illustrations: "插图",
  Links: "链接",
  "Sheet options": "工作表选项",
  "Page setup": "页面设置",
  "Function library": "函数库",
  Calculation: "计算",
  "Sort & Filter": "排序和筛选",
  "Data tools": "数据工具",
  Proofing: "校对",
  Comments: "批注",
  Show: "显示",
  Zoom: "缩放",
  Window: "窗口",
  Paste: "粘贴",
  "Paste values": "粘贴值",
  "Paste formulas": "粘贴公式",
  Cut: "剪切",
  Copy: "复制",
  Bold: "加粗",
  Italic: "倾斜",
  Underline: "下划线",
  "Font color": "字体颜色",
  Highlight: "突出显示",
  "Align left": "左对齐",
  Center: "居中",
  "Align right": "右对齐",
  "Vertical alignment": "垂直对齐",
  Top: "顶端对齐",
  Middle: "中部对齐",
  Bottom: "底端对齐",
  "Wrap text": "自动换行",
  Merge: "合并",
  "Merge cells": "合并单元格",
  "Unmerge cells": "取消合并单元格",
  General: "常规",
  Currency: "货币",
  Percent: "百分比",
  Date: "日期",
  Comma: "千位分隔",
  Find: "查找",
  Clear: "清除",
  "New sheet": "新建工作表",
  Table: "表格",
  Picture: "图片",
  Shapes: "形状",
  Rectangle: "矩形",
  Ellipse: "椭圆",
  Chart: "图表",
  Link: "链接",
  Margins: "页边距",
  Normal: "普通",
  Narrow: "窄",
  Orientation: "方向",
  Portrait: "纵向",
  Landscape: "横向",
  Size: "大小",
  Letter: "信纸",
  A4: "A4",
  "Insert function": "插入函数",
  AutoSum: "自动求和",
  Recalculate: "重新计算",
  Filter: "筛选",
  "Turn on filter": "启用筛选",
  "Clear filters": "清除筛选",
  Sort: "排序",
  "Sort ascending": "升序",
  "Sort descending": "降序",
  "Text to columns": "分列",
  Tab: "制表符",
  Semicolon: "分号",
  Space: "空格",
  "Remove duplicates": "删除重复项",
  Spelling: "拼写检查",
  "New comment": "新建批注",
  "Show comments": "显示批注",
  Gridlines: "网格线",
  Headings: "标题",
  "Zoom out": "缩小",
  "Zoom in": "放大",
  "Freeze panes": "冻结窗格",
  "Freeze top row": "冻结首行",
  "Freeze first column": "冻结首列",
  "Unfreeze panes": "取消冻结窗格",
};

const textKeys = Object.fromEntries(
  Object.keys(TEXTS).map((text) => [text, `xlsx.ribbon.text.${text}`]),
);

registerTranslation({
  languageTag: "en",
  $name: "English",
  $dir: "ltr",
  translations: Object.fromEntries(
    Object.keys(TEXTS).map((text) => [`xlsx.ribbon.text.${text}`, text]),
  ),
});
registerTranslation({
  languageTag: "zh-CN",
  $name: "中文（简体）",
  $dir: "ltr",
  translations: Object.fromEntries(
    Object.entries(TEXTS).map(([text, translation]) => [textKeys[text]!, translation]),
  ),
});

function localizeText(text: string): string {
  return textKeys[text] ?? text;
}

function localizeItem(item: RibbonMenuItem): RibbonMenuItem {
  return {
    ...item,
    text: localizeText(item.text),
    preview: item.preview ? { ...item.preview, text: localizeText(item.preview.text) } : undefined,
  };
}

function localizeControl(control: RibbonControlOrLayout): RibbonControlOrLayout {
  if (control.type === "layout") {
    return { ...control, controls: control.controls.map(localizeControl) };
  }
  if (control.type === "separator") return control;
  const localized = { ...control, label: control.label ? localizeText(control.label) : undefined };
  switch (localized.type) {
    case "menu":
    case "split":
    case "gallery":
      return { ...localized, items: localized.items.map(localizeItem) };
    case "combobox":
      return {
        ...localized,
        items: localized.items?.map(localizeItem),
      };
    default:
      return localized;
  }
}

export function localizeWorkbookRibbon(tabs: readonly RibbonTab[]): readonly RibbonTab[] {
  return tabs.map((tab) => ({
    ...tab,
    label: localizeText(tab.label),
    groups: tab.groups.map((group) => ({
      ...group,
      label: localizeText(group.label),
      controls: group.controls.map(localizeControl),
    })),
  }));
}
