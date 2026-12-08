import type { RibbonControlOrLayout, RibbonMenuItem, RibbonTab } from "../ui/addin/types";
import { registerTranslation, t } from "../ui/i18n";

const TEXTS: Readonly<Record<string, string>> = {
  Home: "开始",
  Insert: "插入",
  "Page Layout": "页面布局",
  Formulas: "公式",
  Data: "数据",
  Review: "审阅",
  View: "视图",
  Workbook: "工作簿",
  Open: "打开",
  Save: "保存",
  Undo: "撤销",
  Redo: "重做",
  "Name Box": "名称框",
  "Formula bar": "编辑栏",
  "Enter value or formula": "输入值或公式",
  "Expand formula bar": "展开编辑栏",
  "Collapse formula bar": "折叠编辑栏",
  "Open an XLSX workbook": "打开 XLSX 工作簿",
  "End Mode": "结束模式",
  Worksheet: "工作表",
  "Add worksheet": "添加工作表",
  "Edit up to 100,000 cells at a time.": "每次最多编辑 100,000 个单元格。",
  "Cannot fill a cell with an unsupported formula.": "无法填充含有不支持公式的单元格。",
  "The cut range does not fit at this destination.": "目标位置容纳不下剪切区域。",
  "Cell formatting is disabled on this protected worksheet.":
    "此受保护的工作表不允许设置单元格格式。",
  "Cannot change a locked cell on a protected worksheet.": "无法更改受保护工作表中的锁定单元格。",
  Clipboard: "剪贴板",
  Font: "字体",
  "Increase font size": "增大字号",
  "Decrease font size": "减小字号",
  "Enter a font size from 1 to 409 in half-point increments.":
    "请输入 1 到 409 之间的字号，步长为 0.5 磅。",
  Alignment: "对齐方式",
  Number: "数字",
  Editing: "编辑",
  Cells: "单元格",
  Tables: "表格",
  Illustrations: "插图",
  Charts: "图表",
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
  Delete: "删除",
  "Paste values": "粘贴值",
  "Paste formulas": "粘贴公式",
  Cut: "剪切",
  Copy: "复制",
  Bold: "加粗",
  Italic: "倾斜",
  Underline: "下划线",
  Borders: "边框",
  "Bottom border": "下框线",
  "Top border": "上框线",
  "Left border": "左框线",
  "Right border": "右框线",
  "No border": "无框线",
  "All borders": "所有框线",
  "Outside borders": "外侧框线",
  "Font color": "字体颜色",
  "Fill Color": "填充颜色",
  "Align left": "左对齐",
  Center: "居中",
  "Align right": "右对齐",
  "Vertical alignment": "垂直对齐",
  Top: "顶端对齐",
  Middle: "中部对齐",
  Bottom: "底端对齐",
  "Wrap text": "自动换行",
  "Merge & Center": "合并后居中",
  "Merge cells": "合并单元格",
  "Unmerge cells": "取消合并单元格",
  General: "常规",
  Currency: "货币",
  Percent: "百分比",
  Date: "日期",
  Comma: "千位分隔",
  Find: "查找",
  Clear: "清除",
  Format: "格式",
  "Hide rows": "隐藏行",
  "Unhide rows": "取消隐藏行",
  "Hide columns": "隐藏列",
  "Unhide columns": "取消隐藏列",
  "New sheet": "新建工作表",
  "Cannot insert a sheet while the workbook structure is protected.":
    "工作簿结构受保护，无法插入工作表。",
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
  Hide: "隐藏",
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

const FORMULA_DIALOG_TEXTS: Readonly<Record<string, string>> = {
  "formulaDialog.title": "Insert Function",
  "formulaDialog.search": "Search",
  "formulaDialog.category": "Category",
  "formulaDialog.all": "All functions",
  "formulaDialog.noResults": "No matching functions",
  "formulaDialog.resultCount": "Showing {shown} of {total}",
  "formulaDialog.showMore": "Show more functions",
  "formulaDialog.arguments": "Arguments: {min}–{max}",
  "formulaDialog.external": "May require external data or host support",
  "formulaDialog.insert": "Insert",
  ...Object.fromEntries(
    [
      "cube",
      "database",
      "dateTime",
      "dynamicArray",
      "engineering",
      "financial",
      "information",
      "lambda",
      "logical",
      "lookupReference",
      "math",
      "openFormula",
      "other",
      "statistical",
      "text",
    ].map((category) => [
      `formulaDialog.category.${category}`,
      {
        cube: "Cube",
        database: "Database",
        dateTime: "Date & Time",
        dynamicArray: "Dynamic Array",
        engineering: "Engineering",
        financial: "Financial",
        information: "Information",
        lambda: "Lambda",
        logical: "Logical",
        lookupReference: "Lookup & Reference",
        math: "Math & Trigonometry",
        openFormula: "OpenFormula",
        other: "Other",
        statistical: "Statistical",
        text: "Text",
      }[category]!,
    ]),
  ),
};

const FORMULA_DIALOG_ZH: Readonly<Record<string, string>> = {
  "formulaDialog.title": "插入函数",
  "formulaDialog.search": "搜索",
  "formulaDialog.category": "类别",
  "formulaDialog.all": "全部函数",
  "formulaDialog.noResults": "没有匹配的函数",
  "formulaDialog.resultCount": "显示 {shown} / {total}",
  "formulaDialog.showMore": "显示更多函数",
  "formulaDialog.arguments": "参数：{min}–{max}",
  "formulaDialog.external": "可能需要外部数据或宿主支持",
  "formulaDialog.insert": "插入",
  "formulaDialog.category.cube": "多维数据",
  "formulaDialog.category.database": "数据库",
  "formulaDialog.category.dateTime": "日期和时间",
  "formulaDialog.category.dynamicArray": "动态数组",
  "formulaDialog.category.engineering": "工程",
  "formulaDialog.category.financial": "财务",
  "formulaDialog.category.information": "信息",
  "formulaDialog.category.lambda": "Lambda",
  "formulaDialog.category.logical": "逻辑",
  "formulaDialog.category.lookupReference": "查找和引用",
  "formulaDialog.category.math": "数学和三角",
  "formulaDialog.category.openFormula": "OpenFormula",
  "formulaDialog.category.other": "其他",
  "formulaDialog.category.statistical": "统计",
  "formulaDialog.category.text": "文本",
};

const textKeys = Object.fromEntries(
  Object.keys(TEXTS).map((text) => [text, `xlsx.ribbon.text.${text}`]),
);

registerTranslation({
  languageTag: "en",
  $name: "English",
  $dir: "ltr",
  translations: {
    ...Object.fromEntries(Object.entries(textKeys).map(([text, key]) => [key, text])),
    ...FORMULA_DIALOG_TEXTS,
  },
});
registerTranslation({
  languageTag: "zh-CN",
  $name: "中文（简体）",
  $dir: "ltr",
  translations: Object.fromEntries([
    ...Object.entries(TEXTS).map(([text, translation]) => [textKeys[text]!, translation]),
    ...Object.entries(FORMULA_DIALOG_ZH),
  ]),
});

function localizeText(text: string): string {
  return textKeys[text] ?? text;
}

export function workbookText(text: string, scope: Element): string {
  return t(localizeText(text), scope);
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
