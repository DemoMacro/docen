import type { WorkbookOptions, WorksheetOptions } from "@office-open/xlsx";

export function prepareSheetInsertion(workbook: WorkbookOptions, index: number) {
  const worksheets = workbook.worksheets ?? [];
  const definitions = workbook.sheetDefinitions;
  const sheets = [
    ...worksheets,
    ...(workbook.chartsheets ?? []),
    ...(workbook.dialogsheets ?? []),
    ...(workbook.macrosheets ?? []),
  ];
  const names = new Set(
    sheets.map((sheet, position) => (sheet.name ?? `Sheet${position + 1}`).toLowerCase()),
  );
  for (const definition of definitions ?? []) names.add(definition.name.toLowerCase());
  let number = 1;
  while (names.has(`sheet${number}`)) number++;
  const name = `Sheet${number}`;
  const sheet: WorksheetOptions = { name, rows: [{ cells: [] }] };
  if (definitions || sheets.some((item) => item.sheetId !== undefined)) {
    sheet.sheetId =
      1 +
      Math.max(
        sheets.length,
        ...sheets.map((item) => item.sheetId ?? 0),
        ...(definitions ?? []).map((item) => item.sheetId ?? item.tabId ?? 0),
      );
  }
  if (worksheets.some((item) => item.sourcePath)) {
    const paths = new Set(
      worksheets.map(
        (item, position) => item.sourcePath ?? `xl/worksheets/sheet${position + 1}.xml`,
      ),
    );
    let part = worksheets.length + 1;
    while (paths.has(`xl/worksheets/sheet${part}.xml`)) part++;
    sheet.sourcePath = `xl/worksheets/sheet${part}.xml`;
  }
  const nextSheet = worksheets[index];
  const beforeTab = nextSheet
    ? definitions?.findIndex((item) => item.name === nextSheet.name)
    : undefined;
  const tab =
    beforeTab !== undefined && beforeTab >= 0 ? beforeTab : (definitions?.length ?? index);
  return { sheet, tab };
}

export function updateSheetIndices(
  workbook: WorkbookOptions,
  sheet: WorksheetOptions,
  tab: number,
  insert: boolean,
): void {
  const delta = insert ? 1 : -1;
  for (const name of workbook.definedNames ?? []) {
    if (name.localSheetId !== undefined && name.localSheetId >= tab) name.localSheetId += delta;
  }
  if (workbook.sheetDefinitions && sheet.sheetId !== undefined) {
    if (insert)
      workbook.sheetDefinitions.splice(tab, 0, {
        name: sheet.name!,
        sheetId: sheet.sheetId,
        rId: `rId${sheet.sheetId}`,
      });
    else workbook.sheetDefinitions.splice(tab, 1);
  }
}
