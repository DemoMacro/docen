import { formulaFunctions } from "@office-open/formula";
import { generateWorkbook, parseWorkbook, type WorksheetOptions } from "@office-open/xlsx";
// @vitest-environment happy-dom
import { describe, expect, it, vi } from "vitest";

import DocenWorkbook from "./workbook";
import { workbookRibbonTabs } from "./workbook/ribbon";
import { logicalScrollOffset, physicalScrollOffset } from "./workbook/scroll";

describe("DocenWorkbook", () => {
  it("extends the built-in workbook ribbon through the shared add-in host", () => {
    const editor = new DocenWorkbook();
    const run = vi.fn();
    document.body.append(editor);
    try {
      editor.setContent({ worksheets: [{ name: "Sheet1" }] });
      editor.addAddin({
        id: "sheet-tools",
        ribbon: [
          {
            tab: "home",
            groups: [
              {
                id: "sheet-tools",
                label: "Sheet tools",
                controls: [
                  { type: "button", event: "sheet-tool", label: "Sheet tool", value: "check" },
                ],
              },
            ],
          },
        ],
        commands: { "sheet-tool": run },
      });

      const root = editor.shadowRoot!;
      expect(root.querySelectorAll('docen-ribbon-panel[value="home"]')).toHaveLength(1);
      const panel = root.querySelector('docen-ribbon-panel[value="home"]')!;
      expect(panel.querySelector('[event="auto-sum"]')).toBeTruthy();
      const tool = panel.querySelector('[event="sheet-tool"]')!;
      tool.dispatchEvent(
        new CustomEvent("command", {
          bubbles: true,
          detail: { event: "sheet-tool", value: "check" },
        }),
      );
      expect(run).toHaveBeenCalledExactlyOnceWith(editor, "check");

      root.querySelector("fluent-tablist")?.setAttribute("activeid", "formulas");
      editor.removeAddin("sheet-tools");
      expect(root.querySelector('[event="sheet-tool"]')).toBeNull();
      expect(root.querySelector('[event="auto-sum"]')).toBeTruthy();
      expect(root.querySelector("fluent-tablist")?.getAttribute("activeid")).toBe("formulas");
    } finally {
      editor.remove();
    }
  });

  it("coalesces worksheet scroll rendering to one frame", () => {
    const callbacks: FrameRequestCallback[] = [];
    const requestFrame = vi.fn((callback: FrameRequestCallback) => {
      callbacks.push(callback);
      return callbacks.length;
    });
    vi.stubGlobal("requestAnimationFrame", requestFrame);
    const editor = new DocenWorkbook();
    try {
      document.body.append(editor);
      const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
      const scheduledBeforeScroll = requestFrame.mock.calls.length;
      grid?.dispatchEvent(new Event("scroll"));
      grid?.dispatchEvent(new Event("scroll"));

      expect(requestFrame).toHaveBeenCalledTimes(scheduledBeforeScroll + 1);
      callbacks[0]?.(0);
    } finally {
      editor.remove();
      vi.unstubAllGlobals();
    }
  });

  it("returns focus to the grid after applying or cancelling a name box edit", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      editor.setContent({ worksheets: [{ name: "Sheet1" }] });
      const root = editor.shadowRoot!;
      const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
      const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
      name.focus();
      name.value = "Q450";
      name.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
      expect(root.activeElement).toBe(canvas);
      expect(name.value).toBe("Q450");
      canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
      const input = root.querySelector<HTMLInputElement>('input.editor[data-reference="Q450"]')!;
      expect(root.activeElement).toBe(input);
      input.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
      name.focus();
      name.value = "A1";
      name.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
      expect(root.activeElement).toBe(canvas);
      expect(name.value).toBe("Q450");
    } finally {
      editor.remove();
    }
  });

  it("keeps the active cell editor aligned while scrolling", () => {
    const callbacks: FrameRequestCallback[] = [];
    vi.stubGlobal("requestAnimationFrame", (callback: FrameRequestCallback) => {
      callbacks.push(callback);
      return callbacks.length;
    });
    const editor = new DocenWorkbook();
    try {
      document.body.append(editor);
      editor.setContent({ worksheets: [{ name: "Sheet1" }] });
      const root = editor.shadowRoot!;
      const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
      const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
      Object.defineProperties(grid, {
        clientWidth: { configurable: true, value: 800 },
        clientHeight: { configurable: true, value: 600 },
        scrollTop: { configurable: true, writable: true, value: 0 },
      });
      name.value = "A3";
      name.dispatchEvent(new Event("change", { bubbles: true }));
      root
        .querySelector<HTMLElement>('[data-role="canvas"]')
        ?.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));

      const input = root.querySelector<HTMLInputElement>("input.editor")!;
      const before = Number.parseFloat(input.style.top);
      grid.scrollTop = 20;
      grid.dispatchEvent(new Event("scroll"));
      callbacks.at(-1)?.(0);

      const logicalScroll = logicalScrollOffset(20, 8_000_000, 600, 20_971_540, 600);
      expect(Number.parseFloat(input.style.top)).toBeCloseTo(before - logicalScroll + 20);
    } finally {
      editor.remove();
      vi.unstubAllGlobals();
    }
  });

  it("discards an uncommitted in-cell input when the workbook is remounted", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      editor.setContent({
        worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "saved" }] }] }],
      });
      const root = editor.shadowRoot!;
      function startEdit(): HTMLInputElement {
        root
          .querySelector('[data-role="canvas"]')!
          .dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
        return root.querySelector<HTMLInputElement>("input.editor")!;
      }
      const draft = startEdit();
      draft.value = "abandoned";
      editor.remove();
      document.body.append(editor);

      expect(root.querySelector(".editor")).toBeNull();
      expect(root.querySelector<HTMLTextAreaElement>('[data-role="formula"]')?.value).toBe("saved");
      const next = startEdit();
      expect(next.value).toBe("saved");
      next.value = "updated";
      next.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
      expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]?.value).toBe("updated");
    } finally {
      editor.remove();
    }
  });

  it("keeps the sparse workbook model unchanged while painting blank cells", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "value" }] }] }],
    });

    expect(editor.shadowRoot?.querySelector("docen-workspace docen-title-bar")).toBeTruthy();
    expect(editor.shadowRoot?.querySelector("docen-workspace docen-ribbon")).toBeTruthy();
    expect(editor.shadowRoot?.querySelector("docen-workspace docen-document-area")).toBeTruthy();
    expect(editor.shadowRoot?.querySelector('[slot="header"][part="header"]')).toBeTruthy();
    expect(editor.shadowRoot?.querySelector('[slot="ribbon"][part="ribbon"]')).toBeTruthy();
    expect(
      editor.shadowRoot?.querySelector("docen-document-area [data-role='formula-panel']"),
    ).toBeTruthy();
    expect(editor.shadowRoot?.querySelector("docen-status-bar")).toBeTruthy();
    expect(editor.shadowRoot?.querySelector('[slot="status"][part="status"]')).toBeTruthy();
    expect(editor.shadowRoot?.querySelector('[data-role="canvas"]')).toBeTruthy();
    expect(editor.shadowRoot?.querySelector("table")).toBeNull();

    expect(editor.getContent()).toEqual({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "value" }] }] }],
    });
    editor.remove();
  });

  it("opens a hyperlink cell for editing on double-click", () => {
    const open = vi.spyOn(window, "open").mockReturnValue(null);
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [{ cells: [{ reference: "A1", value: "Open link" }] }],
          hyperlinks: [{ cell: "A1", url: "https://example.com" }],
        },
      ],
    });
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas?.dispatchEvent(new MouseEvent("dblclick", { clientX: 74, clientY: 30 }));

    expect(open).not.toHaveBeenCalled();
    expect(editor.shadowRoot?.querySelector<HTMLInputElement>("input.editor")?.value).toBe(
      "Open link",
    );
    open.mockRestore();
    editor.remove();
  });

  it("opens the workbook context menu without collapsing an in-range selection", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });
    const root = editor.shadowRoot!;
    const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    vi.spyOn(grid, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });
    name.value = "A1:B2";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    const openMenu = vi.fn();
    const closeMenu = vi.fn();
    const menuRoot = root.querySelector("docen-context-menu")!.shadowRoot!;
    const fluentMenu = menuRoot.querySelector("fluent-menu")!;
    const menuList = fluentMenu.querySelector<HTMLElement>("fluent-menu-list")!;
    Object.assign(fluentMenu, { openMenu, closeMenu });
    expect(menuRoot.querySelector("[part='trigger'] slot")?.closest("fluent-menu")).toBeNull();
    canvas.focus();

    const event = new MouseEvent("contextmenu", {
      bubbles: true,
      composed: true,
      cancelable: true,
      clientX: 138,
      clientY: 50,
    });
    canvas.dispatchEvent(event);

    expect(openMenu).toHaveBeenCalledOnce();
    expect(event.defaultPrevented).toBe(true);
    expect(name.value).toBe("A1:B2");
    expect(JSON.parse(root.querySelector("docen-context-menu")!.getAttribute("items")!)).toEqual([
      { text: "Cut", event: "cut" },
      { text: "Copy", event: "copy" },
      { text: "-" },
      { text: "Paste", event: "paste" },
      { text: "-" },
      { text: "Clear", event: "clear-cell" },
    ]);
    menuList.focus();
    menuList.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(closeMenu).toHaveBeenCalledOnce();
    expect(root.activeElement).toBe(canvas);
    editor.remove();
  });

  it("opens the workbook context menu once after reconnecting", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.remove();
    document.body.append(editor);
    const menu = editor.shadowRoot!.querySelector("docen-context-menu")!;
    const openMenu = vi.fn();
    Object.assign(menu.shadowRoot!.querySelector("fluent-menu")!, { openMenu });
    menu.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
    expect(openMenu).toHaveBeenCalledOnce();
    editor.remove();
  });

  it("hides and unhides selected rows through their context menu", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            { rowNumber: 1, cells: [{ reference: "A1", value: "hidden" }] },
            { rowNumber: 2, cells: [{ reference: "A2", value: "visible" }] },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    vi.spyOn(grid, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });
    const fluentMenu = root
      .querySelector("docen-context-menu")
      ?.shadowRoot?.querySelector<HTMLElement>("fluent-menu");
    expect(fluentMenu).toBeTruthy();
    Object.assign(fluentMenu!, { openMenu: vi.fn(), closeMenu: vi.fn() });
    canvas.dispatchEvent(
      new MouseEvent("contextmenu", {
        bubbles: true,
        composed: true,
        cancelable: true,
        button: 2,
        clientX: 20,
        clientY: 30,
      }),
    );
    const menu = root.querySelector("docen-context-menu")!;
    expect(JSON.parse(menu.getAttribute("items")!)).toEqual([
      { text: "Insert", event: "insert-axis" },
      { text: "Delete", event: "delete-axis" },
      { text: "-" },
      { text: "Hide", event: "hide-axis" },
      { text: "Unhide rows", event: "unhide-axis" },
    ]);
    menu.dispatchEvent(
      new CustomEvent("command", { bubbles: true, composed: true, detail: { event: "hide-axis" } }),
    );
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.hidden).toBe(true);

    root.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.hidden).toBeUndefined();
    root.querySelector<HTMLButtonElement>('[data-action="redo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.hidden).toBe(true);

    canvas.dispatchEvent(
      new MouseEvent("contextmenu", {
        bubbles: true,
        composed: true,
        cancelable: true,
        button: 2,
        clientX: 20,
        clientY: 30,
      }),
    );
    menu.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "unhide-axis" },
      }),
    );
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.hidden).toBeUndefined();
    editor.remove();
  });

  it("checks the entire destination before writing protected cells", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      editor.setContent({
        cellXfs: [{}, { protection: { locked: false }, applyProtection: true }],
        worksheets: [
          {
            name: "Sheet1",
            protection: { sheet: true },
            columns: [{ min: 1, max: 1, style: 1 }],
            rows: [
              {
                cells: [
                  { reference: "A1", value: 10 },
                  { reference: "B1", value: 20 },
                ],
              },
            ],
          },
        ],
      });
      const root = editor.shadowRoot!;
      const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
      const formula = root.querySelector<HTMLTextAreaElement>('[data-role="formula"]')!;
      const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
      const select = (reference: string) => {
        name.value = reference;
        name.dispatchEvent(new Event("change", { bubbles: true }));
      };
      const key = (value: string, ctrlKey = false) =>
        canvas.dispatchEvent(new KeyboardEvent("keydown", { key: value, ctrlKey, bubbles: true }));
      select("B1");
      key("F2");
      expect(root.querySelector(".editor")).toBeNull();
      formula.value = "42";
      formula.dispatchEvent(new Event("change", { bubbles: true }));
      select("A1:B1");
      key("Delete");
      key("c", true);
      select("A2");
      key("v", true);
      expect(editor.activeSheet?.rows).toHaveLength(1);
      select("A1");
      formula.value = "30";
      formula.dispatchEvent(new Event("change", { bubbles: true }));
      expect(editor.activeSheet?.rows?.[0]?.cells?.map((cell) => cell.value)).toEqual([30, 20]);
    } finally {
      editor.remove();
    }
  });

  it.each([undefined, true, false])(
    "honors the insertRows lock on a protected sheet (%s)",
    (insertRows) => {
      const editor = new DocenWorkbook();
      document.body.append(editor);
      editor.setContent({
        worksheets: [
          {
            name: "Data",
            protection: { sheet: true, insertRows },
            rows: [{ rowNumber: 1, cells: [{ reference: "A1", value: 1 }] }],
          },
        ],
      });
      editor.shadowRoot!.dispatchEvent(
        new CustomEvent("command", { detail: { event: "axis-structure", value: "insert-rows" } }),
      );
      expect(editor.activeSheet?.rows?.[0]?.cells?.[0]?.reference).toBe(
        insertRows === false ? "A2" : "A1",
      );
      editor.remove();
    },
  );

  it.each(["rows", "columns"] as const)(
    "only deletes protected %s when the entire axis is unlocked",
    (axis) => {
      for (const [unlockAxis, cellLocked, canDelete] of [
        [false, false, false],
        [true, true, false],
        [true, false, true],
      ] as const) {
        const editor = new DocenWorkbook();
        document.body.append(editor);
        editor.setContent({
          cellXfs: [{}, { protection: { locked: false }, applyProtection: true }],
          worksheets: [
            {
              name: "Data",
              protection: { sheet: true, deleteRows: false, deleteColumns: false },
              columns: axis === "columns" && unlockAxis ? [{ min: 1, max: 1, style: 1 }] : [],
              rows: [
                {
                  rowNumber: 1,
                  style: axis === "rows" && unlockAxis ? 1 : undefined,
                  cells: [
                    { reference: "A1", value: 42, style: { protection: { locked: cellLocked } } },
                  ],
                },
              ],
            },
          ],
        });
        editor.shadowRoot!.dispatchEvent(
          new CustomEvent("command", {
            detail: { event: "axis-structure", value: `delete-${axis}` },
          }),
        );
        expect(
          (editor.activeSheet?.rows ?? []).some((row) =>
            row.cells?.some((cell) => cell.value === 42),
          ),
        ).toBe(!canDelete);
        editor.remove();
      }
    },
  );

  it("inserts and deletes selected worksheet rows with formulas and undo history", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            { rowNumber: 1, cells: [{ reference: "A1", value: 1 }] },
            { rowNumber: 2, cells: [{ reference: "A2", formula: "A1+1" }] },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    const ribbon = root.querySelector("docen-ribbon")!;
    name.value = "A2";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    ribbon.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "axis-structure", value: "insert-rows" },
      }),
    );
    expect(
      editor.getContent()?.worksheets?.[0]?.rows?.map((row) => row.cells?.[0]?.reference),
    ).toEqual(["A1", "A3"]);
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells?.[0]?.formula).toBe("A1+1");
    root.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.rows?.map((row) => row.rowNumber)).toEqual([1, 2]);
    root.querySelector<HTMLButtonElement>('[data-action="redo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.rows?.map((row) => row.rowNumber)).toEqual([1, 3]);
    name.value = "A3";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    ribbon.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "axis-structure", value: "delete-rows" },
      }),
    );
    expect(editor.getContent()?.worksheets?.[0]?.rows?.map((row) => row.rowNumber)).toEqual([1]);
    editor.remove();
  });

  it("preserves row, cell, and worksheet identities across structural undo history", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            { rowNumber: 1, cells: [{ reference: "A1", value: 1 }] },
            { rowNumber: 2, cells: [{ reference: "A2", value: 2 }] },
          ],
        },
      ],
    });
    const workbook = editor.workbook!;
    const sheet = workbook.worksheets![0]!;
    const row = sheet.rows![1]!;
    const cell = row.cells![0]!;
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    const ribbon = root.querySelector("docen-ribbon")!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
    const editorInput = root.querySelector<HTMLInputElement>("input.editor")!;
    editorInput.value = "10";
    editorInput.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]?.value).toBe(10);
    const change = (value: string): void => {
      ribbon.dispatchEvent(
        new CustomEvent("command", {
          bubbles: true,
          composed: true,
          detail: { event: "axis-structure", value },
        }),
      );
    };
    name.value = "A2";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    change("insert-rows");
    expect(editor.workbook?.worksheets?.[0]).toBe(sheet);
    root.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.workbook?.worksheets?.[0]).toBe(sheet);
    expect(editor.workbook?.worksheets?.[0]?.rows?.[1]).toBe(row);
    expect(editor.workbook?.worksheets?.[0]?.rows?.[1]?.cells?.[0]).toBe(cell);
    change("insert-rows");
    root.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.workbook?.worksheets?.[0]?.rows?.[1]).toBe(row);
    expect(editor.workbook?.worksheets?.[0]?.rows?.[1]?.cells?.[0]).toBe(cell);
    root.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]?.value).toBe(1);
    editor.remove();
  });

  it("refuses partial edits to array formula ranges", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            { rowNumber: 1, cells: [{ reference: "A1", value: "Header" }] },
            { rowNumber: 2, cells: [{ reference: "A2", value: 1 }] },
            {
              rowNumber: 3,
              cells: [
                {
                  reference: "A3",
                  formula: { type: "array", formula: "ROW(A2:A3)", reference: "A2:A3" },
                },
              ],
            },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    const ribbon = root.querySelector("docen-ribbon")!;
    name.value = "A3";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    ribbon.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "axis-structure", value: "delete-rows" },
      }),
    );
    expect(editor.getContent()?.worksheets?.[0]?.rows?.map((row) => row.rowNumber)).toEqual([
      1, 2, 3,
    ]);
    editor.remove();
  });

  it("hides a selected column without losing its neighboring column definitions", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          columns: [{ min: 1, max: 4, width: 12 }],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    vi.spyOn(grid, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });
    const fluentMenu = root
      .querySelector("docen-context-menu")
      ?.shadowRoot?.querySelector<HTMLElement>("fluent-menu");
    expect(fluentMenu).toBeTruthy();
    Object.assign(fluentMenu!, { openMenu: vi.fn(), closeMenu: vi.fn() });
    canvas.dispatchEvent(
      new MouseEvent("contextmenu", {
        bubbles: true,
        composed: true,
        cancelable: true,
        button: 2,
        clientX: 145,
        clientY: 10,
      }),
    );
    root.querySelector("docen-context-menu")?.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "hide-axis" },
      }),
    );

    expect(editor.getContent()?.worksheets?.[0]?.columns).toEqual([
      { min: 1, max: 1, width: 12 },
      { min: 2, max: 2, width: 12, hidden: true },
      { min: 3, max: 4, width: 12 },
    ]);
    editor.remove();
  });

  it("preserves a secondary range when right-clicking one of its cells", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });
    const root = editor.shadowRoot!;
    const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    vi.spyOn(grid, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });
    name.value = "A1:B2,D4";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    const fluentMenu = root
      .querySelector("docen-context-menu")
      ?.shadowRoot?.querySelector<HTMLElement>("fluent-menu");
    expect(fluentMenu).toBeTruthy();
    Object.assign(fluentMenu!, { openMenu: vi.fn() });

    canvas.dispatchEvent(
      new MouseEvent("contextmenu", {
        bubbles: true,
        composed: true,
        cancelable: true,
        clientX: 266,
        clientY: 90,
      }),
    );

    expect(name.value).toBe("A1:B2,D4");
    editor.remove();
  });

  it("follows worksheet hyperlinks with Ctrl+click", () => {
    const open = vi.spyOn(window, "open").mockReturnValue(null);
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [{ cells: [{ reference: "A1", value: "Open link" }] }],
          hyperlinks: [{ cell: "A1", url: "https://example.com" }],
        },
      ],
    });
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas?.dispatchEvent(
      new MouseEvent("pointerdown", {
        button: 0,
        clientX: 74,
        clientY: 30,
        ctrlKey: true,
        bubbles: true,
      }),
    );

    expect(open).toHaveBeenCalledWith("https://example.com/", "_blank", "noopener,noreferrer");
    open.mockRestore();
    editor.remove();
  });

  it("navigates to internal worksheet hyperlink locations", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [{ cells: [{ reference: "A1", value: "Go to cell" }] }],
          hyperlinks: [{ cell: "A1", location: "'Sheet 2'!B3" }],
        },
        { name: "Sheet 2", rows: [{ cells: [{ reference: "B3", value: "Target" }] }] },
      ],
    });
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas?.dispatchEvent(
      new MouseEvent("pointerdown", {
        button: 0,
        clientX: 74,
        clientY: 30,
        ctrlKey: true,
        bubbles: true,
      }),
    );

    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe(
      "B3",
    );
    expect(editor.getContent()?.worksheets?.[1]?.name).toBe("Sheet 2");
    editor.remove();
  });

  it("finds and replaces sparse worksheet values with one undo step", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", value: "cat cat" },
                { reference: "C1", value: "Cat" },
              ],
            },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const send = (action: string, find: string, replace: string, caseSensitive = false): void => {
      root.dispatchEvent(
        new CustomEvent("find-replace:action", {
          detail: { action, find, replace, caseSensitive, wholeWord: false, wildcard: false },
        }),
      );
    };

    send("find-next", "cat", "");
    expect(root.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe("C1");
    send("replace-all", "cat", "dog");
    expect(
      editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.map((cell) => cell.value),
    ).toEqual(["dog dog", "dog"]);

    root.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(
      editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.map((cell) => cell.value),
    ).toEqual(["cat cat", "Cat"]);
    root.querySelector<HTMLButtonElement>('[data-action="redo"]')?.click();
    expect(
      editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.map((cell) => cell.value),
    ).toEqual(["dog dog", "dog"]);
    editor.remove();
  });

  it("adds worksheet hyperlinks and undoes both link and display text", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Data" }] });

    editor.shadowRoot?.dispatchEvent(
      new CustomEvent("link:ok", {
        detail: { text: "Open site", href: "https://example.com" },
      }),
    );
    expect(editor.getContent()?.worksheets?.[0]).toMatchObject({
      rows: [{ cells: [{ reference: "A1", value: "Open site" }] }],
      hyperlinks: [{ cell: "A1", url: "https://example.com", display: "Open site" }],
    });

    editor.shadowRoot?.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]).toEqual({ name: "Data" });
    editor.shadowRoot?.querySelector<HTMLButtonElement>('[data-action="redo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.hyperlinks?.[0]?.url).toBe("https://example.com");
    editor.remove();
  });

  it("removes duplicate worksheet rows and shifts relative formulas", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", value: "Name" },
                { reference: "B1", value: "Total" },
              ],
            },
            {
              cells: [
                { reference: "A2", value: "Alice" },
                { reference: "B2", formula: "SUM(1,2)", value: 3 },
              ],
            },
            {
              cells: [
                { reference: "A3", value: "Alice" },
                { reference: "B3", formula: "SUM(1,2)", value: 3 },
              ],
            },
            {
              cells: [
                { reference: "A4", value: "Bob" },
                { reference: "B4", formula: "B3+1", value: 4 },
              ],
            },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    name.value = "A1";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    root.dispatchEvent(new CustomEvent("command", { detail: { event: "remove-duplicates" } }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells).toEqual([
      { reference: "A2", value: "Alice" },
      { reference: "B2", formula: "SUM(1,2)", value: 3 },
    ]);
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[2]?.cells).toEqual([
      { reference: "A3", value: "Bob" },
      { reference: "B3", formula: "B2+1", value: 4 },
    ]);

    root.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.rows).toHaveLength(4);
    root.querySelector<HTMLButtonElement>('[data-action="redo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[2]?.cells?.[0]?.value).toBe("Bob");
    editor.remove();
  });

  it("shrinks a matching table and filter range after removing duplicates", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          autoFilter: "A1:B4",
          rows: [
            {
              cells: [
                { reference: "A1", value: "Name" },
                { reference: "B1", value: "Value" },
              ],
            },
            {
              cells: [
                { reference: "A2", value: "Alice" },
                { reference: "B2", value: 1 },
              ],
            },
            {
              cells: [
                { reference: "A3", value: "Alice" },
                { reference: "B3", value: 1 },
              ],
            },
            {
              cells: [
                { reference: "A4", value: "Bob" },
                { reference: "B4", value: 2 },
              ],
            },
          ],
          tables: [
            {
              id: 1,
              name: "DataTable",
              displayName: "DataTable",
              ref: "A1:B4",
              headerRowCount: 1,
              columns: [
                { id: 1, name: "Name" },
                { id: 2, name: "Value" },
              ],
            },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    name.value = "A1";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    root.dispatchEvent(new CustomEvent("command", { detail: { event: "remove-duplicates" } }));

    expect(editor.getContent()?.worksheets?.[0]).toMatchObject({
      autoFilter: "A1:B3",
      tables: [{ ref: "A1:B3" }],
    });
    editor.remove();
  });

  it("splits delimited worksheet cells with quoted fields and supports undo", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            { cells: [{ reference: "A1", value: "Name,Department,Count" }] },
            { cells: [{ reference: "A2", value: 'Alice,"Customer Success",10' }] },
            { cells: [{ reference: "A3", value: "Bob,Support,20" }] },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    name.value = "A1:A3";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    root.dispatchEvent(
      new CustomEvent("command", { detail: { event: "text-to-columns", value: "comma" } }),
    );

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells).toEqual([
      { reference: "A1", value: "Name" },
      { reference: "B1", value: "Department" },
      { reference: "C1", value: "Count" },
    ]);
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells).toEqual([
      { reference: "A2", value: "Alice" },
      { reference: "B2", value: "Customer Success" },
      { reference: "C2", value: 10 },
    ]);
    root.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells).toEqual([
      { reference: "A1", value: "Name,Department,Count" },
    ]);
    editor.remove();
  });

  it("writes worksheet page layout settings and includes them in history", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Print",
          pageSetup: { pageSetupPresent: true, scale: 80 },
          pageMargins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75 },
        },
      ],
    });
    const root = editor.shadowRoot!;
    const send = (event: string, value: string): void => {
      root.dispatchEvent(new CustomEvent("command", { detail: { event, value } }));
    };

    send("page-margins", "narrow");
    send("page-orientation", "landscape");
    send("page-size", "a4");
    expect(editor.getContent()?.worksheets?.[0]).toMatchObject({
      pageMargins: { left: 0.25, right: 0.25, top: 0.75, bottom: 0.75 },
      pageSetup: { pageSetupPresent: true, orientation: "landscape", paperSize: 9, scale: 80 },
    });

    root.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.pageSetup?.paperSize).toBeUndefined();
    root.querySelector<HTMLButtonElement>('[data-action="redo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.pageSetup?.paperSize).toBe(9);
    editor.remove();
  });

  it("freezes the selected panes and supports preset rows, columns, undo, and unfreeze", async () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Data" }] });
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    name.value = "C4";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    const send = (value: string): void => {
      root.dispatchEvent(new CustomEvent("command", { detail: { event: "freeze-panes", value } }));
    };

    send("freeze");
    expect(editor.getContent()?.worksheets?.[0]?.freezePanes).toMatchObject({
      row: 3,
      col: 2,
      topLeftCell: "C4",
      activePane: "bottomRight",
      state: "frozen",
    });
    const output = await generateWorkbook(editor.getContent()!);
    const reopened = await parseWorkbook(output);
    expect(reopened.worksheets?.[0]?.freezePanes).toMatchObject({
      row: 3,
      col: 2,
      topLeftCell: "C4",
      activePane: "bottomRight",
      state: "frozen",
    });
    send("top-row");
    expect(editor.getContent()?.worksheets?.[0]?.freezePanes).toMatchObject({
      row: 1,
      topLeftCell: "A2",
      activePane: "bottomLeft",
    });
    send("first-column");
    expect(editor.getContent()?.worksheets?.[0]?.freezePanes).toMatchObject({
      col: 1,
      topLeftCell: "B1",
      activePane: "topRight",
    });
    send("unfreeze");
    expect(editor.getContent()?.worksheets?.[0]?.freezePanes).toBeUndefined();

    root.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.freezePanes?.col).toBe(1);
    editor.remove();
  });

  it("restores and saves each worksheet's scroll origin independently of the freeze boundary", async () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      await editor.openXLSX(
        await generateWorkbook({
          worksheets: [
            {
              name: "Frozen",
              freezePanes: { row: 2, col: 2, topLeftCell: "H16", state: "frozen" },
            },
            { name: "Scrolled", sheetView: { topLeftCell: "D10", zoomScale: 200 } },
            { name: "Start" },
          ],
        }),
      );
      const root = editor.shadowRoot!;
      const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
      const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
      const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
      const select = (index: number): void => {
        root.querySelector<HTMLButtonElement>(`[data-sheet="${index}"]`)!.click();
      };
      const click = (clientX: number, clientY: number): void => {
        canvas.dispatchEvent(new MouseEvent("pointerdown", { clientX, clientY }));
      };

      click(74, 30);
      expect(name.value).toBe("A1");
      click(230, 75);
      expect(name.value).toBe("H16");
      const frozenScroll = grid.scrollTop;
      grid.scrollTop += 100;
      click(230, 75);
      const scrolledReference = name.value;
      expect(scrolledReference).not.toBe("H16");

      select(1);
      click(140, 52);
      expect(name.value).toBe("D10");
      expect(editor.getZoom()).toBe(200);
      select(2);
      expect(grid.scrollTop).toBe(0);
      expect(grid.scrollLeft).toBe(0);
      select(0);
      expect(grid.scrollTop).toBeGreaterThan(frozenScroll);
      click(230, 75);
      expect(name.value).toBe(scrolledReference);

      const reopened = await parseWorkbook(await editor.saveXLSX());
      expect(reopened.worksheets?.[0]?.freezePanes).toMatchObject({
        row: 2,
        col: 2,
        topLeftCell: scrolledReference,
      });
      expect(reopened.worksheets?.[1]?.sheetView?.topLeftCell).toBe("D10");
      expect(reopened.worksheets?.[2]?.sheetView?.topLeftCell).toBeUndefined();

      root.dispatchEvent(
        new CustomEvent("command", { detail: { event: "freeze-panes", value: "unfreeze" } }),
      );
      expect(grid.scrollTop).toBe(0);
      expect(grid.scrollLeft).toBe(0);
      root.querySelector<HTMLButtonElement>('[data-action="undo"]')!.click();
      canvas.focus();
      click(230, 75);
      expect(name.value).toBe(scrolledReference);
      root.querySelector<HTMLButtonElement>('[data-action="redo"]')!.click();
      canvas.focus();
      canvas.blur();
      const unfrozen = await parseWorkbook(await editor.saveXLSX());
      expect(unfrozen.worksheets?.[0]?.freezePanes).toBeUndefined();
      expect(grid.scrollTop).toBe(0);
      expect(grid.scrollLeft).toBe(0);
    } finally {
      editor.remove();
    }
  });

  it("restores and saves the active cell and disjoint ranges of the active pane", async () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    const root = editor.shadowRoot!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    const formula = root.querySelector<HTMLInputElement>('[data-role="formula"]')!;
    try {
      const frozenSelection = [
        { pane: "topLeft" as const, activeCell: "A1", sqref: "A1" },
        { pane: "bottomRight" as const, activeCell: "H7", activeCellId: 1, sqref: "D4:E5 G6:I8" },
      ];
      await editor.openXLSX(
        await generateWorkbook({
          worksheets: [
            {
              name: "Frozen",
              freezePanes: { row: 2, col: 2, state: "frozen", activePane: "bottomRight" },
              selection: frozenSelection,
              rows: [{ rowNumber: 7, cells: [{ reference: "H7", value: "active" }] }],
            },
            { name: "Other", selection: [{ activeCell: "C4", sqref: "B2:D5" }] },
          ],
        }),
      );
      expect(name.value).toBe("G6:I8,D4:E5");
      expect(formula.value).toBe("active");
      expect(editor.getContent()?.worksheets?.[0]?.selection).toEqual(frozenSelection);

      canvas.focus();
      canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "Tab", bubbles: true }));
      root.querySelector<HTMLButtonElement>('[data-sheet="1"]')!.click();
      expect(name.value).toBe("B2:D5");
      name.value = "D5,E6:F7";
      name.dispatchEvent(new Event("change", { bubbles: true }));
      canvas.focus();
      root.querySelector<HTMLButtonElement>('[data-sheet="0"]')!.click();
      expect(name.value).toBe("G6:I8,D4:E5");

      const output = await editor.saveXLSX();
      const reopened = await parseWorkbook(output);
      expect(reopened.worksheets?.[0]?.selection).toEqual([
        frozenSelection[0],
        { pane: "bottomRight", activeCell: "I7", sqref: "G6:I8 D4:E5" },
      ]);
      expect(reopened.worksheets?.[1]?.selection).toEqual([
        { activeCell: "D5", sqref: "D5 E6:F7" },
      ]);
      await editor.openXLSX(output);
      expect(name.value).toBe("G6:I8,D4:E5");
      expect(formula.value).toBe("");

      root.dispatchEvent(
        new CustomEvent("command", { detail: { event: "freeze-panes", value: "unfreeze" } }),
      );
      const unfrozen = await parseWorkbook(await editor.saveXLSX());
      expect(unfrozen.worksheets?.[0]?.selection).toEqual([
        { activeCell: "I7", sqref: "G6:I8 D4:E5" },
      ]);
    } finally {
      canvas.focus();
      canvas.blur();
      editor.remove();
    }
  });

  it("inserts an XLSX table from the selected data range and preserves it on round-trip", async () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", value: "Name" },
                { reference: "B1", value: "Score" },
              ],
            },
            {
              rowNumber: 2,
              cells: [
                { reference: "A2", value: "Ada" },
                { reference: "B2", value: 10 },
              ],
            },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    root.dispatchEvent(new CustomEvent("command", { detail: { event: "insert-table" } }));
    expect(editor.getContent()?.worksheets?.[0]?.tables).toMatchObject([
      {
        id: 1,
        name: "Table1",
        displayName: "Table1",
        ref: "A1:B2",
        autoFilter: "A1:B2",
        columns: [
          { id: 1, name: "Name" },
          { id: 2, name: "Score" },
        ],
      },
    ]);
    const output = await generateWorkbook(editor.getContent()!);
    const reopened = await parseWorkbook(output);
    expect(reopened.worksheets?.[0]?.tables?.[0]).toMatchObject({
      name: "Table1",
      ref: "A1:B2",
      autoFilter: "A1:B2",
    });
    root.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.tables).toBeUndefined();
    editor.remove();
  });

  it("filters worksheet values with canonical autoFilter and supports undo", async () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", value: "Name" },
                { reference: "B1", value: "Score" },
              ],
            },
            {
              rowNumber: 2,
              cells: [
                { reference: "A2", value: "Ada" },
                { reference: "B2", value: 10 },
              ],
            },
            {
              rowNumber: 3,
              cells: [
                { reference: "A3", value: "Lin" },
                { reference: "B3", value: 20 },
              ],
            },
            {
              rowNumber: 4,
              cells: [
                { reference: "A4", value: "Ada" },
                { reference: "B4", value: 30 },
              ],
            },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const send = (value: string): void => {
      root.dispatchEvent(new CustomEvent("command", { detail: { event: "filter", value } }));
    };
    send("toggle");
    expect(editor.getContent()?.worksheets?.[0]?.autoFilter).toEqual({ ref: "A1:B4" });
    send(`value:${encodeURIComponent("Lin")}`);
    expect(editor.getContent()?.worksheets?.[0]?.autoFilter).toMatchObject({
      ref: "A1:B4",
      columns: [{ colId: 0, filters: { values: ["Ada"] } }],
    });
    const output = await generateWorkbook(editor.getContent()!);
    const reopened = await parseWorkbook(output);
    expect(reopened.worksheets?.[0]?.autoFilter).toMatchObject({
      ref: "A1:B4",
      columns: [{ colId: 0, filters: { values: ["Ada"] } }],
    });
    root.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.autoFilter).toEqual({ ref: "A1:B4" });
    root.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.autoFilter).toBeUndefined();
    editor.remove();
  });

  it("inserts a selected picture and preserves it through XLSX round-trip", async () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });
    const root = editor.shadowRoot!;
    const input = root.querySelector<HTMLInputElement>('[data-role="image-file"]')!;
    const file = new File([new Uint8Array([137, 80, 78, 71])], "logo.png", {
      type: "image/png",
    });
    Object.defineProperty(input, "files", { configurable: true, value: [file] });
    input.dispatchEvent(new Event("change", { bubbles: true }));

    await vi.waitFor(() => {
      expect(editor.getContent()?.worksheets?.[0]?.images).toHaveLength(1);
    });
    expect(editor.getContent()?.worksheets?.[0]?.images?.[0]).toMatchObject({
      col: 1,
      row: 1,
      toCol: 4,
      toRow: 8,
      name: "logo.png",
      type: "png",
    });

    const output = await generateWorkbook(editor.getContent()!);
    const reopened = await parseWorkbook(output);
    expect(reopened.worksheets?.[0]?.images?.[0]).toMatchObject({
      col: 1,
      row: 1,
      toCol: 4,
      toRow: 8,
      type: "png",
    });
    root.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.images).toBeUndefined();
    root.querySelector<HTMLButtonElement>('[data-action="redo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.images).toHaveLength(1);
    editor.remove();
  });

  it("inserts a shape through the ribbon and preserves it through XLSX round-trip", async () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });
    editor.shadowRoot?.querySelector("docen-ribbon")?.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "insert-shape", value: "ellipse" },
      }),
    );

    const shape = editor.getContent()?.worksheets?.[0]?.shapes?.[0];
    expect(shape).toMatchObject({
      col: 1,
      row: 1,
      toCol: 4,
      toRow: 6,
      name: "Oval",
      properties: { geometry: "ellipse" },
    });
    const reopened = await parseWorkbook(await generateWorkbook(editor.getContent()!));
    expect(reopened.worksheets?.[0]?.shapes?.[0]).toMatchObject({
      col: 1,
      row: 1,
      toCol: 4,
      toRow: 6,
      properties: { geometry: { preset: "ellipse" } },
    });
    editor.shadowRoot?.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.shapes).toBeUndefined();
    editor.remove();
  });

  it("inserts a chart from the selected range and preserves its data", async () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            {
              cells: [
                { reference: "A1", value: "Month" },
                { reference: "B1", value: "Sales" },
              ],
            },
            {
              rowNumber: 2,
              cells: [
                { reference: "A2", value: "Jan" },
                { reference: "B2", value: 10 },
              ],
            },
            {
              rowNumber: 3,
              cells: [
                { reference: "A3", value: "Feb" },
                { reference: "B3", value: 20 },
              ],
            },
          ],
        },
      ],
    });
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "A1:B3";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    editor.shadowRoot?.querySelector("docen-ribbon")?.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "insert-chart" },
      }),
    );

    expect(editor.getContent()?.worksheets?.[0]?.charts?.[0]).toMatchObject({
      type: "column",
      categories: ["Jan", "Feb"],
      series: [{ name: "Sales", values: [10, 20] }],
    });
    const reopened = await parseWorkbook(await generateWorkbook(editor.getContent()!));
    expect(reopened.worksheets?.[0]?.charts?.[0]).toMatchObject({
      type: "column",
      categories: ["Jan", "Feb"],
      series: [{ name: "Sales", values: [10, 20] }],
    });
    editor.shadowRoot?.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.charts).toBeUndefined();
    editor.remove();
  });

  it("inserts functions into the cell editor", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            { cells: [{ reference: "A1", value: "Amount" }] },
            { rowNumber: 2, cells: [{ reference: "A2", value: 10 }] },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    root.dispatchEvent(
      new CustomEvent("command", { detail: { event: "insert-function", value: "sum" } }),
    );
    expect(root.querySelector<HTMLInputElement>('[data-role="canvas"] input.editor')?.value).toBe(
      "=SUM(",
    );
    root
      .querySelector<HTMLInputElement>('[data-role="canvas"] input.editor')
      ?.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    editor.remove();
  });

  it("opens the function picker backed by the formula catalog", () => {
    const controls = workbookRibbonTabs()
      .flatMap((tab) => tab.groups)
      .flatMap((group) => group.controls)
      .flatMap((control) => (control.type === "layout" ? control.controls : [control]));
    const insertFunction = controls.find(
      (control): control is Extract<typeof control, { type: "button" }> =>
        control.type === "button" && control.event === "open-formula-dialog",
    );
    expect(insertFunction).toMatchObject({ type: "button", event: "open-formula-dialog" });
    expect(formulaFunctions.length).toBeGreaterThan(600);
  });

  it("saves the workbook ribbon's selected theme fill and custom font color", async () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Colors", rows: [{ cells: [{ reference: "A1", value: 1 }] }] }],
    });
    const root = editor.shadowRoot!;
    root.dispatchEvent(
      new CustomEvent("command", {
        detail: { event: "cell-fill", value: { themeColor: "accent1", val: "4472C4" } },
      }),
    );
    root.dispatchEvent(
      new CustomEvent("command", { detail: { event: "font-color", value: "112233" } }),
    );
    const reopened = await parseWorkbook(await generateWorkbook(editor.getContent()!));
    expect(reopened.fills).toContainEqual(
      expect.objectContaining({ foregroundColor: { rgb: "FF4472C4" } }),
    );
    expect(reopened.fonts).toContainEqual(expect.objectContaining({ color: { rgb: "FF112233" } }));
    editor.remove();
  });

  it("sorts selected worksheet rows while moving formulas with their rows", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", value: "Name" },
                { reference: "B1", value: "Score" },
              ],
            },
            {
              rowNumber: 2,
              cells: [
                { reference: "A2", value: "Bob" },
                { reference: "B2", value: 2 },
                { reference: "C2", formula: "A2" },
              ],
            },
            {
              rowNumber: 3,
              cells: [
                { reference: "A3", value: "Ada" },
                { reference: "B3", value: 1 },
                { reference: "C3", formula: "A3" },
              ],
            },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    name.value = "B2:B3";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    root.dispatchEvent(
      new CustomEvent("command", { detail: { event: "sort", value: "ascending" } }),
    );
    const rows = editor.getContent()?.worksheets?.[0]?.rows ?? [];
    expect(rows.find((row) => row.rowNumber === 2)?.cells).toMatchObject([
      { reference: "A2", value: "Ada" },
      { reference: "B2", value: 1 },
      { reference: "C2", formula: "A2", value: "Ada" },
    ]);
    expect(editor.getContent()?.worksheets?.[0]?.sortState).toMatchObject({
      ref: "A1:C3",
      conditions: [{ ref: "B2:B3", descending: false }],
    });
    root.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells?.[0]?.value).toBe("Bob");
    editor.remove();
  });

  it("keeps blank cells after values in ascending and descending sorts", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", value: "Name" },
                { reference: "B1", value: "Score" },
              ],
            },
            {
              rowNumber: 2,
              cells: [
                { reference: "A2", value: "Bob" },
                { reference: "B2", value: 2 },
              ],
            },
            { rowNumber: 3, cells: [{ reference: "A3", value: "No score" }] },
            {
              rowNumber: 4,
              cells: [
                { reference: "A4", value: "Ada" },
                { reference: "B4", value: 1 },
              ],
            },
          ],
          hyperlinks: [{ cell: "A2", url: "https://example.com/bob" }],
          comments: [
            {
              cell: "A2",
              author: "Author",
              text: "Bob's note",
              anchor: {
                from: { col: 0, row: 1 },
                to: { col: 2, row: 3 },
              },
            },
          ],
          images: [
            {
              type: "png",
              data: "AA==",
              col: 1,
              row: 2,
              anchorType: "twoCell",
              toCol: 1,
              toRow: 4,
            },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    name.value = "B2";
    name.dispatchEvent(new Event("change", { bubbles: true }));

    for (const [direction, expected] of [
      ["ascending", ["Ada", "Bob", "No score"]],
      ["descending", ["Bob", "Ada", "No score"]],
    ] as const) {
      root.dispatchEvent(
        new CustomEvent("command", { detail: { event: "sort", value: direction } }),
      );
      const rows = editor.getContent()?.worksheets?.[0]?.rows ?? [];
      expect(
        [2, 3, 4].map(
          (rowNumber) =>
            rows
              .find((row) => row.rowNumber === rowNumber)
              ?.cells?.find((cell) => cell.reference === `A${rowNumber}`)?.value,
        ),
      ).toEqual(expected);
      const sheet = editor.getContent()?.worksheets?.[0];
      const bobRow = direction === "ascending" ? 3 : 2;
      expect(sheet?.hyperlinks?.[0]?.cell).toBe(`A${bobRow}`);
      expect(sheet?.comments?.[0]?.cell).toBe(`A${bobRow}`);
      expect(sheet?.comments?.[0]?.anchor?.from.row).toBe(bobRow - 1);
      expect(sheet?.comments?.[0]?.anchor?.to.row).toBe(bobRow + 1);
      expect(sheet?.images?.[0]?.row, direction).toBe(bobRow);
      expect(sheet?.images?.[0]?.toRow, direction).toBe(bobRow + 2);
    }

    editor.remove();
  });

  it("keeps the drawing viewport bounded for cells at the sheet limits", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [{ rowNumber: 1_048_576, cells: [{ reference: "XFD1048576", value: "edge" }] }],
        },
      ],
    });

    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const viewport = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas-viewport"]');
    expect(Number.parseFloat(canvas?.style.width ?? "0")).toBeLessThanOrEqual(8_000_000);
    expect(Number.parseFloat(canvas?.style.height ?? "0")).toBeLessThanOrEqual(8_000_000);
    expect(viewport?.style.width).toBe("800px");
    expect(viewport?.style.height).toBe("600px");
    canvas?.dispatchEvent(
      new KeyboardEvent("keydown", { key: "End", ctrlKey: true, bubbles: true }),
    );
    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe(
      "XFD1048576",
    );
    editor.remove();
  });

  it("moves Ctrl+End to the last used cell instead of the sheet limit", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "B3", value: "used" }] }] }],
    });
    editor.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.dispatchEvent(new KeyboardEvent("keydown", { key: "End", ctrlKey: true, bubbles: true }));
    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe(
      "B3",
    );
    editor.remove();
  });

  it("keeps the active cell in view without recentering every move", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "used" }] }] }],
    });
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    Object.defineProperties(grid!, {
      clientWidth: { configurable: true, value: 800 },
      clientHeight: { configurable: true, value: 600 },
      scrollLeft: { configurable: true, writable: true, value: 0 },
      scrollTop: { configurable: true, writable: true, value: 0 },
    });
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
    const firstScrollTop = grid?.scrollTop ?? 0;
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
    expect(grid?.scrollTop).toBe(firstScrollTop);
    editor.remove();
  });

  it("returns to the active cell with Ctrl+Backspace and keeps the selection", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Data" }] });
    const root = editor.shadowRoot!;
    const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    Object.defineProperties(grid, {
      clientWidth: { configurable: true, value: 800 },
      clientHeight: { configurable: true, value: 600 },
      scrollLeft: { configurable: true, writable: true, value: 0 },
      scrollTop: { configurable: true, writable: true, value: 0 },
    });
    name.value = "A1:B3,D5";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    grid.scrollTop = 3000;
    grid.scrollLeft = 3000;

    const back = new KeyboardEvent("keydown", {
      key: "Backspace",
      ctrlKey: true,
      bubbles: true,
      cancelable: true,
    });
    canvas.dispatchEvent(back);

    expect(back.defaultPrevented).toBe(true);
    expect(name.value).toBe("A1:B3,D5");
    expect(grid.scrollTop).toBe(0);
    expect(grid.scrollLeft).toBe(0);
    editor.remove();
  });

  it("selects rows, columns, and the worksheet with Excel shortcuts", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });
    const root = editor.shadowRoot!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    name.value = "C5";
    name.dispatchEvent(new Event("change", { bubbles: true }));

    canvas.dispatchEvent(new KeyboardEvent("keydown", { key: " ", ctrlKey: true, bubbles: true }));
    expect(name.value).toBe("C1:C1048576");

    canvas.dispatchEvent(new KeyboardEvent("keydown", { key: " ", shiftKey: true, bubbles: true }));
    expect(name.value).toBe("A5:XFD5");

    canvas.dispatchEvent(
      new KeyboardEvent("keydown", { key: " ", ctrlKey: true, shiftKey: true, bubbles: true }),
    );
    expect(name.value).toBe("A1:XFD1048576");
    editor.remove();
  });

  it("switches sheets by keyboard and restores each sheet selection", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "First" }, { name: "Second" }] });
    const root = editor.shadowRoot!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    name.value = "B4";
    name.dispatchEvent(new Event("change", { bubbles: true }));

    canvas.dispatchEvent(
      new KeyboardEvent("keydown", { key: "PageDown", ctrlKey: true, bubbles: true }),
    );
    expect(name.value).toBe("A1");
    name.value = "D6";
    name.dispatchEvent(new Event("change", { bubbles: true }));

    canvas.dispatchEvent(
      new KeyboardEvent("keydown", { key: "PageUp", ctrlKey: true, bubbles: true }),
    );
    expect(name.value).toBe("B4");
    canvas.dispatchEvent(
      new KeyboardEvent("keydown", { key: "PageDown", ctrlKey: true, bubbles: true }),
    );
    expect(name.value).toBe("D6");
    editor.remove();
  });

  it("resizes columns and rows from their headers and supports undo", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "cell" }] }] }],
    });
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas?.dispatchEvent(new MouseEvent("pointerdown", { clientX: 122, clientY: 10 }));
    canvas?.dispatchEvent(new MouseEvent("pointermove", { clientX: 162, clientY: 10 }));
    canvas?.dispatchEvent(new MouseEvent("pointerup", { clientX: 162, clientY: 10 }));
    expect(editor.getContent()?.worksheets?.[0]?.columns?.[0]).toMatchObject({
      min: 1,
      max: 1,
      customWidth: true,
    });
    expect(editor.getContent()?.worksheets?.[0]?.columns?.[0]?.width).toBeCloseTo(14.36, 2);

    canvas?.dispatchEvent(new MouseEvent("pointerdown", { clientX: 20, clientY: 39 }));
    canvas?.dispatchEvent(new MouseEvent("pointermove", { clientX: 20, clientY: 59 }));
    canvas?.dispatchEvent(new MouseEvent("pointerup", { clientX: 20, clientY: 59 }));
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.height).toBeCloseTo(30, 2);

    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.height).toBeUndefined();
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.columns).toBeUndefined();
    editor.remove();
  });

  it("auto-fits a column when its header boundary is double-clicked", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [{ cells: [{ reference: "A1", value: "A deliberately wide value" }] }],
        },
      ],
    });
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas?.dispatchEvent(new MouseEvent("dblclick", { clientX: 122, clientY: 10 }));

    expect(editor.getContent()?.worksheets?.[0]?.columns?.[0]).toMatchObject({
      min: 1,
      max: 1,
      customWidth: true,
    });
    expect(editor.getContent()?.worksheets?.[0]?.columns?.[0]?.width).toBeGreaterThan(20);
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.columns).toBeUndefined();
    editor.remove();
  });

  it("auto-fits row height to explicit wrapped lines", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            {
              cells: [{ reference: "A1", value: "a\nb", style: { alignment: { wrapText: true } } }],
            },
          ],
        },
      ],
    });
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');

    canvas?.dispatchEvent(new MouseEvent("dblclick", { clientX: 20, clientY: 39 }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.height).toBeGreaterThan(25);
    editor.remove();
  });

  it("keeps frozen rows and columns fixed and hit-testable while scrolling", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          freezePanes: { row: 2, col: 2, state: "frozen" },
          rows: [
            { rowNumber: 1, cells: [{ reference: "A1", value: "frozen" }] },
            { rowNumber: 16, cells: [{ reference: "H16", value: "scrolling" }] },
          ],
        },
      ],
    });

    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const nameBox = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    expect(Number.parseFloat(canvas?.style.width ?? "0")).toBeGreaterThan(810);
    expect(Number.parseFloat(canvas?.style.height ?? "0")).toBeGreaterThan(420);
    Object.defineProperties(grid!, {
      clientWidth: { configurable: true, value: 800 },
      clientHeight: { configurable: true, value: 600 },
    });
    Object.defineProperties(grid!, {
      scrollLeft: { configurable: true, get: () => 500, set: () => {} },
      scrollTop: {
        configurable: true,
        get: () => physicalScrollOffset(300, 8_000_000, 600, 20_971_600, 600),
        set: () => {},
      },
    });
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas!.dispatchEvent(new MouseEvent("pointerdown", { clientX: 74, clientY: 30 }));
    expect(nameBox?.value).toBe("A1");

    canvas!.dispatchEvent(
      new MouseEvent("pointerdown", {
        clientX: 160 + 32 + 17,
        clientY: 80,
      }),
    );
    expect(nameBox?.value).toBe("H16");
    editor.remove();
  });

  it("extends the worksheet selection with Shift and keeps the active cell in the formula bar", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            { cells: [{ reference: "A1", value: 1 }] },
            { cells: [{ reference: "A2", value: 2 }] },
            { cells: [{ reference: "A3", value: 3 }] },
          ],
        },
      ],
    });
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    canvas?.dispatchEvent(
      new KeyboardEvent("keydown", { key: "ArrowDown", shiftKey: true, bubbles: true }),
    );
    canvas?.dispatchEvent(
      new KeyboardEvent("keydown", { key: "ArrowDown", shiftKey: true, bubbles: true }),
    );

    expect(name?.value).toBe("A1:A3");
    expect(editor.shadowRoot?.querySelector("docen-status-bar")?.getAttribute("message")).toContain(
      "Data · A1:A3",
    );
    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]')?.value).toBe(
      "1",
    );
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "Tab", bubbles: true }));
    expect(name?.value).toBe("A1:A3");
    expect(editor.shadowRoot?.querySelector('[data-role="formula"]')).toHaveProperty("value", "2");
    editor.remove();
  });

  it("leaves a multi-area selection when navigating with an unmodified arrow key", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      editor.setContent({
        worksheets: [
          {
            rows: [
              { cells: [{ reference: "A1", value: "keep" }] },
              { cells: [{ reference: "B2", value: "clear" }] },
              { cells: [{ reference: "B3", value: "keep" }] },
            ],
          },
        ],
      });
      const root = editor.shadowRoot!;
      const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
      const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
      name.value = "B3,A1";
      name.dispatchEvent(new Event("change", { bubbles: true }));

      canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowUp", bubbles: true }));
      expect(name.value).toBe("B2");
      canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "Delete", bubbles: true }));
      const cells = editor.getContent()?.worksheets?.[0]?.rows?.flatMap((row) => row.cells ?? []);
      expect(cells?.find((cell) => cell.reference === "A1")?.value).toBe("keep");
      expect(cells?.find((cell) => cell.reference === "B2")?.value).toBeUndefined();
      expect(cells?.find((cell) => cell.reference === "B3")?.value).toBe("keep");
    } finally {
      editor.remove();
    }
  });

  it("selects the current region before the whole worksheet with Ctrl+A", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", value: "Name" },
                { reference: "B1", value: "Value" },
              ],
            },
            {
              cells: [
                { reference: "A2", value: "Ada" },
                { reference: "B2", value: 42 },
              ],
            },
          ],
        },
      ],
    });
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');

    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "a", ctrlKey: true, bubbles: true }));
    expect(name?.value).toBe("A1:B2");

    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "a", ctrlKey: true, bubbles: true }));
    expect(name?.value).toBe("A1:XFD1048576");
    editor.remove();
  });

  it("selects a dragged rectangular range", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Data" }] });
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas?.dispatchEvent(
      new MouseEvent("pointerdown", { button: 0, clientX: 74, clientY: 30, bubbles: true }),
    );
    canvas?.dispatchEvent(
      new MouseEvent("pointermove", {
        buttons: 1,
        clientX: 138,
        clientY: 50,
        bubbles: true,
      }),
    );
    canvas?.dispatchEvent(new MouseEvent("pointerup", { bubbles: true }));

    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe(
      "A1:B2",
    );
    editor.remove();
  });

  it("adds a dragged rectangular range with Ctrl without replacing the first area", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Data" }] });
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas?.dispatchEvent(
      new MouseEvent("pointerdown", { button: 0, clientX: 74, clientY: 30, bubbles: true }),
    );
    canvas?.dispatchEvent(new MouseEvent("pointerup", { button: 0, bubbles: true }));
    canvas?.dispatchEvent(
      new MouseEvent("pointerdown", {
        button: 0,
        clientX: 138,
        clientY: 50,
        ctrlKey: true,
        bubbles: true,
      }),
    );
    canvas?.dispatchEvent(
      new MouseEvent("pointermove", {
        button: 0,
        buttons: 1,
        clientX: 202,
        clientY: 70,
        ctrlKey: true,
        bubbles: true,
      }),
    );
    canvas?.dispatchEvent(new MouseEvent("pointerup", { button: 0, bubbles: true }));

    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe(
      "B2:C3,A1",
    );
    editor.remove();
  });

  it("scrolls the worksheet while dragging a selection at a viewport edge", () => {
    const callbacks: FrameRequestCallback[] = [];
    vi.stubGlobal("requestAnimationFrame", (callback: FrameRequestCallback) => {
      callbacks.push(callback);
      return callbacks.length;
    });
    const editor = new DocenWorkbook();
    try {
      document.body.append(editor);
      editor.setContent({ worksheets: [{ name: "Data" }] });
      const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
      const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
      let scrollLeft = 0;
      let scrollTop = 0;
      Object.defineProperties(grid!, {
        scrollLeft: {
          configurable: true,
          get: () => scrollLeft,
          set: (value) => (scrollLeft = value),
        },
        scrollTop: {
          configurable: true,
          get: () => scrollTop,
          set: (value) => (scrollTop = value),
        },
      });
      vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
        x: 0,
        y: 0,
        top: 0,
        right: 800,
        bottom: 600,
        left: 0,
        width: 800,
        height: 600,
        toJSON: () => ({}),
      });

      canvas?.dispatchEvent(
        new MouseEvent("pointerdown", { button: 0, clientX: 74, clientY: 30, bubbles: true }),
      );
      canvas?.dispatchEvent(
        new MouseEvent("pointermove", {
          buttons: 1,
          clientX: 790,
          clientY: 590,
          bubbles: true,
        }),
      );
      callbacks.at(-1)?.(0);

      expect(scrollLeft).toBeGreaterThan(0);
      expect(scrollTop).toBeGreaterThan(0);
    } finally {
      editor.remove();
      vi.unstubAllGlobals();
    }
  });

  it("auto-scrolls while dragging a whole column header", () => {
    const callbacks: FrameRequestCallback[] = [];
    const editor = new DocenWorkbook();
    try {
      document.body.append(editor);
      editor.setContent({ worksheets: [{ name: "Data" }] });
      vi.stubGlobal("requestAnimationFrame", (callback: FrameRequestCallback) => {
        callbacks.push(callback);
        return callbacks.length;
      });
      const root = editor.shadowRoot!;
      const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
      const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
      let scrollLeft = 0;
      let scrollTop = 0;
      Object.defineProperties(grid, {
        scrollLeft: {
          configurable: true,
          get: () => scrollLeft,
          set: (value) => (scrollLeft = value),
        },
        scrollTop: {
          configurable: true,
          get: () => scrollTop,
          set: (value) => (scrollTop = value),
        },
      });
      vi.spyOn(grid, "getBoundingClientRect").mockReturnValue({
        x: 0,
        y: 0,
        top: 0,
        right: 800,
        bottom: 600,
        left: 0,
        width: 800,
        height: 600,
        toJSON: () => ({}),
      });

      canvas.dispatchEvent(
        new PointerEvent("pointerdown", {
          bubbles: true,
          button: 0,
          pointerId: 1,
          clientX: 80,
          clientY: 10,
        }),
      );
      canvas.dispatchEvent(
        new PointerEvent("pointermove", {
          bubbles: true,
          buttons: 1,
          pointerId: 1,
          clientX: 790,
          clientY: 590,
        }),
      );
      expect(callbacks.length).toBeGreaterThan(0);
      callbacks[0]?.(0);

      expect(scrollLeft).toBeGreaterThan(0);
      expect(scrollTop).toBe(0);
      expect(
        editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value,
      ).toMatch(/^A1:[A-Z]+1048576$/);
    } finally {
      editor.remove();
      vi.unstubAllGlobals();
    }
  });

  it("auto-scrolls vertically while dragging a whole row header", () => {
    const callbacks: FrameRequestCallback[] = [];
    const editor = new DocenWorkbook();
    try {
      document.body.append(editor);
      editor.setContent({ worksheets: [{ name: "Data" }] });
      vi.stubGlobal("requestAnimationFrame", (callback: FrameRequestCallback) => {
        callbacks.push(callback);
        return callbacks.length;
      });
      const root = editor.shadowRoot!;
      const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
      const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
      let scrollLeft = 0;
      let scrollTop = 0;
      Object.defineProperties(grid, {
        scrollLeft: {
          configurable: true,
          get: () => scrollLeft,
          set: (value) => (scrollLeft = value),
        },
        scrollTop: {
          configurable: true,
          get: () => scrollTop,
          set: (value) => (scrollTop = value),
        },
      });
      vi.spyOn(grid, "getBoundingClientRect").mockReturnValue({
        x: 0,
        y: 0,
        top: 0,
        right: 800,
        bottom: 600,
        left: 0,
        width: 800,
        height: 600,
        toJSON: () => ({}),
      });

      canvas.dispatchEvent(
        new PointerEvent("pointerdown", {
          bubbles: true,
          button: 0,
          pointerId: 1,
          clientX: 20,
          clientY: 30,
        }),
      );
      canvas.dispatchEvent(
        new PointerEvent("pointermove", {
          bubbles: true,
          buttons: 1,
          pointerId: 1,
          clientX: 790,
          clientY: 590,
        }),
      );
      expect(callbacks.length).toBeGreaterThan(0);
      callbacks[0]?.(0);

      expect(scrollLeft).toBe(0);
      expect(scrollTop).toBeGreaterThan(0);
      expect(
        editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value,
      ).toMatch(/^A1:XFD\d+$/);
    } finally {
      editor.remove();
      vi.unstubAllGlobals();
    }
  });

  it("stops drag auto-scroll when the worksheet has reached its scroll limit", () => {
    const callbacks: FrameRequestCallback[] = [];
    const requestFrame = vi.fn((callback: FrameRequestCallback) => {
      callbacks.push(callback);
      return callbacks.length;
    });
    vi.stubGlobal("requestAnimationFrame", requestFrame);
    const editor = new DocenWorkbook();
    try {
      document.body.append(editor);
      editor.setContent({ worksheets: [{ name: "Data" }] });
      const root = editor.shadowRoot!;
      const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
      const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
      let scrollLeft = 32;
      let scrollTop = 32;
      Object.defineProperties(grid, {
        scrollLeft: {
          configurable: true,
          get: () => scrollLeft,
          set: () => (scrollLeft = 32),
        },
        scrollTop: {
          configurable: true,
          get: () => scrollTop,
          set: () => (scrollTop = 32),
        },
      });
      vi.spyOn(grid, "getBoundingClientRect").mockReturnValue({
        x: 0,
        y: 0,
        top: 0,
        right: 800,
        bottom: 600,
        left: 0,
        width: 800,
        height: 600,
        toJSON: () => ({}),
      });
      canvas.dispatchEvent(
        new PointerEvent("pointerdown", {
          bubbles: true,
          button: 0,
          pointerId: 1,
          clientX: 74,
          clientY: 30,
        }),
      );
      canvas.dispatchEvent(
        new PointerEvent("pointermove", {
          bubbles: true,
          buttons: 1,
          pointerId: 1,
          clientX: 790,
          clientY: 590,
        }),
      );
      const scheduled = requestFrame.mock.calls.length;
      callbacks.at(-1)?.(0);

      expect(requestFrame).toHaveBeenCalledTimes(scheduled);
    } finally {
      editor.remove();
      vi.unstubAllGlobals();
    }
  });

  it("selects whole rows and columns from the Leafer headers", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Data" }] });
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas?.dispatchEvent(
      new MouseEvent("pointerdown", { button: 0, clientX: 80, clientY: 10, bubbles: true }),
    );
    expect(name?.value).toBe("A1:A1048576");

    canvas?.dispatchEvent(
      new MouseEvent("pointerdown", { button: 0, clientX: 30, clientY: 30, bubbles: true }),
    );
    expect(name?.value).toBe("A1:XFD1");
    editor.remove();
  });

  it("keeps non-adjacent selections with Ctrl and accepts comma-separated name ranges", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Data" }] });
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas?.dispatchEvent(
      new MouseEvent("pointerdown", { button: 0, clientX: 74, clientY: 30, bubbles: true }),
    );
    canvas?.dispatchEvent(
      new MouseEvent("pointerdown", {
        button: 0,
        clientX: 138,
        clientY: 50,
        ctrlKey: true,
        bubbles: true,
      }),
    );
    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe(
      "B2,A1",
    );

    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "A1:B2,D4";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    expect(name!.value).toBe("A1:B2,D4");
    editor.remove();
  });

  it("removes the active cell from a Ctrl multi-selection", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Data" }] });
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas?.dispatchEvent(
      new MouseEvent("pointerdown", { button: 0, clientX: 74, clientY: 30, bubbles: true }),
    );
    canvas?.dispatchEvent(
      new MouseEvent("pointerdown", {
        button: 0,
        clientX: 138,
        clientY: 50,
        ctrlKey: true,
        bubbles: true,
      }),
    );
    canvas?.dispatchEvent(
      new MouseEvent("pointerdown", {
        button: 0,
        clientX: 74,
        clientY: 30,
        ctrlKey: true,
        bubbles: true,
      }),
    );

    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe(
      "B2",
    );
    editor.remove();
  });

  it("routes shared ribbon commands to workbook actions", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);

    editor.shadowRoot?.querySelector("docen-ribbon")?.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "add-sheet" },
      }),
    );

    expect(editor.getContent()?.worksheets?.map((sheet) => sheet.name)).toEqual(["Sheet1"]);
    editor.remove();
  });

  it("routes row visibility commands from the Home ribbon", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [{ rowNumber: 1, cells: [{ reference: "A1", value: "heading" }] }],
        },
      ],
    });
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "A1:A1";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    editor.shadowRoot?.querySelector("docen-ribbon")?.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "axis-visibility", value: "hide-rows" },
      }),
    );

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.hidden).toBe(true);
    editor.remove();
  });

  it("adds a worksheet without reusing an existing default name", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1" }, { name: "Sheet3" }, { name: "Custom" }],
    });

    editor.shadowRoot?.querySelector<HTMLElement>('[data-action="add-sheet"]')?.click();

    expect(editor.getContent()?.worksheets?.map((sheet) => sheet.name)).toEqual([
      "Sheet1",
      "Sheet3",
      "Custom",
      "Sheet2",
    ]);
    editor.remove();
  });

  it("includes worksheet insertion in undo and redo history", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Existing" }] });

    editor.shadowRoot?.querySelector<HTMLElement>('[data-action="add-sheet"]')?.click();
    expect(editor.getContent()?.worksheets?.map((sheet) => sheet.name)).toEqual([
      "Existing",
      "Sheet1",
    ]);

    editor.shadowRoot?.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.map((sheet) => sheet.name)).toEqual(["Existing"]);

    editor.shadowRoot?.querySelector<HTMLButtonElement>('[data-action="redo"]')?.click();
    expect(editor.getContent()?.worksheets?.map((sheet) => sheet.name)).toEqual([
      "Existing",
      "Sheet1",
    ]);
    editor.remove();
  });

  it("preserves earlier cell history when undoing worksheet insertion", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      editor.setContent({ worksheets: [{ name: "Original" }] });
      const root = editor.shadowRoot!;
      const formula = root.querySelector<HTMLInputElement>('[data-role="formula"]')!;
      formula.value = "42";
      formula.dispatchEvent(new Event("change", { bubbles: true }));
      const press = (action: string) =>
        root.querySelector<HTMLElement>(`[data-action="${action}"]`)!.click();
      press("add-sheet");
      press("undo");
      press("undo");
      expect(editor.getContent()?.worksheets).toEqual([{ name: "Original" }]);
      press("redo");
      press("redo");
      expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]?.value).toBe(42);
    } finally {
      editor.remove();
    }
  });

  it("opens and saves the active worksheet and respects workbook structure protection", async () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      await editor.openXLSX(
        await generateWorkbook({
          workbookProtection: { lockStructure: true },
          bookView: { activeTab: 1 },
          worksheets: [{ name: "First" }, { name: "Second" }],
        }),
      );
      expect(editor.activeSheet?.name).toBe("Second");
      editor.shadowRoot!.querySelector<HTMLElement>('[data-action="add-sheet"]')!.click();
      expect(editor.getContent()?.worksheets).toHaveLength(2);
      editor.shadowRoot!.querySelector<HTMLElement>('[data-sheet="0"]')!.click();
      await editor.openXLSX(await editor.saveXLSX());
      expect(editor.activeSheet?.name).toBe("First");
    } finally {
      editor.remove();
    }
  });

  it("inserts before the current tab with Shift+F11 and keeps local names on the original sheet", async () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      await editor.openXLSX(
        await generateWorkbook({
          definedNames: [{ name: "LocalTotal", localSheetId: 1, value: "Second!$A$1" }],
          bookView: { activeTab: 1 },
          worksheets: [
            { name: "First" },
            { name: "Second", rows: [{ cells: [{ reference: "A1", value: 42 }] }] },
          ],
        }),
      );
      const root = editor.shadowRoot!;
      root
        .querySelector('[data-role="canvas"]')!
        .dispatchEvent(new KeyboardEvent("keydown", { key: "F11", shiftKey: true, bubbles: true }));
      expect(editor.activeSheet?.name).toBe("Sheet1");
      root.querySelector<HTMLElement>('[data-action="undo"]')!.click();
      expect(editor.activeSheet?.name).toBe("Second");
      expect(editor.getContent()?.definedNames?.[0]?.localSheetId).toBe(1);
      root.querySelector<HTMLElement>('[data-action="redo"]')!.click();
      await editor.openXLSX(await editor.saveXLSX());
      expect(editor.activeSheet?.name).toBe("Sheet1");
      const book = editor.getContent()!;
      expect(book.worksheets?.map((sheet) => sheet.name)).toEqual(["First", "Sheet1", "Second"]);
      expect(book.worksheets?.[2]?.rows?.[0]?.cells?.[0]?.value).toBe(42);
      expect(book.definedNames?.[0]?.localSheetId).toBe(2);
    } finally {
      editor.remove();
    }
  });

  it("uses workbook-specific ribbon control types", () => {
    const controls = JSON.stringify(workbookRibbonTabs());
    expect(controls).toContain('"type":"split"');
    expect(controls).toContain('"type":"combobox"');
    expect(controls).toContain('"type":"color-picker"');
    expect(controls).toContain('"type":"menu"');
    expect(controls).toContain('"type":"checkbox"');
    expect(controls).toContain('"type":"layout"');
    const autoSum = workbookRibbonTabs()
      .find((tab) => tab.id === "formulas")!
      .groups.flatMap((group) => group.controls)
      .flatMap((control) => (control.type === "layout" ? control.controls : [control]))
      .flatMap((control) => (control.type === "layout" ? control.controls : [control]))
      .find((control) => control.type === "button" && control.event === "auto-sum");
    expect(autoSum).toMatchObject({
      event: "auto-sum",
      icon: "equation",
      label: "xlsx.ribbon.text.AutoSum",
      size: "large",
    });
    expect(controls).toContain(
      '"event":"copy","icon":"copy","label":"xlsx.ribbon.text.Copy","iconOnly":true',
    );
    expect(controls).toContain(
      '"event":"filter","icon":"filter","label":"xlsx.ribbon.text.Filter","size":"large"',
    );
  });

  it("localizes the workbook when its host language changes", async () => {
    const editor = new DocenWorkbook();
    editor.lang = "en";
    document.body.append(editor);
    const home = editor.shadowRoot?.querySelector('docen-ribbon-panel[value="home"]');
    expect(home?.querySelector('[event="auto-sum"]')?.getAttribute("label")).toBe("AutoSum");
    expect(editor.shadowRoot?.querySelectorAll(".rb-col > [size=large]")).toHaveLength(0);
    editor.lang = "zh-CN";
    await vi.waitFor(() => {
      expect(
        editor.shadowRoot
          ?.querySelector<HTMLElement>('docen-ribbon-button[event="auto-sum"]')
          ?.getAttribute("label"),
      ).toBe("自动求和");
    });
    const insert = editor.shadowRoot?.querySelector<HTMLButtonElement>(
      '[data-action="insert-function"]',
    );
    expect(insert?.getAttribute("aria-label")).toBe("插入函数");
    expect(editor.shadowRoot?.querySelector('[data-action="save"]')?.getAttribute("label")).toBe(
      "保存",
    );
    expect(
      editor.shadowRoot?.querySelector('[data-role="formula"]')?.getAttribute("placeholder"),
    ).toBe("输入值或公式");
    expect(
      editor.shadowRoot?.querySelector('[data-action="add-sheet"]')?.getAttribute("aria-label"),
    ).toBe("添加工作表");
    const panel = editor.shadowRoot?.querySelector('docen-ribbon-panel[value="data"]');
    editor.filename = "<new>.xlsx";
    expect(editor.shadowRoot?.querySelector(".filename")?.textContent).toBe("<new>.xlsx");
    expect(editor.shadowRoot?.querySelector('docen-ribbon-panel[value="data"]')).toBe(panel);
    insert?.click();
    expect(editor.shadowRoot?.querySelector("docen-formula-dialog")).toBeTruthy();
    editor.remove();
  });

  it("stacks alignment and number controls in Office-style ribbon rows", () => {
    const groups = Object.fromEntries(
      workbookRibbonTabs()[0]!.groups.map((group) => [group.id, group]),
    );
    const alignment = groups.alignment!.controls[0];
    const number = groups.number!.controls[0];

    expect(alignment).toMatchObject({
      type: "layout",
      layout: "column",
      controls: [
        { type: "layout", layout: "row" },
        { type: "layout", layout: "row" },
      ],
    });
    expect(number).toMatchObject({
      type: "layout",
      layout: "column",
      controls: [
        { type: "layout", layout: "row" },
        { type: "layout", layout: "row" },
      ],
    });
  });

  it("jumps across worksheet data boundaries with Ctrl+Arrow", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", value: 1 },
                { reference: "C1", value: 3 },
              ],
            },
          ],
        },
      ],
    });
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    canvas?.dispatchEvent(
      new KeyboardEvent("keydown", {
        key: "ArrowRight",
        ctrlKey: true,
        bubbles: true,
      }),
    );
    expect(name?.value).toBe("C1");

    canvas?.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Home", ctrlKey: true, bubbles: true }),
    );
    expect(name?.value).toBe("A1");
    editor.remove();
  });

  it("uses End mode for one data jump and supports extending and cancelling the selection", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", value: 1 },
                { reference: "D1", value: 4 },
              ],
            },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    const status = root.querySelector("docen-status-bar")!;
    function press(key: string, modifiers: KeyboardEventInit = {}): void {
      canvas.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, ...modifiers }));
    }

    press("End");
    press("End", { repeat: true });
    expect(name.value).toBe("A1");
    expect(status.getAttribute("message")).toBe("End Mode · Data · A1");
    press("Shift");
    press("ArrowRight", { shiftKey: true });
    expect(name.value).toBe("A1:D1");
    expect(status.getAttribute("message")).toBe("Data · A1:D1");
    press("ArrowRight");
    expect(name.value).toBe("B1");
    press("ArrowRight");
    press("ArrowRight");
    press("ArrowRight");
    expect(name.value).toBe("E1");

    press("End");
    press("Escape");
    press("ArrowLeft");
    expect(name.value).toBe("D1");
    press("End");
    press("End");
    press("ArrowLeft");
    expect(name.value).toBe("C1");
    press("End");
    canvas.dispatchEvent(new FocusEvent("focusout", { bubbles: true, relatedTarget: name }));
    press("ArrowLeft");
    expect(name.value).toBe("B1");
    editor.remove();
  });

  it("moves PageDown by the visible page at the current zoom", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Data" }] });
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    Object.defineProperty(grid!, "clientHeight", { configurable: true, value: 400 });
    grid!.scrollTop = 0;
    editor.setZoom(200);

    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "PageDown", bubbles: true }));

    expect(name?.value).toBe("A10");
    expect(grid?.scrollTop).toBeGreaterThan(60);
    editor.remove();
  });

  it("pages horizontally through the scrollable pane and skips hidden columns", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          freezePanes: { col: 1, state: "frozen" },
          columns: [{ min: 3, max: 3, hidden: true }],
          rows: [{ cells: [{ reference: "B1", value: "active" }] }],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    Object.defineProperty(grid, "clientWidth", { configurable: true, value: 400 });
    editor.setZoom(200);
    name.value = "B1";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    const start = grid.scrollLeft;

    canvas.dispatchEvent(
      new KeyboardEvent("keydown", {
        key: "PageDown",
        altKey: true,
        shiftKey: true,
        bubbles: true,
      }),
    );
    expect(name.value).toBe("B1:D1");
    expect(root.querySelector('[data-role="formula"]')).toHaveProperty("value", "active");
    expect(grid.scrollLeft).toBeGreaterThan(start + 100);
    expect(grid.scrollTop).toBe(0);

    canvas.dispatchEvent(
      new KeyboardEvent("keydown", { key: "PageUp", altKey: true, shiftKey: true, bubbles: true }),
    );
    expect(name.value).toBe("B1");
    expect(grid.scrollLeft).toBeCloseTo(start);
    editor.remove();
  });

  it("clamps a final page jump to the last visible row", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Data", rows: [{ rowNumber: 1_048_576, hidden: true }] }],
    });
    const root = editor.shadowRoot!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    name.value = "A1048574";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "PageDown", bubbles: true }));
    expect(name.value).toBe("A1048575");
    editor.remove();
  });

  it("keeps the recalculate command enabled when its handler is available", () => {
    const controls = JSON.stringify(workbookRibbonTabs());
    expect(controls).toContain('"event":"recalculate"');
    expect(controls).not.toContain(
      '"event":"recalculate","icon":"repeat","label":"Recalculate","disabled":true',
    );
  });

  it("applies ribbon formatting commands and undoes them", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: 5 }] }] }],
    });
    const ribbon = editor.shadowRoot?.querySelector("docen-ribbon");
    ribbon?.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "bold", pressed: true },
      }),
    );
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]?.style).toMatchObject({
      font: { bold: true },
    });

    ribbon?.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "undo" },
      }),
    );
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toMatchObject({
      reference: "A1",
      value: 5,
    });
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]?.style).toBeUndefined();
    editor.remove();
  });

  it("formats every cell in a multi-area selection as one undoable edit", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            { cells: [{ reference: "A1", value: 1 }] },
            { cells: [{ reference: "B2", value: 2 }] },
            { cells: [{ reference: "D4", value: 4 }] },
          ],
        },
      ],
    });
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "A1:B2,D4";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    editor.shadowRoot?.querySelector("docen-ribbon")?.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "bold", pressed: true },
      }),
    );

    const cells = editor.getContent()?.worksheets?.[0]?.rows?.flatMap((row) => row.cells ?? []);
    expect(
      cells?.filter((cell) => typeof cell.style !== "number" && cell.style?.font?.bold),
    ).toHaveLength(5);

    editor.shadowRoot?.querySelector<HTMLElement>('[data-action="undo"]')?.click();
    expect(
      editor
        .getContent()
        ?.worksheets?.[0]?.rows?.flatMap((row) => row.cells ?? [])
        .some((cell) => typeof cell.style !== "number" && cell.style?.font?.bold),
    ).toBe(false);

    editor.shadowRoot?.querySelector<HTMLElement>('[data-action="redo"]')?.click();
    expect(
      editor
        .getContent()
        ?.worksheets?.[0]?.rows?.flatMap((row) => row.cells ?? [])
        .filter((cell) => typeof cell.style !== "number" && cell.style?.font?.bold),
    ).toHaveLength(5);
    editor.remove();
  });

  it("merges and unmerges a selected range through the workbook ribbon", () => {
    const confirm = vi.fn(() => true);
    vi.stubGlobal("confirm", confirm);
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            { cells: [{ reference: "A1", value: "title" }] },
            { cells: [{ reference: "B2", value: "discarded" }] },
          ],
        },
      ],
    });
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "A1:B2";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    const ribbon = editor.shadowRoot?.querySelector("docen-ribbon");

    ribbon?.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "merge-cells", value: "merge" },
      }),
    );
    expect(editor.getContent()?.worksheets?.[0]?.mergeCells).toEqual([{ ref: "A1:B2" }]);
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells?.[0]).toEqual({
      reference: "B2",
    });

    editor.shadowRoot?.querySelector<HTMLElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.mergeCells).toBeUndefined();
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells?.[0]).toMatchObject({
      reference: "B2",
      value: "discarded",
    });

    editor.shadowRoot?.querySelector<HTMLElement>('[data-action="redo"]')?.click();
    ribbon?.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "merge-cells", value: "unmerge" },
      }),
    );
    expect(editor.getContent()?.worksheets?.[0]?.mergeCells).toBeUndefined();
    editor.remove();
    vi.unstubAllGlobals();
  });

  it("persists worksheet view controls and restores them per sheet", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        { name: "Visible", sheetView: { showGridLines: false, showRowColHeaders: false } },
        { name: "Other", sheetView: { showGridLines: true, showRowColHeaders: true } },
      ],
    });

    const ribbon = editor.shadowRoot?.querySelector("docen-ribbon");
    ribbon?.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "gridlines", checked: true },
      }),
    );
    expect(editor.getContent()?.worksheets?.[0]?.sheetView).toMatchObject({
      showGridLines: true,
      showRowColHeaders: false,
    });

    editor.shadowRoot?.querySelector<HTMLElement>('[data-sheet="1"]')?.click();
    expect(editor.getContent()?.worksheets?.[1]?.sheetView).toMatchObject({
      showGridLines: true,
      showRowColHeaders: true,
    });
    editor.remove();
  });

  it("resolves row and column styles when a cell has no direct style", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      fonts: [{ bold: true }],
      fills: [{ type: "solid", foregroundColor: { rgb: "FFFFFF00" } }],
      cellXfs: [
        { fontId: 0, fillId: 0, borderId: 0, numFmtId: 0 },
        { fontId: 0, fillId: 0, borderId: 0, numFmtId: 0 },
      ],
      worksheets: [
        {
          name: "Sheet1",
          columns: [{ min: 2, max: 2, style: 1 }],
          rows: [{ rowNumber: 1, style: { alignment: { horizontal: "center" } } }],
        },
      ],
    });

    const ribbon = editor.shadowRoot?.querySelector("docen-ribbon");
    ribbon?.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "bold", pressed: true },
      }),
    );

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]?.style).toMatchObject({
      font: { bold: true },
      alignment: { horizontal: "center" },
    });

    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "B1";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    ribbon?.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "font-size", value: "14" },
      }),
    );
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[1]?.style).toMatchObject({
      font: { bold: true, size: 14 },
    });
    editor.remove();
  });

  it("inherits cell styles through cell xf references", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      fonts: [],
      cellStyleXfs: [{ font: { bold: true } }],
      cellXfs: [{ xfId: 0, numFmtId: 0 }],
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", style: 0 }] }] }],
    });

    editor.shadowRoot?.querySelector("docen-ribbon")?.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: "bold" },
      }),
    );
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]?.style).toMatchObject({
      font: { bold: false },
    });
    editor.remove();
  });

  it("round-trips values and formulas through office-open", async () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", value: 2 },
                { reference: "B1", value: 3 },
              ],
            },
            { cells: [{ reference: "A2", formula: "SUM(A1:B1)", value: 5 }] },
          ],
        },
      ],
    });

    const parsed = await parseWorkbook(await editor.saveXLSX());
    expect(parsed.worksheets?.[0]?.rows?.[0]?.cells?.map((cell) => cell.value)).toEqual([2, 3]);
    expect(parsed.worksheets?.[0]?.rows?.[1]?.cells?.[0]).toMatchObject({
      formula: { formula: "SUM(A1:B1)" },
      value: 5,
    });
    editor.remove();
  });

  it("copies cells with relative formula references and undoes the paste as one edit", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            { cells: [{ reference: "A1", value: 3 }] },
            { cells: [{ reference: "B2", formula: "A1*2", value: 6 }] },
          ],
        },
      ],
    });
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "B2";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "c", ctrlKey: true, bubbles: true }));
    name!.value = "C2";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "v", ctrlKey: true, bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells).toContainEqual(
      expect.objectContaining({ reference: "C2", formula: "B1*2", value: 0 }),
    );
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells).not.toContainEqual(
      expect.objectContaining({ reference: "C2" }),
    );
    editor.remove();
  });

  it("clears destination cells corresponding to blank copied cells", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            {
              rowNumber: 1,
              cells: [
                { reference: "A1", value: "top" },
                { reference: "C1", value: "old top" },
              ],
            },
            { rowNumber: 2, cells: [{ reference: "C2", value: "old middle" }] },
            {
              rowNumber: 3,
              cells: [
                { reference: "A3", value: "bottom" },
                { reference: "C3", value: "old bottom" },
              ],
            },
          ],
        },
      ],
    });
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "A1:A3";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "c", ctrlKey: true, bubbles: true }));
    name!.value = "C1";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "v", ctrlKey: true, bubbles: true }));

    const cells =
      editor.getContent()?.worksheets?.[0]?.rows?.flatMap((row) => row.cells ?? []) ?? [];
    expect(cells).toContainEqual(expect.objectContaining({ reference: "C1", value: "top" }));
    expect(cells.find((cell) => cell.reference === "C2")?.value).toBeUndefined();
    expect(cells).toContainEqual(expect.objectContaining({ reference: "C3", value: "bottom" }));

    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells).toContainEqual(
      expect.objectContaining({ reference: "C2", value: "old middle" }),
    );
    editor.remove();
  });

  it("pastes external TSV at its destination without shifting formulas or replacing cell formats", async () => {
    const clipboard = Object.getOwnPropertyDescriptor(navigator, "clipboard");
    Object.defineProperty(navigator, "clipboard", {
      configurable: true,
      value: { readText: vi.fn().mockResolvedValue('=IF(A1=1,"yes","no")\t\t12') },
    });
    const editor = new DocenWorkbook();
    try {
      document.body.append(editor);
      editor.setContent({
        worksheets: [
          {
            name: "Data",
            rows: [
              { rowNumber: 1, cells: [{ reference: "A1", value: 1 }] },
              {
                rowNumber: 5,
                cells: [{ reference: "G5", value: "old", style: { font: { bold: true } } }],
              },
            ],
          },
        ],
      });
      const name = editor.shadowRoot!.querySelector<HTMLInputElement>('[data-role="name"]')!;
      name.value = "F5";
      name.dispatchEvent(new Event("change", { bubbles: true }));
      const canvas = editor.shadowRoot!.querySelector('[data-role="canvas"]')!;
      canvas.dispatchEvent(
        new KeyboardEvent("keydown", { key: "v", ctrlKey: true, bubbles: true }),
      );
      await vi.waitFor(() =>
        expect(editor.activeSheet?.rows?.[1]?.cells).toContainEqual(
          expect.objectContaining({
            reference: "F5",
            formula: 'IF(A1=1,"yes","no")',
            value: "yes",
          }),
        ),
      );
      expect(editor.activeSheet?.rows?.[1]?.cells).toContainEqual({
        reference: "G5",
        style: { font: { bold: true } },
      });
      canvas.dispatchEvent(
        new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }),
      );
      expect(editor.activeSheet?.rows?.[1]?.cells).toEqual([
        { reference: "G5", value: "old", style: { font: { bold: true } } },
      ]);
    } finally {
      editor.remove();
      if (clipboard) Object.defineProperty(navigator, "clipboard", clipboard);
      else Reflect.deleteProperty(navigator, "clipboard");
    }
  });

  it("parses quoted and multiline external TSV cells", async () => {
    const clipboardDescriptor = Object.getOwnPropertyDescriptor(navigator, "clipboard");
    Object.defineProperty(navigator, "clipboard", {
      configurable: true,
      value: { readText: vi.fn().mockResolvedValue('"hello\tworld"\t2\n"line 1\nline 2"\t3') },
    });
    const editor = new DocenWorkbook();
    try {
      document.body.append(editor);
      editor.setContent({ worksheets: [{ name: "Sheet1" }] });
      const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
      canvas?.dispatchEvent(
        new KeyboardEvent("keydown", { key: "v", ctrlKey: true, bubbles: true }),
      );

      await vi.waitFor(() => {
        const cells =
          editor.getContent()?.worksheets?.[0]?.rows?.flatMap((row) => row.cells ?? []) ?? [];
        expect(cells).toContainEqual(
          expect.objectContaining({ reference: "A1", value: "hello\tworld" }),
        );
        expect(cells).toContainEqual(
          expect.objectContaining({ reference: "A2", value: "line 1\nline 2" }),
        );
        expect(cells).toContainEqual(expect.objectContaining({ reference: "B2", value: 3 }));
      });
    } finally {
      editor.remove();
      if (clipboardDescriptor) Object.defineProperty(navigator, "clipboard", clipboardDescriptor);
      else Reflect.deleteProperty(navigator, "clipboard");
    }
  });

  it("copies every area of a non-contiguous selection", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            {
              cells: [
                { reference: "A1", value: "first" },
                { reference: "C1", value: "third" },
              ],
            },
          ],
        },
      ],
    });
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "A1,C1";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "c", ctrlKey: true, bubbles: true }));
    name!.value = "E1";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "v", ctrlKey: true, bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ reference: "E1", value: "first" }),
        expect.objectContaining({ reference: "F1", value: "third" }),
      ]),
    );
    editor.remove();
  });

  it("keeps cut cells in place until paste and undoes the move in one edit", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "move" }] }] }],
    });
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "A1";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "x", ctrlKey: true, bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]?.value).toBe("move");
    name!.value = "B1";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "v", ctrlKey: true, bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells).toContainEqual(
      expect.objectContaining({ reference: "B1", value: "move" }),
    );
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]?.value).toBeUndefined();
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells).toContainEqual(
      expect.objectContaining({ reference: "A1", value: "move" }),
    );
    editor.remove();
  });

  it("leaves a pending cut intact on a protected destination and cancels it on Escape", async () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      editor.setContent({
        worksheets: [
          {
            name: "Data",
            protection: { sheet: true },
            rows: [
              {
                cells: [
                  { reference: "A1", value: 7, style: { protection: { locked: false } } },
                  { reference: "B1", value: 12 },
                  { reference: "C1", style: { protection: { locked: false } } },
                ],
              },
            ],
          },
        ],
      });
      const before = editor.getContent();
      const root = editor.shadowRoot!;
      const canvas = root.querySelector('[data-role="canvas"]')!;
      const key = (key: string, ctrlKey = true) =>
        canvas.dispatchEvent(new KeyboardEvent("keydown", { key, ctrlKey, bubbles: true }));
      const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
      const select = (value: string) => {
        name.value = value;
        name.dispatchEvent(new Event("change", { bubbles: true }));
      };
      key("x");
      select("B1");
      key("v");
      expect(editor.getContent()).toEqual(before);
      key("Escape", false);
      select("C1");
      key("v");
      await Promise.resolve();
      expect(editor.getContent()).toEqual(before);
      select("A1");
      key("x");
      select("C1");
      key("v");
      expect(editor.activeSheet?.rows?.[0]?.cells?.[2]?.value).toBe(7);
      key("z");
      expect(editor.getContent()).toEqual(before);
    } finally {
      editor.remove();
    }
  });

  it.each(["A1:B1", "A1:B10001"])(
    "copies displayed numbers from %s and saves their values",
    async (range) => {
      const writeText = vi.fn().mockResolvedValue(undefined);
      const clipboardDescriptor = Object.getOwnPropertyDescriptor(navigator, "clipboard");
      Object.defineProperty(navigator, "clipboard", {
        configurable: true,
        value: { writeText },
      });
      const editor = new DocenWorkbook();
      try {
        document.body.append(editor);
        editor.setContent({
          worksheets: [
            {
              name: "Sheet1",
              rows: [
                {
                  cells: [
                    { reference: "A1", value: -1234.5, style: { numFmt: "$#,##0.00;($#,##0.00)" } },
                    { reference: "B1", value: 0.125, style: { numFmt: "0.0%" } },
                  ],
                },
              ],
            },
          ],
        });
        const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
        const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
        name!.value = range;
        name!.dispatchEvent(new Event("change", { bubbles: true }));

        canvas?.dispatchEvent(
          new KeyboardEvent("keydown", { key: "c", ctrlKey: true, bubbles: true }),
        );

        expect(writeText).toHaveBeenCalledWith("($1,234.50)\t12.5%");
        const reopened = await parseWorkbook(await editor.saveXLSX());
        expect(reopened.worksheets?.[0]?.rows?.[0]?.cells?.map((cell) => cell.value)).toEqual([
          -1234.5, 0.125,
        ]);
      } finally {
        editor.remove();
        if (clipboardDescriptor) Object.defineProperty(navigator, "clipboard", clipboardDescriptor);
        else Reflect.deleteProperty(navigator, "clipboard");
      }
    },
  );

  it("preserves empty row and column offsets in sparse full-sheet copies", () => {
    const writeText = vi.fn().mockResolvedValue(undefined);
    const clipboardDescriptor = Object.getOwnPropertyDescriptor(navigator, "clipboard");
    Object.defineProperty(navigator, "clipboard", {
      configurable: true,
      value: { writeText },
    });
    const editor = new DocenWorkbook();
    try {
      document.body.append(editor);
      editor.setContent({
        worksheets: [
          {
            name: "Sheet1",
            rows: [
              { rowNumber: 1, cells: [{ reference: "A1", value: "first" }] },
              { rowNumber: 3, cells: [{ reference: "C3", value: "third" }] },
            ],
          },
        ],
      });
      const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
      const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
      name!.value = "A1:XFD1048576";
      name!.dispatchEvent(new Event("change", { bubbles: true }));

      canvas?.dispatchEvent(
        new KeyboardEvent("keydown", { key: "c", ctrlKey: true, bubbles: true }),
      );

      expect(writeText).toHaveBeenCalledWith("first\t\t\n\t\t\n\t\tthird");
    } finally {
      editor.remove();
      if (clipboardDescriptor) Object.defineProperty(navigator, "clipboard", clipboardDescriptor);
      else Reflect.deleteProperty(navigator, "clipboard");
    }
  });

  it("copies a full worksheet without expanding every empty coordinate", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "keep" }] }] }],
    });
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "A1:XFD1048576";
    name!.dispatchEvent(new Event("change", { bubbles: true }));

    expect(() =>
      canvas?.dispatchEvent(
        new KeyboardEvent("keydown", { key: "c", ctrlKey: true, bubbles: true }),
      ),
    ).not.toThrow();
    editor.remove();
  });

  it("skips compact-selection checks when the selected area exceeds the clipboard limit", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "keep" }] }] }],
    });
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "A1:ALL1000";
    name!.dispatchEvent(new Event("change", { bubbles: true }));

    expect(() =>
      canvas?.dispatchEvent(
        new KeyboardEvent("keydown", { key: "c", ctrlKey: true, bubbles: true }),
      ),
    ).not.toThrow();
    editor.remove();
  });

  it("recalculates formula caches through office-open", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", value: 2 },
                { reference: "B1", value: 3 },
              ],
            },
            { cells: [{ reference: "A2", formula: "SUM(A1:B1)", value: 0 }] },
          ],
        },
      ],
    });

    editor.shadowRoot?.dispatchEvent(
      new CustomEvent("command", { detail: { event: "recalculate" } }),
    );

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells?.[0]).toMatchObject({
      formula: "SUM(A1:B1)",
      value: 5,
    });
    editor.remove();
  });

  it("inserts an AutoSum formula for the contiguous values above", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            { cells: [{ reference: "A1", value: 2 }] },
            { cells: [{ reference: "A2", value: 3 }] },
          ],
        },
      ],
    });
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "A3";
    name!.dispatchEvent(new Event("change", { bubbles: true }));

    editor.shadowRoot?.dispatchEvent(new CustomEvent("command", { detail: { event: "auto-sum" } }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[2]?.cells?.[0]).toMatchObject({
      reference: "A3",
      formula: "SUM(A1:A2)",
      value: 5,
    });
    editor.remove();
  });

  it("uses the contiguous values to the left when there is no data above", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", value: 2 },
                { reference: "B1", value: 3 },
              ],
            },
          ],
        },
      ],
    });
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "C1";
    name!.dispatchEvent(new Event("change", { bubbles: true }));

    editor.shadowRoot?.dispatchEvent(new CustomEvent("command", { detail: { event: "auto-sum" } }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[2]).toMatchObject({
      reference: "C1",
      formula: "SUM(A1:B1)",
      value: 5,
    });
    editor.remove();
  });

  it("leaves the active cell unchanged when AutoSum has no adjacent entries", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Data" }] });

    editor.shadowRoot?.dispatchEvent(new CustomEvent("command", { detail: { event: "auto-sum" } }));

    expect(editor.getContent()?.worksheets?.[0]?.rows).toBeUndefined();
    editor.remove();
  });

  it("recalculates dependent cells after editing and undoing a precedent", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            { cells: [{ reference: "A1", value: 2 }] },
            { cells: [{ reference: "A2", formula: "A1*2", value: 4 }] },
          ],
        },
      ],
    });

    const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    formula!.value = "3";
    formula!.dispatchEvent(new Event("change", { bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells?.[0]?.value).toBe(6);

    editor.shadowRoot?.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells?.[0]?.value).toBe(4);
    editor.remove();
  });

  it("does not restore a stale cache when recalculation returns a blank result", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [{ cells: [] }, { cells: [{ reference: "A2", formula: "A1", value: "stale" }] }],
        },
      ],
    });

    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    name!.value = "C1";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    formula!.value = "1";
    formula!.dispatchEvent(new Event("change", { bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells?.[0]).not.toHaveProperty("value");
    editor.remove();
  });

  it("matches cached formulas by their explicit cell references", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "B2", formula: "A2*2", value: 7 },
                { reference: "A2", value: 3 },
              ],
            },
          ],
        },
      ],
    });

    const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    formula!.value = "1";
    formula!.dispatchEvent(new Event("change", { bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toMatchObject({
      reference: "B2",
      value: 6,
    });
    editor.remove();
  });

  it("shows formula errors returned by recalculation", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        { name: "Data", rows: [{ cells: [{ reference: "A1", formula: "1/0", value: 9 }] }] },
      ],
    });

    editor.shadowRoot?.dispatchEvent(
      new CustomEvent("command", { detail: { event: "recalculate" } }),
    );

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toMatchObject({
      formula: "1/0",
      error: "#DIV/0!",
    });
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).not.toHaveProperty("value");
    editor.remove();
  });

  it("preserves formula metadata and recalculates the result when editing a formula", () => {
    const editor = new DocenWorkbook();
    const cachedDate = new Date("2026-01-02T00:00:00.000Z");
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                {
                  reference: "A1",
                  formula: {
                    formula: "SUM(B1:B2)",
                    type: "array",
                    reference: "A1:A2",
                    sharedIndex: 7,
                    aca: true,
                    dt2D: true,
                    dtr: true,
                    del1: true,
                    del2: true,
                    inputCell1: "B1",
                    inputCell2: "B2",
                    calculateCell: true,
                    arrayContext: true,
                  },
                  value: cachedDate,
                  valueRaw: "46024",
                  cachedValueTypeRaw: "n",
                  typeRaw: "n",
                  cellMetadataId: 3,
                  valueMetadataId: 4,
                  phonetic: true,
                },
              ],
            },
          ],
        },
      ],
    });

    const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    formula!.value = "=1+1";
    formula!.dispatchEvent(new Event("change", { bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toMatchObject({
      reference: "A1",
      formula: {
        formula: "1+1",
        type: "array",
        reference: "A1:A2",
        sharedIndex: 7,
        aca: true,
        dt2D: true,
        dtr: true,
        del1: true,
        del2: true,
        inputCell1: "B1",
        inputCell2: "B2",
        calculateCell: true,
        arrayContext: true,
      },
      value: 2,
      cellMetadataId: 3,
      valueMetadataId: 4,
      phonetic: true,
    });
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).not.toHaveProperty(
      "valueRaw",
    );
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).not.toHaveProperty(
      "cachedValueTypeRaw",
    );
    editor.remove();
  });

  it("clears the previous rich-text cache when editing a formula", () => {
    const editor = new DocenWorkbook();
    const cachedValue = {
      text: "cached result",
      runs: [{ text: "cached " }, { text: "result", properties: { bold: true } }],
      textSpaceRaw: "preserve" as const,
    };
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", formula: { formula: "A2", type: "shared" }, value: cachedValue },
              ],
            },
          ],
        },
      ],
    });

    const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    formula!.value = "=B2";
    formula!.dispatchEvent(new Event("change", { bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toMatchObject({
      formula: { formula: "B2", type: "shared" },
    });
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).not.toHaveProperty("value");
    editor.remove();
  });

  it("breaks only the edited member out of a shared formula group", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", value: 5 },
                {
                  reference: "B1",
                  formula: { formula: "A1*2", type: "shared", sharedIndex: 4 },
                  value: 10,
                },
              ],
            },
            {
              cells: [
                { reference: "A2", value: 3 },
                {
                  reference: "B2",
                  formula: { formula: "", type: "shared", sharedIndex: 4 },
                  value: 6,
                },
              ],
            },
          ],
        },
      ],
    });

    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    const formula = editor.shadowRoot?.querySelector<HTMLTextAreaElement>('[data-role="formula"]');
    name!.value = "B1";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    formula!.value = "=A1*3";
    formula!.dispatchEvent(new Event("change", { bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[1]).toMatchObject({
      formula: { formula: "A1*3", type: "shared", sharedIndex: 4 },
      value: 15,
    });
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells?.[1]).toMatchObject({
      formula: { type: "shared", sharedIndex: 4 },
      value: 9,
    });

    name!.value = "B2";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    formula!.value = "=A2*10";
    formula!.dispatchEvent(new Event("change", { bubbles: true }));

    const cells =
      editor.getContent()?.worksheets?.[0]?.rows?.flatMap((row) => row.cells ?? []) ?? [];
    expect(cells).toContainEqual(
      expect.objectContaining({
        reference: "B1",
        formula: { formula: "A1*3", type: "shared", sharedIndex: 4 },
        value: 15,
      }),
    );
    expect(cells).toContainEqual(
      expect.objectContaining({
        reference: "B2",
        formula: { formula: "A2*10", type: "normal" },
        value: 30,
      }),
    );
    editor.remove();
  });

  it("dissolves a shared formula group when its master becomes a value", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", value: 5 },
                {
                  reference: "B1",
                  formula: { formula: "A1*2", type: "shared", sharedIndex: 8 },
                  value: 10,
                },
              ],
            },
            {
              cells: [
                { reference: "A2", value: 3 },
                {
                  reference: "B2",
                  formula: { formula: "", type: "shared", sharedIndex: 8 },
                  value: 6,
                },
              ],
            },
          ],
        },
      ],
    });

    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    const formula = editor.shadowRoot?.querySelector<HTMLTextAreaElement>('[data-role="formula"]');
    name!.value = "B1";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    formula!.value = "9";
    formula!.dispatchEvent(new Event("change", { bubbles: true }));

    const cells =
      editor.getContent()?.worksheets?.[0]?.rows?.flatMap((row) => row.cells ?? []) ?? [];
    expect(cells).toContainEqual(expect.objectContaining({ reference: "B1", value: 9 }));
    expect(cells).toContainEqual(
      expect.objectContaining({
        reference: "B2",
        formula: { formula: "A2*2", type: "normal" },
        value: 6,
      }),
    );
    editor.remove();
  });

  it("rejects editing a non-master cell inside an array formula range", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                {
                  reference: "A1",
                  formula: { formula: "B1:B2", type: "array", reference: "A1:A2" },
                  value: 4,
                },
                { reference: "B1", value: 1 },
              ],
            },
            {
              cells: [
                { reference: "A2", value: 8 },
                { reference: "B2", value: 3 },
              ],
            },
          ],
        },
      ],
    });

    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    const formula = editor.shadowRoot?.querySelector<HTMLTextAreaElement>('[data-role="formula"]');
    name!.value = "A2";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    formula!.value = "99";
    formula!.dispatchEvent(new Event("change", { bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells?.[0]).toMatchObject({
      reference: "A2",
      value: 8,
    });
    expect(editor.shadowRoot?.querySelector("docen-status-bar")?.getAttribute("message")).toBe(
      "Cannot change part of an array formula.",
    );
    editor.remove();
  });

  it("does not rewrite a rich-text value when the displayed entry is unchanged", () => {
    const editor = new DocenWorkbook();
    const value = {
      text: "unchanged",
      runs: [{ text: "unchanged", properties: { italic: true } }],
      textSpaceRaw: "preserve" as const,
    };
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Data", rows: [{ cells: [{ reference: "A1", value, inline: true }] }] }],
    });

    const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    formula!.dispatchEvent(new Event("change", { bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toEqual({
      reference: "A1",
      value,
      inline: true,
    });
    editor.remove();
  });

  it("preserves unrelated cell fields while editing a value", () => {
    const editor = new DocenWorkbook();
    const changes: Event[] = [];
    editor.addEventListener("docen:change", (event) => changes.push(event));
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                {
                  reference: "A1",
                  value: "before",
                  style: 3,
                  graphics: [{ type: "object", href: "https://example.com" }],
                },
              ],
            },
          ],
        },
      ],
    });

    const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    expect(formula).toBeTruthy();
    formula!.value = "after";
    formula!.dispatchEvent(new Event("change", { bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toMatchObject({
      reference: "A1",
      value: "after",
      style: 3,
      graphics: [{ type: "object", href: "https://example.com" }],
    });
    expect(changes).toHaveLength(1);
    editor.remove();
  });

  it("commits a formula-bar edit with Enter", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "before" }] }] }],
    });

    const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    formula!.value = "after";
    formula!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toMatchObject({
      reference: "A1",
      value: "after",
    });
    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe(
      "A2",
    );
    expect(editor.shadowRoot?.activeElement).toBe(
      editor.shadowRoot?.querySelector('[data-role="canvas"]'),
    );
    editor.remove();
  });

  it("restores the selected cell in the formula bar with Escape", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "before" }] }] }],
    });

    const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    formula!.value = "discarded";
    formula!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));

    expect(formula!.value).toBe("before");
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]?.value).toBe("before");
    editor.remove();
  });

  it("inserts a line break in the expanded formula bar with Alt+Enter", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "first" }] }] }],
    });

    const formula = editor.shadowRoot?.querySelector<HTMLTextAreaElement>('[data-role="formula"]');
    formula!.setSelectionRange(formula!.value.length, formula!.value.length);
    formula!.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Enter", altKey: true, bubbles: true }),
    );

    expect(formula!.value).toBe("first\n");
    expect(
      editor.shadowRoot?.querySelector<HTMLElement>('[data-role="formula-panel"]')?.dataset
        .expanded,
    ).toBe("true");
    formula!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]?.value).toBe("first\n");
    editor.remove();
  });

  it("applies Excel percent style through the canvas shortcut and the Home command", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: 0.123 }] }] }],
    });
    const root = editor.shadowRoot!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const shortcut = new KeyboardEvent("keydown", {
      key: "%",
      ctrlKey: true,
      shiftKey: true,
      bubbles: true,
      cancelable: true,
    });
    canvas.dispatchEvent(shortcut);
    expect(shortcut.defaultPrevented).toBe(true);
    const cell = () => editor.activeSheet?.rows?.[0]?.cells?.[0];
    expect(cell()).toMatchObject({ value: 0.123, style: { numFmt: "0%" } });
    canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }));
    expect(cell()?.style).toBeUndefined();
    root.dispatchEvent(new CustomEvent("command", { detail: { event: "percent-style" } }));
    expect(cell()).toMatchObject({ value: 0.123, style: { numFmt: "0%" } });
    editor.remove();
  });

  it("toggles the formula bar with Ctrl+Shift+U and its button", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });

    const panel = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="formula-panel"]');
    const formula = editor.shadowRoot?.querySelector<HTMLTextAreaElement>('[data-role="formula"]');
    const button = editor.shadowRoot?.querySelector<HTMLButtonElement>(
      '[data-action="toggle-formula-bar"]',
    );
    formula!.dispatchEvent(
      new KeyboardEvent("keydown", { key: "u", ctrlKey: true, shiftKey: true, bubbles: true }),
    );
    expect(panel?.dataset.expanded).toBe("true");
    expect(button?.getAttribute("aria-expanded")).toBe("true");
    expect(button?.textContent).toBe("^");

    button!.click();
    expect(panel?.dataset.expanded).toBe("false");
    expect(button?.getAttribute("aria-expanded")).toBe("false");
    editor.remove();
  });

  it("expands the formula bar with Ctrl+Shift+U from the worksheet", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });

    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const panel = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="formula-panel"]');
    canvas!.dispatchEvent(
      new KeyboardEvent("keydown", { key: "U", ctrlKey: true, shiftKey: true, bubbles: true }),
    );

    expect(panel?.dataset.expanded).toBe("true");
    editor.remove();
  });

  it("returns an isolated content snapshot", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });

    const snapshot = editor.getContent();
    snapshot!.worksheets![0]!.name = "Changed outside editor";

    expect(editor.getContent()?.worksheets?.[0]?.name).toBe("Sheet1");
    editor.remove();
  });

  it("does not add an empty cell when editing is cancelled", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1", rows: [{ cells: [] }] }] });

    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
    const input = editor.shadowRoot?.querySelector<HTMLInputElement>(".editor");
    input?.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells).toEqual([]);
    editor.remove();
  });

  it("starts editing with typed text and moves down on Enter", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            {
              cells: [
                { reference: "A1", value: 1 },
                { reference: "B1", value: 3 },
              ],
            },
            {
              cells: [
                { reference: "A2", value: 2 },
                { reference: "B2", value: 4 },
              ],
            },
          ],
        },
      ],
    });

    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "4", bubbles: true }));
    const input = editor.shadowRoot?.querySelector<HTMLInputElement>(".editor");
    expect(input?.value).toBe("4");
    input?.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toMatchObject({
      reference: "A1",
      value: 4,
    });
    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe(
      "A2",
    );
    expect(editor.shadowRoot?.querySelector(".editor")).toBeNull();

    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    const formula = editor.shadowRoot?.querySelector<HTMLTextAreaElement>('[data-role="formula"]');
    name!.value = "A1:B2";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    expect(formula?.value).toBe("2");
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    expect(formula?.value).toBe("3");
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    expect(formula?.value).toBe("4");
    canvas?.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Enter", shiftKey: true, bubbles: true }),
    );
    expect(formula?.value).toBe("3");
    expect(editor.shadowRoot?.querySelector(".editor")).toBeNull();

    name!.value = "A2";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    expect(formula?.value).toBe("");
    canvas?.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Enter", shiftKey: true, bubbles: true }),
    );
    expect(formula?.value).toBe("2");
    editor.remove();
  });

  it("starts F2 editing at the end of the existing cell value", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "value" }] }] }],
    });
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));

    const input = editor.shadowRoot?.querySelector<HTMLInputElement>("input.editor");
    expect(input?.selectionStart).toBe("value".length);
    expect(input?.selectionEnd).toBe("value".length);
    editor.remove();
  });

  it("keeps the effective cell font and alignment when switching to multiline editing", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            {
              cells: [
                {
                  reference: "A1",
                  value: "sample",
                  style: {
                    alignment: { horizontal: "right" },
                    font: {
                      font: "Georgia",
                      size: 18,
                      bold: true,
                      italic: true,
                      color: { rgb: "FFFF0000" },
                    },
                  },
                },
              ],
            },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    root
      .querySelector('[data-role="canvas"]')!
      .dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
    const input = root.querySelector<HTMLInputElement>("input.editor")!;
    expect(input.style.fontFamily).toBe("Georgia");
    expect(input.style.fontSize).toBe("24px");
    expect(input.style.fontWeight).toBe("bold");
    expect(input.style.fontStyle).toBe("italic");
    expect(input.style.textAlign).toBe("right");
    expect(input.style.color).toBeTruthy();
    input.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Enter", altKey: true, bubbles: true }),
    );
    const textarea = root.querySelector<HTMLTextAreaElement>("textarea.editor")!;
    expect(textarea.value).toBe("sample\n");
    expect(textarea.style.cssText).toBe(input.style.cssText);
    editor.remove();
  });

  it("cycles Tab across a rectangular selection after typing and from the grid", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            { cells: [{ reference: "B1", value: "right" }] },
            { cells: [{ reference: "A2", value: "below" }] },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    const formula = root.querySelector<HTMLTextAreaElement>('[data-role="formula"]')!;
    name.value = "A1:B2";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "x", bubbles: true }));
    root
      .querySelector(".editor")!
      .dispatchEvent(new KeyboardEvent("keydown", { key: "Tab", bubbles: true }));
    expect(formula.value).toBe("right");
    const tab = new KeyboardEvent("keydown", { key: "Tab", bubbles: true, cancelable: true });
    canvas.dispatchEvent(tab);
    expect(tab.defaultPrevented).toBe(true);
    expect(formula.value).toBe("below");
    formula.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Tab", shiftKey: true, bubbles: true }),
    );
    expect(formula.value).toBe("right");
    expect(name.value).toBe("A1:B2");
    editor.remove();
  });

  it.each(["cell", "formula"])("leaves composition confirmation to the %s input", (source) => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });
    const root = editor.shadowRoot!;
    if (source === "cell")
      root
        .querySelector('[data-role="canvas"]')!
        .dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
    const field = root.querySelector<HTMLInputElement | HTMLTextAreaElement>(
      source === "cell" ? ".editor" : '[data-role="formula"]',
    )!;
    field.value = "甲";
    const confirm = new KeyboardEvent("keydown", {
      key: "Enter",
      isComposing: true,
      bubbles: true,
      cancelable: true,
    });
    field.dispatchEvent(confirm);
    expect(confirm.defaultPrevented).toBe(false);
    expect(editor.activeSheet?.rows).toBeUndefined();
    expect(field.isConnected).toBe(true);
    field.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    expect(editor.activeSheet?.rows?.[0]?.cells?.[0]?.value).toBe("甲");
    editor.remove();
  });

  it("keeps in-cell pointer selection local and restores the formula bar on cancel", () => {
    const workbook = new DocenWorkbook();
    document.body.append(workbook);
    workbook.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "Before" }] }] }],
    });
    const root = workbook.shadowRoot!;
    root
      .querySelector('[data-role="canvas"]')!
      .dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
    const input = root.querySelector<HTMLInputElement>("input.editor")!;
    const formula = root.querySelector<HTMLTextAreaElement>('[data-role="formula"]')!;
    input.value = "Draft";
    input.dispatchEvent(new Event("input", { bubbles: true }));
    input.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, button: 0 }));
    const contextMenu = new MouseEvent("contextmenu", { bubbles: true, cancelable: true });
    input.dispatchEvent(contextMenu);
    expect(contextMenu.defaultPrevented).toBe(false);
    expect(input.isConnected).toBe(true);
    expect(formula.value).toBe("Draft");
    expect(workbook.activeSheet?.rows?.[0]?.cells?.[0]?.value).toBe("Before");

    input.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(formula.value).toBe("Before");
    expect(input.isConnected).toBe(false);
    workbook.remove();
  });

  it("commits a formula bar draft once to the original cell before a grid click", () => {
    const workbook = new DocenWorkbook();
    document.body.append(workbook);
    workbook.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "Before" }] }] }],
    });
    const root = workbook.shadowRoot!;
    const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
    vi.spyOn(grid, "getBoundingClientRect").mockReturnValue(new DOMRect(0, 0, 400, 200));
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const formula = root.querySelector<HTMLTextAreaElement>('[data-role="formula"]')!;
    const changed = vi.fn();
    workbook.addEventListener("docen:change", changed);
    canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
    const input = root.querySelector<HTMLInputElement>("input.editor")!;
    input.value = "Draft";
    formula.focus();
    expect(input.isConnected).toBe(false);
    expect(formula.value).toBe("Draft");

    formula.value = "=1+2";
    canvas.dispatchEvent(
      new PointerEvent("pointerdown", { bubbles: true, button: 0, clientX: 160, clientY: 30 }),
    );
    formula.dispatchEvent(new Event("change", { bubbles: true }));
    expect(root.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe("B1");
    expect(formula.value).toBe("");
    expect(workbook.activeSheet?.rows?.[0]?.cells).toMatchObject([
      { reference: "A1", formula: "1+2", value: 3 },
    ]);
    expect(changed).toHaveBeenCalledTimes(1);
    workbook.remove();
  });

  it("commits a transferred cell draft when leaving the formula bar without typing", () => {
    const workbook = new DocenWorkbook();
    document.body.append(workbook);
    workbook.setContent({ worksheets: [{ name: "Sheet1" }] });
    const root = workbook.shadowRoot!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const formula = root.querySelector<HTMLTextAreaElement>('[data-role="formula"]')!;
    canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
    root.querySelector<HTMLInputElement>("input.editor")!.value = "Draft";
    formula.focus();
    formula.blur();
    expect(workbook.activeSheet?.rows?.[0]?.cells?.[0]?.value).toBe("Draft");
    workbook.remove();
  });

  it.each(["cell", "formula bar"])("picks a range inside a formula from the %s", (source) => {
    const workbook = new DocenWorkbook();
    document.body.append(workbook);
    workbook.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            {
              cells: [
                { reference: "A1", value: "Before" },
                { reference: "B1", value: 7 },
              ],
            },
            { cells: [{ reference: "B2", value: 4 }] },
          ],
        },
      ],
    });
    const root = workbook.shadowRoot!;
    const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
    vi.spyOn(grid, "getBoundingClientRect").mockReturnValue(new DOMRect(0, 0, 400, 200));
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const formula = root.querySelector<HTMLTextAreaElement>('[data-role="formula"]')!;
    if (source === "cell")
      canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
    const field = root.querySelector<HTMLInputElement>("input.editor") ?? formula;
    field.focus();
    field.value = "=SUM(X99)";
    field.setSelectionRange(5, 8);

    const pointer = (kind: string, clientY: number): void => {
      canvas.dispatchEvent(
        new PointerEvent(kind, { bubbles: true, button: 0, pointerId: 1, clientX: 160, clientY }),
      );
    };
    pointer("pointerdown", 50);
    pointer("pointermove", 30);
    pointer("pointerup", 30);
    canvas.click();
    expect(field.value).toBe("=SUM(B1:B2)");
    expect(formula.value).toBe(field.value);
    expect(root.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe("A1");
    expect(workbook.activeSheet?.rows?.[0]?.cells?.[0]?.value).toBe("Before");

    field.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    expect(workbook.activeSheet?.rows?.[0]?.cells?.[0]).toMatchObject({
      reference: "A1",
      formula: "SUM(B1:B2)",
      value: 11,
    });
    workbook.remove();
  });

  it.each(["cell", "formula bar"])(
    "uses arrows and F2 to select formula references from the %s",
    (source) => {
      const workbook = new DocenWorkbook();
      document.body.append(workbook);
      workbook.setContent({
        worksheets: [
          {
            name: "Sheet1",
            rows: [
              {
                cells: [
                  { reference: "A1", value: "Before" },
                  { reference: "B1", value: 7 },
                ],
              },
              { cells: [{ reference: "B2", value: 4 }] },
            ],
          },
        ],
      });
      const root = workbook.shadowRoot!;
      const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
      const formula = root.querySelector<HTMLTextAreaElement>('[data-role="formula"]')!;
      if (source === "cell")
        canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "=", bubbles: true }));
      const field = root.querySelector<HTMLInputElement>("input.editor") ?? formula;
      field.focus();
      field.value = "=SUM()";
      field.setSelectionRange(5, 5);
      const press = (key: string, shiftKey = false): boolean =>
        field.dispatchEvent(
          new KeyboardEvent("keydown", { key, shiftKey, bubbles: true, cancelable: true }),
        );

      expect(press("F2")).toBe(false);
      expect(press("ArrowRight")).toBe(true);
      expect(field.value).toBe("=SUM()");
      expect(press("F2")).toBe(false);
      expect(press("ArrowRight")).toBe(false);
      expect(field.value).toBe("=SUM(B1)");
      expect(press("ArrowDown", true)).toBe(false);
      expect(field.value).toBe("=SUM(B1:B2)");
      expect(press("ArrowUp", true)).toBe(false);
      expect(field.value).toBe("=SUM(B1)");
      expect(press("ArrowDown", true)).toBe(false);
      expect(formula.value).toBe("=SUM(B1:B2)");
      expect(root.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe("A1");
      expect(workbook.activeSheet?.rows?.[0]?.cells?.[0]?.value).toBe("Before");

      press("Enter");
      expect(workbook.activeSheet?.rows?.[0]?.cells?.[0]).toMatchObject({
        reference: "A1",
        formula: "SUM(B1:B2)",
        value: 11,
      });
      workbook.remove();
    },
  );

  it.each(["cell", "formula bar"])(
    "picks references on another worksheet from the %s",
    (source) => {
      const workbook = new DocenWorkbook();
      document.body.append(workbook);
      workbook.setContent({
        worksheets: [
          { name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "Before" }] }] },
          {
            name: "Bob's Data",
            rows: [
              { cells: [{ reference: "B1", value: 7 }] },
              { cells: [{ reference: "B2", value: 4 }] },
            ],
          },
        ],
      });
      const root = workbook.shadowRoot!;
      const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
      vi.spyOn(grid, "getBoundingClientRect").mockReturnValue(new DOMRect(0, 0, 400, 200));
      const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
      const formula = root.querySelector<HTMLTextAreaElement>('[data-role="formula"]')!;
      const start = (): void => {
        if (source === "cell")
          canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "=", bubbles: true }));
        const field = root.querySelector<HTMLInputElement>("input.editor") ?? formula;
        field.focus();
        field.value = "=SUM()";
        field.setSelectionRange(5, 5);
        const tab = root.querySelector<HTMLButtonElement>('[data-sheet="1"]')!;
        expect(
          tab.dispatchEvent(
            new PointerEvent("pointerdown", { bubbles: true, button: 0, cancelable: true }),
          ),
        ).toBe(false);
        tab.click();
        expect(workbook.activeSheet?.name).toBe("Bob's Data");
        expect(root.activeElement).toBe(formula);
        expect(formula.value).toBe("=SUM()");
        for (const [type, clientY] of [
          ["pointerdown", 30],
          ["pointermove", 50],
          ["pointerup", 50],
        ] as const) {
          canvas.dispatchEvent(
            new PointerEvent(type, {
              bubbles: true,
              button: 0,
              pointerId: 1,
              clientX: 160,
              clientY,
            }),
          );
        }
        canvas.click();
        expect(formula.value).toBe("=SUM('Bob''s Data'!B1:B2)");
        expect(workbook.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]?.value).toBe("Before");
      };
      start();
      formula.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
      expect(workbook.activeSheet?.name).toBe("Sheet1");
      expect(formula.value).toBe("Before");
      start();
      formula.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
      expect(workbook.activeSheet?.name).toBe("Sheet1");
      expect(workbook.activeSheet?.rows?.[0]?.cells?.[0]).toMatchObject({
        reference: "A1",
        formula: "SUM('Bob''s Data'!B1:B2)",
        value: 11,
      });
      expect(workbook.getContent()?.worksheets?.[1]?.rows?.[0]?.cells).toEqual([
        { reference: "B1", value: 7 },
      ]);
      workbook.remove();
    },
  );

  it("commits a non-formula draft to the original cell when switching worksheets", () => {
    const workbook = new DocenWorkbook();
    document.body.append(workbook);
    workbook.setContent({ worksheets: [{ name: "Sheet1" }, { name: "Sheet2" }] });
    const root = workbook.shadowRoot!;
    const formula = root.querySelector<HTMLTextAreaElement>('[data-role="formula"]')!;
    formula.focus();
    formula.value = "Draft";
    const tab = root.querySelector<HTMLButtonElement>('[data-sheet="1"]')!;
    expect(
      tab.dispatchEvent(
        new PointerEvent("pointerdown", { bubbles: true, button: 0, cancelable: true }),
      ),
    ).toBe(false);
    tab.click();

    expect(workbook.activeSheet?.name).toBe("Sheet2");
    expect(workbook.activeSheet?.rows).toBeUndefined();
    expect(workbook.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toMatchObject({
      reference: "A1",
      value: "Draft",
    });
    workbook.remove();
  });

  it("saves a pending cross-sheet formula in its original cell", async () => {
    const workbook = new DocenWorkbook();
    document.body.append(workbook);
    workbook.setContent({
      worksheets: [
        { name: "Sheet1" },
        { name: "Sheet2", rows: [{ cells: [{ reference: "B1", value: 7 }] }] },
      ],
    });
    const root = workbook.shadowRoot!;
    const formula = root.querySelector<HTMLTextAreaElement>('[data-role="formula"]')!;
    formula.focus();
    formula.value = "=";
    formula.setSelectionRange(1, 1);
    root.querySelector<HTMLButtonElement>('[data-sheet="1"]')!.click();
    formula.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }));
    expect(formula.value).toBe("='Sheet2'!B1");

    const saved = await parseWorkbook(await workbook.saveXLSX());
    expect(saved.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toMatchObject({
      reference: "A1",
      formula: { formula: "'Sheet2'!B1" },
      value: 7,
    });
    expect(workbook.activeSheet?.name).toBe("Sheet1");
    workbook.remove();
  });

  it("starts multiline editing with Alt+Enter in an empty cell", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
    const input = editor.shadowRoot?.querySelector<HTMLInputElement>("input.editor");
    input?.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Enter", altKey: true, bubbles: true }),
    );

    expect(editor.shadowRoot?.querySelector<HTMLTextAreaElement>("textarea.editor")?.value).toBe(
      "\n",
    );
    expect(editor.getContent()?.worksheets?.[0]?.rows).toBeUndefined();
    editor.remove();
  });

  it("keeps the active cell when committing an in-cell edit with Ctrl+Enter", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });

    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "4", bubbles: true }));
    const input = editor.shadowRoot?.querySelector<HTMLInputElement>(".editor");
    input?.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Enter", ctrlKey: true, bubbles: true }),
    );

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toMatchObject({
      reference: "A1",
      value: 4,
    });
    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe(
      "A1",
    );
    editor.remove();
  });

  it("moves up after committing a formula-bar edit with Shift+Enter", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A2", value: "before" }] }] }],
    });
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "A2";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    formula!.value = "after";
    formula!.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Enter", shiftKey: true, bubbles: true }),
    );

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells?.[0]?.value).toBe("after");
    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe(
      "A1",
    );
    editor.remove();
  });

  it("uses cell alignment when entering the in-place editor", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            {
              cells: [
                { reference: "A1", value: 12 },
                { reference: "B1", value: "12" },
                { reference: "C1", value: true },
                { reference: "D1", value: 12, style: { alignment: { horizontal: "left" } } },
                { reference: "E1", formula: "6+6", value: 12 },
              ],
            },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    for (const [address, align] of [
      ["A1", "right"],
      ["B1", "left"],
      ["C1", "center"],
      ["D1", "left"],
      ["E1", "left"],
    ] as const) {
      name.value = address;
      name.dispatchEvent(new Event("change", { bubbles: true }));
      canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
      const input = root.querySelector<HTMLInputElement>("input.editor")!;
      expect(input.style.textAlign).toBe(align);
      input.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    }
    editor.remove();
  });

  it("uses a multiline editor for wrapped cell text and preserves line breaks", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            {
              cells: [
                {
                  reference: "A1",
                  value: "first\nsecond",
                  style: { alignment: { wrapText: true } },
                },
              ],
            },
          ],
        },
      ],
    });

    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
    const input = editor.shadowRoot?.querySelector<HTMLTextAreaElement>(".editor");
    expect(input?.value).toBe("first\nsecond");
    input!.value = "updated\ntext";
    input!.setSelectionRange(8, 8);
    input!.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Enter", altKey: true, bubbles: true }),
    );
    expect(editor.shadowRoot?.querySelector(".editor")).toBe(input);
    expect(input?.value).toBe("updated\n\ntext");
    input!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]?.value).toBe(
      "updated\n\ntext",
    );
    editor.remove();
  });

  it("places the caret on the clicked visual line of multiline cell text", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            {
              height: 40,
              cells: [
                {
                  reference: "A1",
                  value: "first\nsecond",
                  style: { alignment: { wrapText: true } },
                },
              ],
            },
          ],
        },
      ],
    });
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });
    vi.spyOn(HTMLTextAreaElement.prototype, "getBoundingClientRect").mockReturnValue({
      x: 42,
      y: 20,
      top: 20,
      right: 106,
      bottom: 60,
      left: 42,
      width: 64,
      height: 40,
      toJSON: () => ({}),
    });

    canvas?.dispatchEvent(new MouseEvent("dblclick", { clientX: 100, clientY: 50 }));

    expect(
      editor.shadowRoot?.querySelector<HTMLTextAreaElement>("textarea.editor")?.selectionStart,
    ).toBe("first\nsecond".length);
    editor.remove();
  });

  it("commits with Tab and moves across columns", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });

    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
    const input = editor.shadowRoot?.querySelector<HTMLInputElement>(".editor");
    input!.value = "value";
    input!.dispatchEvent(new KeyboardEvent("keydown", { key: "Tab", bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toMatchObject({
      reference: "A1",
      value: "value",
    });
    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe(
      "B1",
    );
    editor.remove();
  });

  it("clears the selected cell with Delete and restores it with undo", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "value" }] }] }],
    });

    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "Delete", bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells).toEqual([{ reference: "A1" }]);

    editor.shadowRoot?.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells).toEqual([
      { reference: "A1", value: "value" },
    ]);
    editor.remove();
  });

  it("clears every selected area without removing cell formatting", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            {
              cells: [{ reference: "A1", value: "first", style: { font: { bold: true } } }],
            },
            {
              rowNumber: 2,
              cells: [
                { reference: "A2", value: "untouched" },
                { reference: "B2", value: "second", style: { fill: { type: "solid" } } },
              ],
            },
          ],
        },
      ],
    });

    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "A1,B2";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    editor.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.dispatchEvent(new KeyboardEvent("keydown", { key: "Delete", bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells).toEqual([
      { reference: "A1", style: { font: { bold: true } } },
    ]);
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells).toEqual([
      { reference: "A2", value: "untouched" },
      { reference: "B2", style: { fill: { type: "solid" } } },
    ]);

    editor.shadowRoot?.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells).toEqual([
      { reference: "A1", value: "first", style: { font: { bold: true } } },
    ]);
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells).toEqual([
      { reference: "A2", value: "untouched" },
      { reference: "B2", value: "second", style: { fill: { type: "solid" } } },
    ]);
    editor.remove();
  });

  it.each(["formula", "grid"])(
    "fills a multi-cell selection from the %s with Ctrl+Enter as one undo step",
    (source) => {
      const editor = new DocenWorkbook();
      document.body.append(editor);
      editor.setContent({ worksheets: [{ name: "Sheet1" }] });
      const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
      const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
      name!.value = "A1:A2";
      name!.dispatchEvent(new Event("change", { bubbles: true }));
      const canvas = editor.shadowRoot!.querySelector<HTMLElement>('[data-role="canvas"]')!;
      if (source === "grid")
        canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
      const input =
        source === "grid"
          ? editor.shadowRoot!.querySelector<HTMLInputElement>(".editor")!
          : formula!;
      input.value = "=ROW()";
      input.dispatchEvent(
        new KeyboardEvent("keydown", { key: "Enter", ctrlKey: true, bubbles: true }),
      );

      expect(editor.getContent()?.worksheets?.[0]?.rows).toEqual([
        { rowNumber: 1, cells: [{ reference: "A1", formula: "ROW()", value: 1 }] },
        { rowNumber: 2, cells: [{ reference: "A2", formula: "ROW()", value: 2 }] },
      ]);
      expect(editor.shadowRoot!.querySelector(".editor")).toBeNull();
      canvas.dispatchEvent(
        new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }),
      );
      expect(editor.getContent()?.worksheets?.[0]?.rows).toBeUndefined();
      editor.remove();
    },
  );

  it("shifts lowercase formula references when filling a selection", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    name!.value = "A1:A2";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    formula!.value = "=b1";
    formula!.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Enter", ctrlKey: true, bubbles: true }),
    );

    expect(
      editor.getContent()?.worksheets?.[0]?.rows?.map((row) => row.cells?.[0]?.formula),
    ).toEqual(["B1", "B2"]);
    editor.remove();
  });

  it("formats blank cells throughout a large range as a single undoable edit", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      editor.setContent({ worksheets: [{ name: "Sheet1" }] });
      const root = editor.shadowRoot!;
      const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
      name.value = "B2:C5002";
      name.dispatchEvent(new Event("change", { bubbles: true }));
      root.dispatchEvent(new CustomEvent("command", { detail: { event: "percent-style" } }));
      const rows = editor.activeSheet?.rows;
      expect(rows).toHaveLength(5001);
      expect(rows?.at(-1)?.cells?.at(-1)).toMatchObject({
        reference: "C5002",
        style: { numFmt: "0%" },
      });
      root
        .querySelector('[data-role="canvas"]')!
        .dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }));
      expect(editor.activeSheet?.rows).toBeUndefined();
    } finally {
      editor.remove();
    }
  });

  it("fills every cell in a large sparse selection and rejects an oversized fill atomically", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    const formula = root.querySelector<HTMLTextAreaElement>('[data-role="formula"]')!;
    const fill = (range: string, value: string): void => {
      name.value = range;
      name.dispatchEvent(new Event("change", { bubbles: true }));
      formula.value = value;
      formula.dispatchEvent(
        new KeyboardEvent("keydown", { key: "Enter", ctrlKey: true, bubbles: true }),
      );
    };
    fill("A1:CV101", "12");
    const rows = editor.activeSheet!.rows!;
    expect(rows).toHaveLength(101);
    expect(
      rows.every(
        (row) => row.cells?.length === 100 && row.cells.every((cell) => cell.value === 12),
      ),
    ).toBe(true);
    fill("A1:XFD1048576", "36");
    expect(rows[0]?.cells?.[0]?.value).toBe(12);
    expect(root.querySelector("docen-status-bar")?.getAttribute("message")).toContain("100,000");
    root
      .querySelector<HTMLElement>('[data-role="canvas"]')!
      .dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }));
    expect(editor.activeSheet?.rows).toBeUndefined();
    editor.remove();
  });

  it("shifts whole-column formula references when filling a selection", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    name!.value = "A1:B1";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    formula!.value = "=SUM(A:A)";
    formula!.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Enter", ctrlKey: true, bubbles: true }),
    );

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells).toEqual([
      { reference: "A1", formula: "SUM(A:A)" },
      { reference: "B1", formula: "SUM(B:B)" },
    ]);
    editor.remove();
  });

  it("extends row-header selection while dragging across rows", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        { name: "Sheet1", rows: [{ rowNumber: 2, cells: [{ reference: "A2", value: "x" }] }] },
      ],
    });
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });
    canvas?.dispatchEvent(
      new PointerEvent("pointerdown", {
        bubbles: true,
        button: 0,
        pointerId: 1,
        clientX: 20,
        clientY: 30,
      }),
    );
    canvas?.dispatchEvent(
      new PointerEvent("pointermove", {
        bubbles: true,
        buttons: 1,
        pointerId: 1,
        clientX: 20,
        clientY: 50,
      }),
    );
    canvas?.dispatchEvent(
      new PointerEvent("pointerup", { bubbles: true, pointerId: 1, clientX: 20, clientY: 50 }),
    );

    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    expect(name?.value).toBe("A1:XFD2");
    editor.remove();
  });

  it("supports Shift and Ctrl selection on worksheet headers", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas?.dispatchEvent(
      new PointerEvent("pointerdown", { bubbles: true, button: 0, clientX: 74, clientY: 10 }),
    );
    canvas?.dispatchEvent(
      new PointerEvent("pointerdown", {
        bubbles: true,
        button: 0,
        clientX: 138,
        clientY: 10,
        shiftKey: true,
      }),
    );
    expect(name?.value).toBe("A1:B1048576");
    canvas?.dispatchEvent(
      new PointerEvent("pointerdown", {
        bubbles: true,
        button: 0,
        clientX: 202,
        clientY: 10,
        ctrlKey: true,
      }),
    );
    expect(name?.value).toBe("C1:C1048576,A1:B1048576");
    editor.remove();
  });

  it("removes and adds cells with Ctrl-click and Ctrl-drag without editing deselected cells", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      editor.setContent({
        worksheets: [
          {
            rows: [
              { cells: [{ reference: "A1", value: "clear" }] },
              { cells: [{ reference: "B2", value: "keep" }] },
              { cells: [{ reference: "A3", value: "keep" }] },
            ],
          },
        ],
      });
      const canvas = editor.shadowRoot!.querySelector<HTMLElement>('[data-role="canvas"]')!;
      const grid = editor.shadowRoot!.querySelector<HTMLElement>('[data-role="grid"]')!;
      const name = editor.shadowRoot!.querySelector<HTMLInputElement>('[data-role="name"]')!;
      const formula =
        editor.shadowRoot!.querySelector<HTMLTextAreaElement>('[data-role="formula"]')!;
      vi.spyOn(grid, "getBoundingClientRect").mockReturnValue(new DOMRect(0, 0, 800, 600));

      function pointer(type: string, clientX: number, clientY: number, ctrlKey = false): void {
        canvas.dispatchEvent(
          new PointerEvent(type, {
            bubbles: true,
            button: 0,
            buttons: type === "pointerup" ? 0 : 1,
            clientX,
            clientY,
            ctrlKey,
          }),
        );
      }

      pointer("pointerdown", 64, 35);
      pointer("pointermove", 245, 77);
      pointer("pointerup", 245, 77);
      expect(name.value).toBe("A1:C3");
      expect(formula.value).toBe("clear");

      pointer("pointerdown", 150, 57, true);
      pointer("pointerup", 150, 57, true);
      expect(name.value).toBe("A1:C1,A2,C2,A3:C3");
      expect(formula.value).toBe("clear");

      pointer("pointerdown", 64, 77, true);
      pointer("pointermove", 150, 77, true);
      expect(name.value).toBe("A1:C1,A2,C2,C3");
      pointer("pointermove", 64, 77, true);
      expect(name.value).toBe("A1:C1,A2,C2,B3:C3");
      pointer("pointerup", 64, 77, true);

      pointer("pointerdown", 150, 57, true);
      pointer("pointermove", 245, 57, true);
      pointer("pointerup", 245, 57, true);
      expect(name.value).toBe("B2:C2,A1:C1,A2,B3:C3");
      expect(formula.value).toBe("keep");

      pointer("pointerdown", 150, 57, true);
      pointer("pointerup", 150, 57, true);
      canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "Delete", bubbles: true }));
      const cells = editor.getContent()?.worksheets?.[0]?.rows?.flatMap((row) => row.cells ?? []);
      expect(cells?.find((cell) => cell.reference === "A1")?.value).toBeUndefined();
      expect(cells?.find((cell) => cell.reference === "B2")?.value).toBe("keep");
      expect(cells?.find((cell) => cell.reference === "A3")?.value).toBe("keep");
    } finally {
      editor.remove();
    }
  });

  it("preserves discontiguous rows when Ctrl-dragging a row header", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas?.dispatchEvent(
      new PointerEvent("pointerdown", { bubbles: true, button: 0, clientX: 20, clientY: 30 }),
    );
    canvas?.dispatchEvent(
      new PointerEvent("pointerdown", {
        bubbles: true,
        button: 0,
        ctrlKey: true,
        clientX: 20,
        clientY: 70,
      }),
    );
    canvas?.dispatchEvent(
      new PointerEvent("pointermove", {
        bubbles: true,
        buttons: 1,
        clientX: 20,
        clientY: 90,
      }),
    );

    expect(name?.value).toBe("A3:XFD4,A1:XFD1");
    editor.remove();
  });

  it.each([
    {
      points: [
        [20, 30],
        [20, 50],
        [20, 70],
      ],
      expected: "A1:XFD1,A3:XFD3",
    },
    {
      points: [
        [74, 10],
        [138, 10],
        [202, 10],
      ],
      expected: "A1:A1048576,C1:C1048576",
    },
  ])(
    "subtracts a header from a larger row or column selection ($expected)",
    ({ points, expected }) => {
      const editor = new DocenWorkbook();
      document.body.append(editor);
      try {
        editor.setContent({ worksheets: [{ name: "Sheet1" }] });
        const root = editor.shadowRoot!;
        const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
        const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
        const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
        vi.spyOn(grid, "getBoundingClientRect").mockReturnValue(new DOMRect(0, 0, 800, 600));

        function pointer(type: string, [clientX, clientY]: number[], ctrlKey = false): void {
          canvas.dispatchEvent(
            new PointerEvent(type, {
              bubbles: true,
              buttons: type === "pointerup" ? 0 : 1,
              clientX,
              clientY,
              ctrlKey,
            }),
          );
        }

        const [first, middle, last] = points;
        pointer("pointerdown", first!);
        pointer("pointermove", last!);
        pointer("pointerup", last!);
        pointer("pointerdown", middle!, true);
        pointer("pointerup", middle!, true);

        expect(name.value).toBe(expected);
      } finally {
        editor.remove();
      }
    },
  );

  it.each([
    { adjacentColumn: "A", stop: "gap" },
    { adjacentColumn: "C", stop: "content" },
  ])(
    "double-clicks the fill handle next to $adjacentColumn and stops at $stop",
    async ({ adjacentColumn, stop }) => {
      const editor = new DocenWorkbook();
      document.body.append(editor);
      try {
        editor.setContent({
          worksheets: [
            {
              name: "Sheet1",
              rows: [
                {
                  rowNumber: 1,
                  cells: [
                    { reference: `${adjacentColumn}1`, value: 10 },
                    { reference: "B1", formula: `${adjacentColumn}1+$E$1` },
                    { reference: "E1", value: 1 },
                  ],
                },
                { rowNumber: 5, cells: [{ reference: `${adjacentColumn}5`, value: 30 }] },
                { rowNumber: 3, cells: [{ reference: `${adjacentColumn}3`, value: 0 }] },
                {
                  rowNumber: 4,
                  cells:
                    stop === "content"
                      ? [
                          { reference: `${adjacentColumn}4`, value: 20 },
                          { reference: "B4", value: "keep" },
                        ]
                      : [{ reference: `${adjacentColumn}4`, style: { font: { bold: true } } }],
                },
                { rowNumber: 2, cells: [{ reference: `${adjacentColumn}2`, value: 11 }] },
              ],
            },
          ],
        });
        const root = editor.shadowRoot!;
        const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
        const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
        const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
        vi.spyOn(grid, "getBoundingClientRect").mockReturnValue(new DOMRect(0, 0, 800, 600));
        name.value = "B1";
        name.dispatchEvent(new Event("change", { bubbles: true }));
        grid.scrollLeft = 0;
        grid.scrollTop = 0;
        const change = vi.fn();
        editor.addEventListener("docen:change", change);
        const cells = () =>
          editor.getContent()?.worksheets?.[0]?.rows?.flatMap((row) => row.cells ?? []);
        const filled = [
          { reference: "B2", formula: `${adjacentColumn}2+$E$1`, value: 12 },
          { reference: "B3", formula: `${adjacentColumn}3+$E$1`, value: 1 },
        ];

        canvas.dispatchEvent(new MouseEvent("dblclick", { clientX: 187, clientY: 40 }));
        expect(cells()).toEqual(expect.arrayContaining(filled));
        expect(cells()?.find((cell) => cell.reference === "B4")?.value).toBe(
          stop === "content" ? "keep" : undefined,
        );
        expect(cells()?.some((cell) => cell.reference === "B5")).toBe(false);
        expect(root.querySelector("input.editor")).toBeNull();
        expect(name.value).toBe("B1:B3");
        expect(change).toHaveBeenCalledTimes(1);

        canvas.dispatchEvent(
          new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }),
        );
        expect(cells()?.some((cell) => cell.reference === "B2" || cell.reference === "B3")).toBe(
          false,
        );
        expect(name.value).toBe("B1");
        canvas.dispatchEvent(
          new KeyboardEvent("keydown", { key: "y", ctrlKey: true, bubbles: true }),
        );
        expect(cells()).toEqual(expect.arrayContaining(filled));
        expect(name.value).toBe("B1:B3");

        await editor.openXLSX(await editor.saveXLSX());
        expect(cells()).toEqual(
          expect.arrayContaining(
            filled.map((cell) =>
              expect.objectContaining({ ...cell, formula: { formula: cell.formula } }),
            ),
          ),
        );
      } finally {
        editor.remove();
      }
    },
  );

  it.each([
    { source: "B1", target: "C1", startY: 40, targetX: 236, targetY: 30, formula: "B1+$D$1" },
    { source: "B2", target: "B3", startY: 60, targetX: 166, targetY: 70, formula: "A3+$D$1" },
  ])("fills from shared formula cell $source as an independent formula", async (example) => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      editor.setContent({
        worksheets: [
          {
            name: "Data",
            rows: [
              {
                cells: [
                  { reference: "A1", value: 10 },
                  {
                    reference: "B1",
                    formula: {
                      formula: "A1+$D$1",
                      type: "shared",
                      reference: "B1:B2",
                      sharedIndex: 4,
                    },
                  },
                  { reference: "D1", value: 1 },
                ],
              },
              {
                cells: [
                  { reference: "A2", value: 20 },
                  { reference: "B2", formula: { formula: "", type: "shared", sharedIndex: 4 } },
                ],
              },
              { cells: [{ reference: "A3", value: 30 }] },
            ],
          },
        ],
      });
      const root = editor.shadowRoot!;
      const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
      const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
      const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
      vi.spyOn(grid, "getBoundingClientRect").mockReturnValue(new DOMRect(0, 0, 800, 600));
      name.value = example.source;
      name.dispatchEvent(new Event("change", { bubbles: true }));
      canvas.dispatchEvent(
        new PointerEvent("pointerdown", { clientX: 187, clientY: example.startY, buttons: 1 }),
      );
      canvas.dispatchEvent(
        new PointerEvent("pointermove", {
          clientX: example.targetX,
          clientY: example.targetY,
          buttons: 1,
        }),
      );
      canvas.dispatchEvent(
        new PointerEvent("pointerup", { clientX: example.targetX, clientY: example.targetY }),
      );
      const cell = (reference: string) =>
        editor
          .getContent()
          ?.worksheets?.[0]?.rows?.flatMap((row) => row.cells ?? [])
          .find((entry) => entry.reference === reference);
      expect(cell(example.target)?.formula).toBe(example.formula);
      await editor.openXLSX(await editor.saveXLSX());
      expect(cell(example.target)?.formula).toEqual({ formula: example.formula });
      expect(cell("B1")?.formula).toMatchObject({
        type: "shared",
        sharedIndex: 4,
        reference: "B1:B2",
      });
      expect(cell("B2")?.formula).toMatchObject({ type: "shared", sharedIndex: 4 });
    } finally {
      editor.remove();
    }
  });

  it("leaves every target unchanged when a fill cannot resolve a shared formula", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      editor.setContent({
        worksheets: [
          {
            name: "Data",
            rows: [
              {
                cells: [
                  { reference: "A1", value: 10 },
                  { reference: "B1", formula: { formula: "", type: "shared", sharedIndex: 4 } },
                ],
              },
              { cells: [{ reference: "A2", value: 20 }] },
            ],
          },
        ],
      });
      const root = editor.shadowRoot!;
      const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
      const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
      const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
      vi.spyOn(grid, "getBoundingClientRect").mockReturnValue(new DOMRect(0, 0, 800, 600));
      name.value = "A1:B1";
      name.dispatchEvent(new Event("change", { bubbles: true }));
      const before = editor.getContent();
      const change = vi.fn();
      editor.addEventListener("docen:change", change);

      canvas.dispatchEvent(
        new PointerEvent("pointerdown", { clientX: 187, clientY: 40, buttons: 1 }),
      );
      canvas.dispatchEvent(
        new PointerEvent("pointermove", { clientX: 166, clientY: 50, buttons: 1 }),
      );
      canvas.dispatchEvent(new PointerEvent("pointerup", { clientX: 166, clientY: 50 }));

      expect(editor.getContent()).toEqual(before);
      expect(change).not.toHaveBeenCalled();
      expect(root.querySelector("docen-status-bar")?.getAttribute("message")).toBe(
        "Cannot fill a cell with an unsupported formula.",
      );
    } finally {
      editor.remove();
    }
  });

  it.each<{ reason: string; sheet: WorksheetOptions; message: string }>([
    {
      reason: "a locked target on a protected worksheet",
      sheet: {
        name: "Data",
        protection: { sheet: true },
        rows: [
          { cells: [{ reference: "A1", value: 10 }] },
          { cells: [{ reference: "A2", value: 20, style: { protection: { locked: false } } }] },
          { cells: [{ reference: "A3", value: 30 }] },
        ],
      },
      message: "Cannot change a locked cell on a protected worksheet.",
    },
    {
      reason: "an array formula follower",
      sheet: {
        name: "Data",
        rows: [
          { cells: [{ reference: "A1", value: 10 }] },
          {
            cells: [
              {
                reference: "A2",
                formula: { formula: "{20;30}", type: "array", reference: "A2:A3" },
              },
            ],
          },
          { cells: [{ reference: "A3", value: 30 }] },
        ],
      },
      message: "Cannot change part of an array formula.",
    },
  ])("rejects an entire fill that intersects $reason", ({ sheet, message }) => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      editor.setContent({ worksheets: [sheet] });
      const root = editor.shadowRoot!;
      const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
      const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
      vi.spyOn(grid, "getBoundingClientRect").mockReturnValue(new DOMRect(0, 0, 800, 600));
      const before = editor.getContent();
      canvas.dispatchEvent(
        new PointerEvent("pointerdown", { clientX: 123, clientY: 40, buttons: 1 }),
      );
      canvas.dispatchEvent(
        new PointerEvent("pointermove", { clientX: 100, clientY: 70, buttons: 1 }),
      );
      canvas.dispatchEvent(new PointerEvent("pointerup", { clientX: 100, clientY: 70 }));
      expect(editor.getContent()).toEqual(before);
      expect(root.querySelector("docen-status-bar")?.getAttribute("message")).toBe(message);
    } finally {
      editor.remove();
    }
  });

  it("fills across continuous adjacent rows whose data starts below and switches sides", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      editor.setContent({
        worksheets: [
          {
            name: "Sheet1",
            rows: [
              { cells: [{ reference: "B1", value: 100 }] },
              { cells: [{ reference: "A2", value: false }] },
              { cells: [{ reference: "C3", value: 3 }] },
              { cells: [{ reference: "C4", formula: '""' }] },
              { cells: [{ reference: "D5", value: 5 }] },
            ],
          },
        ],
      });
      const root = editor.shadowRoot!;
      const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
      const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
      const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
      vi.spyOn(grid, "getBoundingClientRect").mockReturnValue(new DOMRect(0, 0, 800, 600));
      name.value = "B1";
      name.dispatchEvent(new Event("change", { bubbles: true }));
      canvas.dispatchEvent(new MouseEvent("dblclick", { clientX: 187, clientY: 40 }));
      expect(name.value).toBe("B1:B4");
      expect(
        editor.activeSheet?.rows
          ?.flatMap((row) => row.cells ?? [])
          .filter((cell) => cell.reference?.startsWith("B")),
      ).toEqual([
        { reference: "B1", value: 100 },
        { reference: "B2", value: 100 },
        { reference: "B3", value: 100 },
        { reference: "B4", value: 100 },
      ]);
    } finally {
      editor.remove();
    }
  });

  it("writes XLSX cells in coordinate order without moving implicit coordinates", async () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    try {
      editor.setContent({
        worksheets: [
          {
            name: "Sheet1",
            rows: [
              { rowNumber: 7, cells: [{ reference: "D7", value: 4 }, { value: 2 }] },
              { cells: [{ value: "second row" }] },
              {
                rowNumber: 6,
                cells: [
                  { reference: "AA6", value: "AA" },
                  { reference: "Z6", value: "Z" },
                ],
              },
            ],
          },
        ],
      });
      const source = editor.getContent();
      const reopened = await parseWorkbook(await editor.saveXLSX());
      expect(
        reopened.worksheets?.[0]?.rows?.map((row) => [
          row.rowNumber,
          row.cells?.map((cell) => [cell.reference, cell.value]),
        ]),
      ).toEqual([
        [2, [[undefined, "second row"]]],
        [
          6,
          [
            ["Z6", "Z"],
            ["AA6", "AA"],
          ],
        ],
        [
          7,
          [
            ["B7", 2],
            ["D7", 4],
          ],
        ],
      ]);
      expect(editor.getContent()).toEqual(source);
    } finally {
      editor.remove();
    }
  });

  it("fills a numeric series through the worksheet fill handle", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            {
              rowNumber: 1,
              cells: [
                { reference: "A1", value: 1 },
                { reference: "B1", value: 2 },
              ],
            },
          ],
        },
      ],
    });
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    name!.value = "A1:B1";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });
    grid!.scrollLeft = 0;
    grid!.scrollTop = 0;
    expect(name?.value).toBe("A1:B1");

    canvas?.dispatchEvent(
      new PointerEvent("pointerdown", {
        bubbles: true,
        button: 0,
        pointerId: 1,
        clientX: 187,
        clientY: 40,
      }),
    );
    expect(name?.value).toBe("A1:B1");
    canvas?.dispatchEvent(
      new PointerEvent("pointermove", {
        bubbles: true,
        buttons: 1,
        pointerId: 1,
        clientX: 300,
        clientY: 30,
      }),
    );
    canvas?.dispatchEvent(
      new PointerEvent("pointerup", {
        bubbles: true,
        pointerId: 1,
        clientX: 300,
        clientY: 30,
      }),
    );

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells).toEqual([
      { reference: "A1", value: 1 },
      { reference: "B1", value: 2 },
      { reference: "C1", value: 3 },
      { reference: "D1", value: 4 },
    ]);
    editor.remove();
  });

  it("continues a numbered text series horizontally with zero padding", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            {
              rowNumber: 1,
              cells: [
                { reference: "A1", value: "Item 01" },
                { reference: "B1", value: "Item 02" },
              ],
            },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
    name.value = "A1:B1";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    grid.scrollLeft = 0;
    grid.scrollTop = 0;
    vi.spyOn(grid, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas.dispatchEvent(
      new PointerEvent("pointerdown", {
        bubbles: true,
        button: 0,
        pointerId: 1,
        clientX: 187,
        clientY: 40,
      }),
    );
    canvas.dispatchEvent(
      new PointerEvent("pointermove", {
        bubbles: true,
        buttons: 1,
        pointerId: 1,
        clientX: 300,
        clientY: 30,
      }),
    );
    canvas.dispatchEvent(
      new PointerEvent("pointerup", { bubbles: true, pointerId: 1, clientX: 300, clientY: 30 }),
    );

    expect(
      editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.map((cell) => cell.value),
    ).toEqual(["Item 01", "Item 02", "Item 03", "Item 04"]);
    editor.remove();
  });

  it("continues a descending numbered text series vertically", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            { rowNumber: 1, cells: [{ reference: "A1", value: "Q3" }] },
            { rowNumber: 2, cells: [{ reference: "A2", value: "Q2" }] },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
    name.value = "A1:A2";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    Object.defineProperties(grid, {
      clientWidth: { configurable: true, value: 800 },
      clientHeight: { configurable: true, value: 600 },
      scrollLeft: { configurable: true, value: 0, writable: true },
      scrollTop: { configurable: true, value: 0, writable: true },
    });
    vi.spyOn(grid, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas.dispatchEvent(
      new PointerEvent("pointerdown", {
        bubbles: true,
        button: 0,
        pointerId: 1,
        clientX: 123,
        clientY: 60,
      }),
    );
    canvas.dispatchEvent(
      new PointerEvent("pointermove", {
        bubbles: true,
        buttons: 1,
        pointerId: 1,
        clientX: 123,
        clientY: 90,
      }),
    );
    canvas.dispatchEvent(
      new PointerEvent("pointerup", { bubbles: true, pointerId: 1, clientX: 123, clientY: 90 }),
    );

    expect(editor.getContent()?.worksheets?.[0]?.rows?.map((row) => row.cells?.[0]?.value)).toEqual(
      ["Q3", "Q2", "Q1", "Q0"],
    );
    editor.remove();
  });

  it("continues a date sequence through the worksheet fill handle", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          rows: [
            { rowNumber: 1, cells: [{ reference: "A1", value: new Date("2026-01-01T00:00:00Z") }] },
            { rowNumber: 2, cells: [{ reference: "A2", value: new Date("2026-01-03T00:00:00Z") }] },
          ],
        },
      ],
    });
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    name!.value = "A1:A2";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    Object.defineProperties(grid!, {
      clientWidth: { configurable: true, value: 800 },
      clientHeight: { configurable: true, value: 600 },
      scrollLeft: { configurable: true, value: 0, writable: true },
      scrollTop: { configurable: true, value: 0, writable: true },
    });
    vi.spyOn(grid!, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      right: 800,
      bottom: 600,
      left: 0,
      width: 800,
      height: 600,
      toJSON: () => ({}),
    });

    canvas?.dispatchEvent(
      new PointerEvent("pointerdown", {
        bubbles: true,
        button: 0,
        pointerId: 1,
        clientX: 123,
        clientY: 60,
      }),
    );
    canvas?.dispatchEvent(
      new PointerEvent("pointermove", {
        bubbles: true,
        buttons: 1,
        pointerId: 1,
        clientX: 123,
        clientY: 90,
      }),
    );
    canvas?.dispatchEvent(
      new PointerEvent("pointerup", { bubbles: true, pointerId: 1, clientX: 123, clientY: 90 }),
    );

    expect(editor.getContent()?.worksheets?.[0]?.rows?.map((row) => row.cells?.[0]?.value)).toEqual(
      [
        new Date("2026-01-01T00:00:00Z"),
        new Date("2026-01-03T00:00:00Z"),
        new Date("2026-01-05T00:00:00Z"),
        new Date("2026-01-07T00:00:00Z"),
      ],
    );
    editor.remove();
  });

  it("does not treat ribbon controls as cell editing targets", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });

    const open = editor.shadowRoot?.querySelector<HTMLButtonElement>('[data-action="open"]');
    open?.dispatchEvent(new KeyboardEvent("keydown", { key: "Delete", bubbles: true }));
    open?.dispatchEvent(new KeyboardEvent("keydown", { key: "x", bubbles: true }));

    expect(editor.shadowRoot?.querySelector(".editor")).toBeNull();
    expect(editor.getContent()?.worksheets?.[0]?.rows).toBeUndefined();
    editor.remove();
  });

  it("removes a newly created cell and row when the edit is undone", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });

    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    name!.value = "C4";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    formula!.value = "42";
    formula!.dispatchEvent(new Event("change", { bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.rows).toEqual([
      { rowNumber: 4, cells: [{ reference: "C4", value: 42 }] },
    ]);

    editor.shadowRoot?.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.rows).toBeUndefined();
    editor.shadowRoot?.querySelector<HTMLButtonElement>('[data-action="redo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.rows).toEqual([
      { rowNumber: 4, cells: [{ reference: "C4", value: 42 }] },
    ]);
    editor.remove();
  });

  it("discards the previous cell editor when replacing workbook content", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Old" }] });
    editor.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
    expect(editor.shadowRoot?.querySelector(".editor")).toBeTruthy();

    editor.setContent({ worksheets: [{ name: "New" }] });
    expect(editor.shadowRoot?.querySelector(".editor")).toBeNull();
    expect(editor.activeSheet?.name).toBe("New");
    editor.remove();
  });

  it("keeps worksheet tabs in workbook order", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "First" }, { name: "Second" }, { name: "Third" }],
    });

    const tabs = [...(editor.shadowRoot?.querySelectorAll<HTMLElement>("[data-sheet]") ?? [])];
    expect(tabs.map((tab) => tab.textContent)).toEqual(["First", "Second", "Third"]);
    editor.remove();
  });

  it("hides non-visible worksheets and activates the first visible sheet", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        { name: "Hidden", state: "hidden" },
        { name: "Visible", state: "visible" },
        { name: "VeryHidden", state: "veryHidden" },
      ],
    });

    expect(editor.activeSheet?.name).toBe("Visible");
    expect(
      [...editor.shadowRoot!.querySelectorAll<HTMLElement>("[data-sheet]")].map(
        (tab) => tab.textContent,
      ),
    ).toEqual(["Visible"]);
    editor.remove();
  });

  it("skips hidden rows and columns during keyboard navigation", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sheet1",
          columns: [{ min: 2, max: 2, hidden: true }],
          rows: [
            { rowNumber: 2, hidden: true },
            { rowNumber: 3, cells: [{ reference: "C3", value: "visible" }] },
          ],
        },
      ],
    });

    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe(
      "A3",
    );
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }));
    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe(
      "C3",
    );
    editor.remove();
  });

  it("visits visible merge anchors and cycles between discontiguous areas", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          mergeCells: [{ ref: "A1:B1" }],
          rows: [
            {
              cells: [
                { reference: "A1", value: "merge" },
                { reference: "C1", value: "right" },
                { reference: "E1", value: "island" },
              ],
            },
            { rowNumber: 2, hidden: true },
            {
              rowNumber: 3,
              cells: [
                { reference: "A3", value: "below" },
                { reference: "B3", value: "middle" },
                { reference: "C3", value: "end" },
              ],
            },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    const formula = root.querySelector<HTMLTextAreaElement>('[data-role="formula"]')!;
    name.value = "A1:C3,E1";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    for (const expected of ["right", "below", "middle", "end", "island", "merge"]) {
      canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "Tab", bubbles: true }));
      expect(formula.value).toBe(expected);
    }
    for (const expected of ["island", "end", "middle", "below", "right", "merge"]) {
      canvas.dispatchEvent(
        new KeyboardEvent("keydown", { key: "Tab", shiftKey: true, bubbles: true }),
      );
      expect(formula.value).toBe(expected);
    }
    canvas.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    expect(formula.value).toBe("below");
    editor.remove();
  });

  it("does not treat split coordinates as frozen rows or columns", () => {
    const content = {
      worksheets: [
        {
          name: "Split",
          freezePanes: { row: 200, col: 200, state: "split" as const },
          rows: [{ rowNumber: 100, cells: [{ reference: "A100", value: "value" }] }],
        },
      ],
    };
    const splitEditor = new DocenWorkbook();
    const regularEditor = new DocenWorkbook();
    document.body.append(splitEditor, regularEditor);
    try {
      splitEditor.setContent(content);
      regularEditor.setContent({
        worksheets: [
          {
            name: "Split",
            rows: [{ rowNumber: 100, cells: [{ reference: "A100", value: "value" }] }],
          },
        ],
      });

      const splitCanvas =
        splitEditor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
      const regularCanvas =
        regularEditor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
      expect(splitCanvas?.style.width).toBe(regularCanvas?.style.width);
      expect(splitCanvas?.style.height).toBe(regularCanvas?.style.height);
    } finally {
      splitEditor.remove();
      regularEditor.remove();
    }
  });

  it("renders sparse cells at the worksheet limit without walking the full grid", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Sparse",
          rows: [{ rowNumber: 1_048_576, cells: [{ reference: "XFD1048576", value: 1 }] }],
        },
      ],
    });

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toMatchObject({
      reference: "XFD1048576",
      value: 1,
    });
    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    name!.value = "XFD1048576";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    editor.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
    const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const editorTop =
      Number.parseFloat(
        editor.shadowRoot?.querySelector<HTMLInputElement>("input.editor")?.style.top ?? "NaN",
      ) -
      (grid?.scrollTop ?? 0) / (editor.getZoom() / 100);
    expect(editorTop).toBeGreaterThanOrEqual(0);
    expect(editorTop).toBeLessThan(600);
    editor.remove();
  });

  it.each([100, 150])(
    "positions the cell editor in the scrolled frozen pane at %i%% zoom",
    (zoom) => {
      const editor = new DocenWorkbook();
      document.body.append(editor);
      editor.setContent({
        worksheets: [
          {
            name: "Frozen",
            freezePanes: { row: 2, col: 2, state: "frozen" },
            rows: [{ rowNumber: 100, cells: [{ reference: "H100", value: "visible" }] }],
          },
        ],
      });
      const grid = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
      Object.defineProperties(grid!, {
        clientWidth: { configurable: true, value: 800 },
        clientHeight: { configurable: true, value: 600 },
      });
      editor.setZoom(zoom);
      const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
      name!.value = "H100";
      name!.dispatchEvent(new Event("change", { bubbles: true }));
      editor.shadowRoot
        ?.querySelector<HTMLElement>('[data-role="canvas"]')
        ?.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));

      const input = editor.shadowRoot?.querySelector<HTMLInputElement>("input.editor");
      const left = (Number.parseFloat(input?.style.left ?? "NaN") * zoom) / 100 - grid!.scrollLeft;
      const top = (Number.parseFloat(input?.style.top ?? "NaN") * zoom) / 100 - grid!.scrollTop;
      expect(left).toBeGreaterThanOrEqual(0);
      expect(left).toBeLessThan(800);
      expect(top).toBeGreaterThanOrEqual(0);
      expect(top).toBeLessThan(600);
      editor.remove();
    },
  );

  it("hits the visible scrolled column at the frozen pane boundary", () => {
    const workbook = new DocenWorkbook();
    document.body.append(workbook);
    workbook.setContent({
      worksheets: [{ name: "Frozen", freezePanes: { col: 1, state: "frozen" } }],
    });
    const root = workbook.shadowRoot!;
    const grid = root.querySelector<HTMLElement>('[data-role="grid"]')!;
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    vi.spyOn(grid, "getBoundingClientRect").mockReturnValue(new DOMRect(0, 0, 400, 200));
    grid.scrollLeft = 1000;
    const select = (clientX: number): string => {
      canvas.dispatchEvent(
        new PointerEvent("pointerdown", { bubbles: true, button: 0, clientX, clientY: 30 }),
      );
      return name.value;
    };

    expect(select(122)).toBe("A1");
    const visibleColumn = select(124);
    expect(visibleColumn).not.toMatch(/^[AB]1$/);
    expect(select(123)).toBe(visibleColumn);
    workbook.remove();
  });

  it("edits merged cells through their top-left cell and moves past the merged range", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          mergeCells: [{ ref: "A1:B2" }],
          rows: [{ cells: [{ reference: "A1", value: "anchor" }] }],
        },
      ],
    });

    const name = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    name!.value = "B2";
    name!.dispatchEvent(new Event("change", { bubbles: true }));
    expect(name!.value).toBe("A1");
    expect(formula!.value).toBe("anchor");

    formula!.value = "edited";
    formula!.dispatchEvent(new Event("change", { bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]?.value).toBe("edited");
    expect(editor.getContent()?.worksheets?.[0]?.rows?.[1]?.cells).toBeUndefined();

    editor.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
    expect(name!.value).toBe("A3");
    editor.remove();
  });

  it("sizes the cell editor to the full merged range", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          mergeCells: [{ ref: "A1:B2" }],
          rows: [{ cells: [{ reference: "A1", value: "anchor" }] }],
        },
      ],
    });

    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    canvas?.dispatchEvent(
      new PointerEvent("pointermove", { clientX: 188, clientY: 60, bubbles: true }),
    );
    expect(canvas?.style.cursor).toBe("crosshair");
    canvas?.dispatchEvent(
      new PointerEvent("pointermove", { clientX: 124, clientY: 40, bubbles: true }),
    );
    expect(canvas?.style.cursor).not.toBe("crosshair");
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));

    const input = canvas?.querySelector<HTMLInputElement>("input.editor");
    expect(input?.style.width).toBe("128px");
    expect(input?.style.height).toBe("40px");
    editor.remove();
  });

  it("edits worksheet comments through the shared comments pane", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          comments: [{ cell: "B2", author: "Alice", text: "Needs review" }],
        },
      ],
    });
    const pane = editor.shadowRoot?.querySelector<HTMLElement>("docen-comments-pane");
    expect(
      JSON.parse((pane as (HTMLElement & { comments?: string }) | null)?.comments ?? "[]"),
    ).toMatchObject([{ id: 0, author: "Alice", text: "Needs review" }]);

    pane?.dispatchEvent(
      new CustomEvent("comment:select", {
        bubbles: true,
        composed: true,
        detail: { id: 0 },
      }),
    );
    expect(editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]')?.value).toBe(
      "B2",
    );

    pane?.dispatchEvent(
      new CustomEvent("comment:update", {
        bubbles: true,
        composed: true,
        detail: { id: 0, text: "Reviewed" },
      }),
    );
    expect(editor.getContent()?.worksheets?.[0]?.comments?.[0]?.text).toBe("Reviewed");

    pane?.dispatchEvent(
      new CustomEvent("comment:delete", {
        bubbles: true,
        composed: true,
        detail: { id: 0 },
      }),
    );
    expect(editor.getContent()?.worksheets?.[0]?.comments).toBeUndefined();

    editor.shadowRoot?.querySelector<HTMLButtonElement>('[data-action="undo"]')?.click();
    expect(editor.getContent()?.worksheets?.[0]?.comments?.[0]?.text).toBe("Reviewed");

    editor.remove();
  });
});
