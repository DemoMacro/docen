import { applyTheme, DocenWorkbook, registerComponents } from "@docen/editor";

const workbook = document.querySelector<DocenWorkbook>("docen-workbook");
if (!workbook) throw new Error("Workbook editor element is missing");

// Seed the demo locale before components register; an explicit page locale wins.
document.documentElement.lang ||= navigator.language || "en";
void registerComponents().then(() => {
  applyTheme("light");
  workbook.setContent({
    worksheets: [
      {
        name: "Sheet1",
        rows: [
          {
            cells: [
              { reference: "A1", value: "Item" },
              { reference: "B1", value: "Amount" },
            ],
          },
          {
            cells: [
              { reference: "A2", value: "Example" },
              { reference: "B2", value: 42 },
            ],
          },
          {
            cells: [
              { reference: "A3", value: "Total" },
              { reference: "B3", formula: "SUM(B2)", value: 42 },
            ],
          },
        ],
      },
    ],
  });
});
