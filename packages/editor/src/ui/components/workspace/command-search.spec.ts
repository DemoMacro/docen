// @vitest-environment happy-dom
import { describe, expect, it } from "vitest";

import { availableCommands, disabledRibbonEvents, flattenCommands } from "./command-search";

describe("flattenCommands", () => {
  it("includes menu choices but not their non-action parent controls", () => {
    const commands = flattenCommands(
      [
        {
          id: "home",
          label: "Home",
          groups: [
            {
              id: "shapes",
              label: "Shapes",
              controls: [
                {
                  type: "menu",
                  event: "insert-shape",
                  label: "Shapes",
                  items: [
                    { text: "Rectangle", value: "rect" },
                    { text: "Ellipse", value: "ellipse" },
                  ],
                },
                { type: "button", event: "save", label: "Save" },
                { type: "button", event: "horizontal-align", value: "left", label: "Align Left" },
                { type: "button", event: "horizontal-align", value: "right", label: "Align Right" },
              ],
            },
          ],
        },
      ],
      null,
    );

    expect(commands.map(({ label, event, value }) => ({ label, event, value }))).toEqual([
      { label: "Rectangle", event: "insert-shape", value: "rect" },
      { label: "Ellipse", event: "insert-shape", value: "ellipse" },
      { label: "Save", event: "save", value: undefined },
      { label: "Align Left", event: "horizontal-align", value: "left" },
      { label: "Align Right", event: "horizontal-align", value: "right" },
    ]);
  });

  it("can remove commands disabled by the live host state", () => {
    const commands = flattenCommands(
      [
        {
          id: "home",
          label: "Home",
          groups: [
            {
              id: "actions",
              label: "Actions",
              controls: [
                { type: "button", event: "available", label: "Available" },
                { type: "button", event: "disabled", label: "Disabled" },
              ],
            },
          ],
        },
      ],
      null,
    );

    expect(availableCommands(commands, new Set(["disabled"])).map(({ event }) => event)).toEqual([
      "available",
    ]);
  });

  it("keeps an event available while any ribbon control for it is enabled", () => {
    const root = document.createElement("div");
    root.innerHTML = `
      <button event="shared" disabled></button>
      <button event="shared"></button>
      <button event="disabled" disabled></button>
    `;

    expect(disabledRibbonEvents(root)).toEqual(["disabled"]);
  });
});
