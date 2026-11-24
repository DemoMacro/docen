import { describe, expect, it, vi } from "vitest";

import { handleTextEditorKeyDown } from "./text-editor-keys";

const keyEvent = (key: string, isComposing = false) => ({
  key,
  isComposing,
  stopPropagation: vi.fn(),
});

describe("handleTextEditorKeyDown", () => {
  it.each(["Tab", "Enter", "Backspace", "Escape"])(
    "leaves %s to the input method before table commands run",
    (key) => {
      const exit = vi.fn();
      expect(handleTextEditorKeyDown(keyEvent(key, true), false, exit)).toBe(true);
      expect(exit).not.toHaveBeenCalled();
    },
  );
  it("defers Escape while IME composition owns the key", () => {
    const event = keyEvent("Escape");
    const exit = vi.fn();

    handleTextEditorKeyDown(event, true, exit);

    expect(event.stopPropagation).toHaveBeenCalled();
    expect(exit).not.toHaveBeenCalled();
  });

  it("commits and exits Escape after composition ends", () => {
    const event = keyEvent("Escape");
    const exit = vi.fn();

    handleTextEditorKeyDown(event, false, exit);

    expect(event.stopPropagation).toHaveBeenCalled();
    expect(exit).toHaveBeenCalled();
  });

  it("keeps ordinary keys in the editor without exiting", () => {
    const event = keyEvent("n");
    const exit = vi.fn();

    handleTextEditorKeyDown(event, false, exit);

    expect(event.stopPropagation).toHaveBeenCalled();
    expect(exit).not.toHaveBeenCalled();
  });
});
