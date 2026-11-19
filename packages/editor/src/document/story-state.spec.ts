import { describe, expect, it } from "vitest";

import {
  pageNumberStoryKind,
  storyAnchorPageAfterLayout,
  storyStatusLocation,
} from "./story-state";

describe("storyAnchorPageAfterLayout", () => {
  it("keeps a story on the same section when earlier content adds pages", () => {
    expect(storyAnchorPageAfterLayout([0, 0, 1, 1], [0, 0, 0, 1, 1], 1, 2)).toBe(3);
  });

  it("keeps the page offset inside the section when the section moves", () => {
    expect(storyAnchorPageAfterLayout([0, 0, 1, 1], [0, 1, 1], 1, 3)).toBe(2);
  });

  it("clamps an anchor when the section becomes shorter", () => {
    expect(storyAnchorPageAfterLayout([0, 1, 1, 1], [0, 1], 1, 3)).toBe(1);
  });
});

describe("storyStatusLocation", () => {
  it("reports the story anchor page and section", () => {
    expect(storyStatusLocation(4, 2)).toEqual({ page: 5, section: 3 });
  });
});

describe("pageNumberStoryKind", () => {
  it("keeps page-number presets in the active story", () => {
    expect(pageNumberStoryKind("footer", "page-top-center")).toEqual({
      active: true,
      kind: "footer",
    });
  });

  it("chooses a header or footer when no story is active", () => {
    expect(pageNumberStoryKind(null, "page-top-center")).toEqual({ active: false, kind: "header" });
    expect(pageNumberStoryKind(null, "page-bottom-center")).toEqual({
      active: false,
      kind: "footer",
    });
  });
});
