// @vitest-environment happy-dom
import { describe, expect, it, vi } from "vitest";
import { createApp, h, nextTick, ref, shallowRef } from "vue";

import { DocenWorkbook } from "./DocenWorkbook";

function mountWorkbook(debounce = 0) {
  const workbook = ref<InstanceType<typeof DocenWorkbook>["$props"]["modelValue"]>({
    worksheets: [{ name: "Sales" }],
  });
  const component = shallowRef<InstanceType<typeof DocenWorkbook> | null>(null);
  const updates = vi.fn();
  const ready = vi.fn();
  const app = createApp({
    render: () =>
      h(DocenWorkbook, {
        ref: component,
        debounce,
        modelValue: workbook.value,
        "onUpdate:modelValue": (content) => {
          workbook.value = content;
          updates(content);
        },
        onReady: ready,
      }),
  });
  const container = document.createElement("div");
  document.body.append(container);
  app.mount(container);
  return {
    workbook,
    component,
    updates,
    ready,
    unmount() {
      app.unmount();
      container.remove();
    },
  };
}

describe.sequential("DocenWorkbook Vue adapter", () => {
  it("loads a reactive model and keeps the worksheet selection when edits echo back", async () => {
    const view = mountWorkbook();
    try {
      await nextTick();
      const component = view.component.value!;
      const element = component.getElement()!;
      expect(component.getContent()?.worksheets?.[0]?.name).toBe("Sales");
      expect(view.ready).toHaveBeenCalledTimes(1);
      expect(view.updates).not.toHaveBeenCalled();

      const name = element.shadowRoot!.querySelector<HTMLInputElement>('[data-role="name"]')!;
      name.value = "C7";
      name.dispatchEvent(new KeyboardEvent("keydown", { bubbles: true, key: "Enter" }));
      const canvas = element.shadowRoot!.querySelector('[data-role="canvas"]')!;
      canvas.dispatchEvent(new KeyboardEvent("keydown", { bubbles: true, key: "F2" }));
      const input = element.shadowRoot!.querySelector<HTMLInputElement>("input.editor")!;
      input.value = "24";
      input.dispatchEvent(new KeyboardEvent("keydown", { bubbles: true, key: "Enter" }));
      await nextTick();

      expect(view.workbook.value?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toMatchObject({
        reference: "C7",
        value: 24,
      });
      expect(view.updates).toHaveBeenCalledTimes(1);
      expect(view.ready).toHaveBeenCalledTimes(1);
      expect(name.value).toBe("C8");

      const saved = view.workbook.value;
      view.workbook.value = { worksheets: [{ name: "Temporary" }] };
      await nextTick();
      view.workbook.value = saved;
      await nextTick();
      expect(component.getContent()?.worksheets?.[0]?.name).toBe("Sales");
    } finally {
      view.unmount();
    }
  });

  it("cancels pending edits on model replacement and unmount", async () => {
    vi.useFakeTimers();
    const view = mountWorkbook(100);
    try {
      await nextTick();
      const element = view.component.value!.getElement()!;
      element.dispatchEvent(new CustomEvent("docen:change"));
      view.workbook.value = { worksheets: [{ name: "Replacement" }] };
      await nextTick();
      await vi.advanceTimersByTimeAsync(100);
      expect(element.activeSheet?.name).toBe("Replacement");
      expect(view.updates).not.toHaveBeenCalled();

      element.dispatchEvent(new CustomEvent("docen:change"));
    } finally {
      view.unmount();
      await vi.advanceTimersByTimeAsync(100);
      vi.useRealTimers();
    }
    expect(view.updates).not.toHaveBeenCalled();
  });

  it("publishes a workbook loaded from XLSX bytes through the template ref", async () => {
    const view = mountWorkbook();
    try {
      await nextTick();
      const component = view.component.value!;
      const canvas = component
        .getElement()!
        .shadowRoot!.querySelector<HTMLElement>('[data-role="canvas"]')!;
      canvas.focus();
      const bytes = await component.saveXLSX();
      view.workbook.value = { worksheets: [{ name: "Other" }] };
      await nextTick();
      await component.openXLSX(bytes);
      expect(view.workbook.value?.worksheets?.[0]?.name).toBe("Sales");
      expect(view.updates).toHaveBeenCalledTimes(1);
    } finally {
      view.unmount();
    }
  });
});
