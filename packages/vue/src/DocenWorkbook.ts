import type { DocenWorkbook as WorkbookElement } from "@docen/editor";
import type { PropType } from "vue";
import {
  defineComponent,
  h,
  markRaw,
  onBeforeUnmount,
  onMounted,
  shallowRef,
  toRaw,
  watch,
} from "vue";
import "@docen/editor";

type WorkbookOptions = NonNullable<ReturnType<WorkbookElement["getContent"]>>;
type WorkbookInput = Parameters<WorkbookElement["openXLSX"]>[0];
type WorkbookChangeEvent = CustomEvent<{ dirty: true }>;

export const DocenWorkbook = defineComponent({
  name: "DocenWorkbook",
  props: {
    filename: { type: String, default: undefined },
    lang: { type: String, default: undefined },
    modelValue: { type: Object as PropType<WorkbookOptions>, default: undefined },
    debounce: { type: Number, default: 300 },
  },
  emits: {
    "update:modelValue": (_content: WorkbookOptions) => true,
    change: (_event: WorkbookChangeEvent) => true,
    ready: () => true,
  },
  expose: ["getElement", "getContent", "setContent", "openXLSX", "saveXLSX", "saveAs"],
  setup(props, { emit }) {
    const element = shallowRef<WorkbookElement | null>(null);
    let emitTimer: number | undefined;
    let currentModel: WorkbookOptions | undefined;
    let applyingModel = false;
    let mounted = false;

    function cancelUpdate(): void {
      window.clearTimeout(emitTimer);
      emitTimer = undefined;
    }

    function emitContent(): void {
      const content = element.value?.getContent();
      if (!content) return;
      currentModel = markRaw(content);
      emit("update:modelValue", currentModel);
    }

    function applyModel(content: WorkbookOptions | undefined): void {
      if (!mounted || !content) return;
      const rawContent = toRaw(content);
      if (rawContent === currentModel) return;
      cancelUpdate();
      applyingModel = true;
      try {
        element.value?.setContent(rawContent);
        currentModel = rawContent;
      } finally {
        applyingModel = false;
      }
    }

    function onReady(): void {
      cancelUpdate();
      if (!applyingModel) emitContent();
      emit("ready");
    }

    function onChange(event: WorkbookChangeEvent): void {
      cancelUpdate();
      if (props.debounce <= 0) emitContent();
      else emitTimer = window.setTimeout(emitContent, props.debounce);
      emit("change", event);
    }

    function getMountedElement(): WorkbookElement {
      if (!element.value) throw new Error("Workbook is not mounted");
      return element.value;
    }

    onMounted(async () => {
      await customElements.whenDefined("docen-workbook");
      if (!element.value) return;
      mounted = true;
      applyModel(props.modelValue);
    });
    onBeforeUnmount(cancelUpdate);
    watch(() => props.modelValue, applyModel);

    return {
      element,
      onReady,
      onChange,
      getElement: (): WorkbookElement | null => element.value,
      getContent: (): WorkbookOptions | undefined => element.value?.getContent() ?? undefined,
      setContent: (content: WorkbookOptions): void =>
        getMountedElement().setContent(toRaw(content)),
      openXLSX: async (input: WorkbookInput): Promise<void> => getMountedElement().openXLSX(input),
      saveXLSX: async (): Promise<Uint8Array> => getMountedElement().saveXLSX(),
      saveAs: async (filename?: string): Promise<void> => getMountedElement().saveAs(filename),
    };
  },
  render() {
    return h("docen-workbook", {
      ref: "element",
      filename: this.filename,
      lang: this.lang,
      "onDocen:ready": this.onReady,
      "onDocen:change": this.onChange,
    });
  },
});
