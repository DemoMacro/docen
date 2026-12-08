<script setup lang="ts">
import type { JSONContent } from "@docen/docx";
import { ref } from "vue";

// Import from source (not the package name) so vite treats this as workspace
// source, not a pre-bundled dep — mirrors the @docen/editor demo.
import { DocenDocument, DocenWorkbook } from "./src/index.ts";

const showWorkbook = new URLSearchParams(window.location.search).has("workbook");
const workbook = ref<InstanceType<typeof DocenWorkbook>["$props"]["modelValue"]>({
  worksheets: [
    {
      name: "Sales",
      rows: [
        {
          cells: [
            { reference: "A1", value: "Sales" },
            { reference: "B1", value: 42 },
          ],
        },
      ],
    },
  ],
});

// v-model: Tiptap JSON (page nodes unwrapped). The editor injects this via
// host.setJSON on ready and writes host.getJSON() back here (debounced) on
// change — preserves DOCX-rich attrs that an HTML round-trip would drop.
const content = ref<JSONContent>({
  type: "doc",
  content: [
    {
      type: "paragraph",
      attrs: { heading: "Heading1" },
      content: [{ type: "text", text: "Hello from @docen/vue" }],
    },
    {
      type: "paragraph",
      content: [{ type: "text", text: "This document is rendered through the Vue adapter." }],
    },
  ],
});
</script>

<template>
  <DocenWorkbook v-if="showWorkbook" v-model="workbook" filename="Sales.xlsx" />
  <DocenDocument v-else v-model="content" filename="Welcome.docx" user="Demo Macro" />
</template>
