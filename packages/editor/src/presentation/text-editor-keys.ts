type TextEditorKeyEvent = Pick<KeyboardEvent, "isComposing" | "key" | "stopPropagation">;

export function handleTextEditorKeyDown(
  event: TextEditorKeyEvent,
  composing: boolean,
  exit: () => void,
): boolean {
  event.stopPropagation();
  if (composing || event.isComposing) return true;
  if (event.key !== "Escape") return false;
  exit();
  return true;
}
