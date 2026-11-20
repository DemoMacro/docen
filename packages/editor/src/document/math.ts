type JsonObject = Record<string, unknown>;

function isObject(value: unknown): value is JsonObject {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function fillEmptySlot(value: unknown, text: string): boolean {
  if (Array.isArray(value)) {
    for (const child of value) if (fillEmptySlot(child, text)) return true;
    return false;
  }
  if (!isObject(value)) return false;
  if (typeof value.text === "string" && value.text.length === 0) {
    value.text = text;
    return true;
  }
  for (const child of Object.values(value)) if (fillEmptySlot(child, text)) return true;
  return false;
}

export function insertMathSymbol(data: string, symbol: string): string | null {
  let payload: unknown;
  try {
    payload = JSON.parse(data);
  } catch {
    return null;
  }
  if (!isObject(payload) || !isObject(payload.math)) return null;
  const math = payload.math;
  const equations = Array.isArray(math.equations) ? math.equations : [[]];
  const equation = Array.isArray(equations[0]) ? equations[0] : [];
  if (!fillEmptySlot(equation, symbol)) equation.push({ text: symbol });
  equations[0] = equation;
  math.equations = equations;
  return JSON.stringify(payload);
}

function appendToTextSlot(value: unknown, text: string): boolean {
  if (Array.isArray(value)) {
    for (const child of value) if (appendToTextSlot(child, text)) return true;
    return false;
  }
  if (!isObject(value)) return false;
  if (typeof value.text === "string") {
    value.text += text;
    return true;
  }
  for (const child of Object.values(value)) if (appendToTextSlot(child, text)) return true;
  return false;
}

/** Inserts keyboard text into the first editable math run without replacing the atom. */
export function insertMathText(data: string, text: string): string | null {
  let payload: unknown;
  try {
    payload = JSON.parse(data);
  } catch {
    return null;
  }
  if (!isObject(payload) || !isObject(payload.math)) return null;
  const math = payload.math;
  const equations = Array.isArray(math.equations) ? math.equations : [[]];
  const equation = Array.isArray(equations[0]) ? equations[0] : [];
  if (!appendToTextSlot(equation, text)) equation.push({ text });
  equations[0] = equation;
  math.equations = equations;
  return JSON.stringify(payload);
}
