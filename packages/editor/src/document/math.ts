type JsonObject = Record<string, unknown>;
export type MathTextPath = Array<string | number>;

export interface MathTextCursor {
  equationIndex: number;
  path: MathTextPath;
  offset: number;
}

export interface MathTextEdit {
  data: string;
  cursor: MathTextCursor;
}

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

function textPaths(
  value: unknown,
  path: MathTextPath = [],
  result: MathTextPath[] = [],
): MathTextPath[] {
  if (Array.isArray(value)) {
    value.forEach((child, index) => {
      const childPath = [...path, index];
      if (typeof child === "string") result.push(childPath);
      else textPaths(child, childPath, result);
    });
    return result;
  }
  if (!isObject(value)) return result;
  if (typeof value.text === "string") {
    result.push([...path, "text"]);
    return result;
  }
  Object.entries(value).forEach(([key, child]) => textPaths(child, [...path, key], result));
  return result;
}

function valueAtPath(value: unknown, path: readonly (string | number)[]): unknown {
  let current = value;
  for (const segment of path) {
    if (Array.isArray(current) && typeof segment === "number") current = current[segment];
    else if (isObject(current) && typeof segment === "string") current = current[segment];
    else return undefined;
  }
  return current;
}

function setValueAtPath(value: unknown, path: readonly (string | number)[], next: string): boolean {
  if (path.length === 0) return false;
  const parent = valueAtPath(value, path.slice(0, -1));
  const key = path.at(-1);
  if (Array.isArray(parent) && typeof key === "number") {
    parent[key] = next;
    return true;
  }
  if (isObject(parent) && typeof key === "string") {
    parent[key] = next;
    return true;
  }
  return false;
}

function mathEquation(
  data: string,
  equationIndex = 0,
): { payload: JsonObject; math: JsonObject; equations: unknown[][]; equation: unknown[] } | null {
  let payload: unknown;
  try {
    payload = JSON.parse(data);
  } catch {
    return null;
  }
  if (!isObject(payload) || !isObject(payload.math)) return null;
  const math = payload.math;
  const rawEquations = Array.isArray(math.equations) ? math.equations : [[]];
  const equations = rawEquations.map((equation) => (Array.isArray(equation) ? equation : []));
  if (equations.length === 0) equations.push([]);
  const selectedIndex = Math.max(0, Math.min(equationIndex, equations.length - 1));
  const equation = equations[selectedIndex]!;
  math.equations = equations;
  return { payload, math, equations, equation };
}

function cursorFor(
  equation: unknown[],
  cursor: MathTextCursor | undefined,
  equationIndex = cursor?.equationIndex ?? 0,
): { equationIndex: number; path: MathTextPath; text: string; offset: number } | null {
  const paths = textPaths(equation);
  const path =
    cursor && typeof valueAtPath(equation, cursor.path) === "string" ? cursor.path : paths[0];
  if (!path) return null;
  const text = valueAtPath(equation, path);
  if (typeof text !== "string") return null;
  return {
    equationIndex,
    path: [...path],
    text,
    offset: Math.max(0, Math.min(cursor?.offset ?? text.length, text.length)),
  };
}

/** Inserts keyboard text at a tracked MathInput text run without replacing the atom. */
export function insertMathTextAt(
  data: string,
  text: string,
  cursor?: MathTextCursor,
): MathTextEdit | null {
  const equationIndex = cursor?.equationIndex ?? 0;
  const parsed = mathEquation(data, equationIndex);
  if (!parsed) return null;
  let target = cursorFor(parsed.equation, cursor, equationIndex);
  if (!target) {
    parsed.equation.push({ text: "" });
    target = cursorFor(parsed.equation, undefined, equationIndex);
  }
  if (!target) return null;
  const nextText = target.text.slice(0, target.offset) + text + target.text.slice(target.offset);
  if (!setValueAtPath(parsed.equation, target.path, nextText)) return null;
  return {
    data: JSON.stringify(parsed.payload),
    cursor: { equationIndex, path: target.path, offset: target.offset + text.length },
  };
}

/** Deletes the previous code point from a tracked MathInput text run. */
export function deleteMathTextAt(data: string, cursor?: MathTextCursor): MathTextEdit | null {
  const equationIndex = cursor?.equationIndex ?? 0;
  const parsed = mathEquation(data, equationIndex);
  if (!parsed) return null;
  const target = cursorFor(parsed.equation, cursor, equationIndex);
  if (!target || target.offset === 0) return null;
  const prefix = Array.from(target.text.slice(0, target.offset));
  const removed = prefix.pop();
  if (!removed) return null;
  if (
    !setValueAtPath(
      parsed.equation,
      target.path,
      prefix.join("") + target.text.slice(target.offset),
    )
  )
    return null;
  return {
    data: JSON.stringify(parsed.payload),
    cursor: { equationIndex, path: target.path, offset: target.offset - removed.length },
  };
}

/** Moves through text runs in document order without changing the math tree. */
export function moveMathTextCursor(
  data: string,
  cursor: MathTextCursor | undefined,
  direction: -1 | 1,
  skipCurrent = false,
): MathTextCursor | null {
  const equationIndex = cursor?.equationIndex ?? 0;
  const parsed = mathEquation(data, equationIndex);
  if (!parsed) return null;
  const target = cursorFor(parsed.equation, cursor, equationIndex);
  if (!target) return null;
  const paths = textPaths(parsed.equation);
  const pathIndex = paths.findIndex(
    (path) =>
      path.length === target.path.length &&
      path.every((segment, index) => segment === target.path[index]),
  );
  if (pathIndex < 0) return null;
  if (!cursor && skipCurrent) {
    const adjacentPath = paths[pathIndex + direction];
    if (!adjacentPath) return null;
    const adjacentText = valueAtPath(parsed.equation, adjacentPath);
    if (typeof adjacentText !== "string") return null;
    return {
      equationIndex,
      path: [...adjacentPath],
      offset: direction > 0 ? 0 : adjacentText.length,
    };
  }
  if (!cursor && direction < 0) target.offset = 0;
  if (!cursor && direction > 0) target.offset = target.text.length;
  if (direction < 0 && target.offset > 0) {
    const prefix = Array.from(target.text.slice(0, target.offset));
    target.offset -= prefix.at(-1)?.length ?? 0;
    return { equationIndex, path: target.path, offset: target.offset };
  }
  if (direction > 0 && target.offset < target.text.length) {
    target.offset += Array.from(target.text.slice(target.offset))[0]?.length ?? 0;
    return { equationIndex, path: target.path, offset: target.offset };
  }
  const nextIndex = pathIndex + direction;
  const nextPath = paths[nextIndex];
  if (!nextPath) {
    let adjacentEquationIndex = equationIndex + direction;
    while (adjacentEquationIndex >= 0 && adjacentEquationIndex < parsed.equations.length) {
      const adjacentEquation = parsed.equations[adjacentEquationIndex]!;
      const adjacentPaths = textPaths(adjacentEquation);
      const adjacentPath = direction > 0 ? adjacentPaths[0] : adjacentPaths.at(-1);
      if (adjacentPath) {
        const adjacentText = valueAtPath(adjacentEquation, adjacentPath);
        if (typeof adjacentText === "string")
          return {
            equationIndex: adjacentEquationIndex,
            path: [...adjacentPath],
            offset: direction > 0 ? 0 : adjacentText.length,
          };
      }
      adjacentEquationIndex += direction;
    }
    return cursor ? null : { equationIndex, path: target.path, offset: target.offset };
  }
  const nextText = valueAtPath(parsed.equation, nextPath);
  if (typeof nextText !== "string") return null;
  return {
    equationIndex,
    path: [...nextPath],
    offset: direction > 0 ? 0 : nextText.length,
  };
}

/** Deletes the next code point from a tracked MathInput text run. */
export function deleteMathTextForwardAt(
  data: string,
  cursor?: MathTextCursor,
): MathTextEdit | null {
  const equationIndex = cursor?.equationIndex ?? 0;
  const parsed = mathEquation(data, equationIndex);
  if (!parsed) return null;
  const target = cursorFor(parsed.equation, cursor, equationIndex);
  if (!target || target.offset >= target.text.length) return null;
  const removed = Array.from(target.text.slice(target.offset))[0];
  if (!removed) return null;
  if (
    !setValueAtPath(
      parsed.equation,
      target.path,
      target.text.slice(0, target.offset) + target.text.slice(target.offset + removed.length),
    )
  )
    return null;
  return {
    data: JSON.stringify(parsed.payload),
    cursor: { equationIndex, path: target.path, offset: target.offset },
  };
}

/** Inserts keyboard text into the first editable math run. */
export function insertMathText(data: string, text: string): string | null {
  return insertMathTextAt(data, text)?.data ?? null;
}
