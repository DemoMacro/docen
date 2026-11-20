const REGEX_META = /[.*+?^${}()|[\]\\]/;

/** Translate Word wildcard syntax to a JavaScript regular-expression source. */
export function wordWildcardToRegExp(pattern: string): string {
  let output = "";
  let previous = "";
  const emit = (token: string): void => {
    output += token;
    previous = token;
  };
  for (let index = 0; index < pattern.length; index += 1) {
    const character = pattern[index]!;
    if (character === "?") emit(".");
    else if (character === "*") emit(".*");
    else if (character === "<" || character === ">") emit("\\b");
    else if (character === "@") {
      if (previous) output = output.slice(0, -previous.length) + `${previous}+`;
      else emit("@");
    } else if (character === "[") {
      const close = pattern.indexOf("]", index + 1);
      if (close === -1) emit("\\[");
      else {
        const body = pattern.slice(index + 1, close);
        emit(body.startsWith("!") ? `[^${body.slice(1)}]` : `[${body}]`);
        index = close;
      }
    } else if (character === "{") {
      const count = /^\{(\d+)(,(\d*)?)?\}/.exec(pattern.slice(index))?.[0];
      if (count) {
        emit(count);
        index += count.length - 1;
      } else emit("\\{");
    } else emit(REGEX_META.test(character) ? `\\${character}` : character);
  }
  return output;
}
