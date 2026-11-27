export function readingWindow(value, references = []) {
  return { value, references, alerts: value?.alerts ?? [] };
}

export function windowReader(readValue) {
  return async args => readingWindow(await readValue(args));
}
