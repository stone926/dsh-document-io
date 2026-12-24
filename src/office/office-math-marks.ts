export const ACCENTS = new Map(Object.entries({
  '\u0302': 'widehat', '^': 'widehat', '\u0303': 'widetilde', '~': 'widetilde', '\u0304': 'overline', '¯': 'overline',
  '\u0305': 'overline', '\u20d7': 'vec', '→': 'overrightarrow', '\u20d6': 'overleftarrow', '\u20e1': 'overleftrightarrow',
  '\u0307': 'dot', '\u0308': 'ddot', '\u0306': 'breve', '\u030c': 'check', '\u0301': 'acute', '\u0300': 'grave',
}));
export const DELIMITERS = new Map(Object.entries({
  '': '.', '(': '(', ')': ')', '[': '[', ']': ']', '{': '\\{', '}': '\\}', '|': '|', '∣': '|',
  '‖': '\\Vert', '∥': '\\Vert', '⟨': '\\langle', '⟩': '\\rangle', '〈': '\\langle', '〉': '\\rangle',
  '⌊': '\\lfloor', '⌋': '\\rfloor', '⌈': '\\lceil', '⌉': '\\rceil', '（': '(', '）': ')',
}));
export const GROUP_CHARACTERS = new Map(Object.entries({
  '⏟:bot': 'underbrace', '⏞:top': 'overbrace', '︸:bot': 'underbrace', '︷:top': 'overbrace',
  // In groupChr the mark spans the entire argument. Reserve \vec for
  // single accents and keep position explicit even for combining glyphs.
  '→:top': 'overrightarrow', '←:top': 'overleftarrow', '↔:top': 'overleftrightarrow',
  '\u20d7:top': 'overrightarrow', '\u20d6:top': 'overleftarrow', '\u20e1:top': 'overleftrightarrow',
  '→:bot': 'underrightarrow', '←:bot': 'underleftarrow', '↔:bot': 'underleftrightarrow',
  '\u20ef:bot': 'underrightarrow', '\u20ee:bot': 'underleftarrow',
}));
export const GROUP_STACK_CHARACTERS: ReadonlySet<string> = new Set(['⇒', '⇐', '⇔']);
