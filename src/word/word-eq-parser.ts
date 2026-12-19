import { isWordSpace, WORD_TEXT_SPACE } from './word-text-space.js';

const FIELD_START = new RegExp(`^[${WORD_TEXT_SPACE}]*[Ee][Qq](?![\\p{L}\\p{N}_])`, 'u');
const LETTER = /^[A-Za-z]$/;
export const EQ_DIGIT = /^\p{Decimal_Number}$/u;
const LITERAL_ESCAPES = new Set(['\\', '(', ')', ',', ';']);
const SWITCH_NAMES = ['f', 'r', 'x', 'o', 's', 'a', 'b'] as const;
type Switch = typeof SWITCH_NAMES[number];
const SWITCHES: ReadonlySet<string> = new Set(SWITCH_NAMES);
export type EqOption = [name: string, value: string | undefined];

export interface EqLiteral {
  kind: 'literal';
  characters: string[];
  positions: number[];
}

export interface EqCommand {
  kind: Switch;
  options: EqOption[];
  arguments: EqNode[][];
}

export type EqNode = EqLiteral | EqCommand;

export class EqUnsupported extends Error {
  constructor(readonly code: string, message: string, readonly offset: number) {
    super(message);
  }
}

export function eqFieldStart(instruction: string): number | undefined {
  const match = FIELD_START.exec(instruction);
  return match?.[0].length;
}

export class EqParser {
  readonly literalEscapes: number[] = [];
  private nodes = 0;

  constructor(private readonly source: readonly string[], private index: number) {}

  sequence(depth = 0, group?: Switch): EqNode[] {
    if (depth > 32) this.fail('EQ_DEPTH_LIMIT', 'EQ nesting exceeds the static profile depth budget.');
    const items: EqNode[] = [];
    let parentheses = 0, literal: EqLiteral | undefined;
    while (this.index < this.source.length) {
      const char = this.source[this.index]!;
      if (group && (char === ',' || char === ';' || char === ')') && !parentheses) break;
      if (char === '(' || char === ')') {
        // Some saved fractions have an unescaped factor, such as
        // 2(m+M). Require a coefficient, balanced delimiters and no
        // ambiguous argument separators inside the factor.
        const factor = group === 'f' && (parentheses > 0 || char === '(' && EQ_DIGIT.test(literal?.characters.at(-1) ?? ''));
        if (group !== 'a' && !factor || char === ')' && !parentheses) {
          this.fail('EQ_UNESCAPED_PARENTHESIS', 'Literal parentheses require escaped or unambiguous grouping.');
        }
        parentheses += char === '(' ? 1 : -1;
        if (parentheses > 32) this.fail('EQ_DEPTH_LIMIT', 'EQ literal nesting exceeds the static profile depth budget.');
      }
      if (parentheses && (char === ',' || char === ';')) {
        this.fail('EQ_SEPARATOR_AMBIGUOUS', 'Separators within literal parentheses must be escaped.');
      }
      if (char === '\\') {
        const escaped = this.source[this.index + 1];
        if (escaped === undefined || !LITERAL_ESCAPES.has(escaped)) {
          items.push(this.command(depth + 1));
          literal = undefined;
          continue;
        }
        this.literalEscapes.push(this.index++);
      }
      if (!literal) {
        literal = { kind: 'literal', characters: [], positions: [] };
        items.push(literal);
      }
      literal.characters.push(this.source[this.index]!);
      literal.positions.push(this.index++);
    }
    if (parentheses) this.fail('EQ_UNESCAPED_PARENTHESIS', 'Literal parentheses are unbalanced.');
    const first = items[0], last = items.at(-1);
    if (first?.kind === 'literal') {
      let from = 0;
      while (from < first.characters.length && isWordSpace(first.characters[from]!)) from++;
      first.characters = first.characters.slice(from);
      first.positions = first.positions.slice(from);
    }
    if (last?.kind === 'literal') {
      let to = last.characters.length;
      while (to > 0 && isWordSpace(last.characters[to - 1]!)) to--;
      last.characters.length = last.positions.length = to;
    }
    return items;
  }

  private command(depth: number): EqCommand {
    if (++this.nodes > 4096) this.fail('EQ_NODE_LIMIT', 'EQ switches exceed the static profile node budget.');
    const name = this.takeName('EQ_SWITCH_INVALID', 'Invalid EQ switch.');
    if (!SWITCHES.has(name)) this.fail('EQ_SWITCH_UNSUPPORTED', 'Unsupported EQ switch: \\' + name);
    const kind = name as Switch;
    const options: EqOption[] = [];
    this.spaces();
    while (this.source[this.index] === '\\') {
      const option = this.takeName('EQ_OPTION_INVALID', 'Invalid EQ switch option.');
      const start = this.index;
      if (this.source[this.index] === '-' && EQ_DIGIT.test(this.source[this.index + 1] ?? '')) this.index++;
      while (EQ_DIGIT.test(this.source[this.index] ?? '')) this.index++;
      let value = this.index > start ? this.source.slice(start, this.index).join('') : undefined;
      if (name === 'b' && (option === 'lc' || option === 'rc' || option === 'bc')) {
        if (value !== undefined || this.source[this.index] !== '\\' || this.index + 1 >= this.source.length) {
          this.fail('EQ_BRACKET_CHARACTER_INVALID', 'EQ bracket character requires one escaped source character.');
        }
        value = this.source[this.index + 1]!;
        this.index += 2;
      }
      options.push([option, value]);
      this.spaces();
    }
    if (this.source[this.index] !== '(') this.fail('EQ_ARGUMENTS_MISSING', 'EQ switch requires parenthesized source arguments.');
    this.index++;
    const args: EqNode[][] = [], separators = new Set<string>();
    while (true) {
      args.push(this.sequence(depth, kind));
      if (this.index >= this.source.length) this.fail('EQ_ARGUMENTS_UNTERMINATED', 'EQ arguments have no closing delimiter.');
      const delimiter = this.source[this.index++]!;
      if (delimiter === ')') break;
      separators.add(delimiter);
    }
    if (separators.size > 1) this.fail('EQ_SEPARATOR_AMBIGUOUS', 'Mixed EQ argument separators require source locale evidence.');
    return { kind, options, arguments: args };
  }

  private takeName(code: string, message: string): string {
    const start = this.index + 1;
    if (!LETTER.test(this.source[start] ?? '')) this.fail(code, message);
    this.index = start + 1;
    while (LETTER.test(this.source[this.index] ?? '')) this.index++;
    return this.source.slice(start, this.index).join('').toLowerCase();
  }

  private spaces(): void {
    while (isWordSpace(this.source[this.index] ?? '')) this.index++;
  }

  private fail(code: string, message: string): never {
    throw new EqUnsupported(code, message, this.index);
  }
}
