export class Interner<T extends object> {
  readonly values: T[] = [];
  private readonly byKey = new Map<string, number>();
  private readonly known = new WeakMap<T, number>();

  constructor(private readonly maxEntries = Infinity, private readonly maxKeyLength = Infinity, private remainingChars = Infinity) {}

  index(value: T): number {
    let index = this.known.get(value);
    if (index !== undefined) return index;
    const key = JSON.stringify(value);
    index = key.length > this.maxKeyLength ? -1 : this.byKey.get(key) ?? -1;
    if (index < 0 && key.length <= this.maxKeyLength && this.values.length < this.maxEntries && key.length <= this.remainingChars) {
      this.remainingChars -= key.length;
      index = this.values.length;
      this.values.push(value);
      this.byKey.set(key, index);
    }
    this.known.set(value, index);
    return index;
  }

  canonical(value: T): T {
    const index = this.index(value);
    return index < 0 ? value : this.values[index]!;
  }
}
