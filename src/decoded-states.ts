export class DecodedStates {
  private readonly entries = new Map<string, { payload: string; text: string }>();
  private characters = 0;

  constructor(private readonly limit = 16 * 1024 * 1024) {}

  take(mount: string, payload: string): unknown {
    const entry = this.entries.get(mount);
    if (!entry) return undefined;
    if (entry.payload !== payload) {
      this.drop(mount);
      return undefined;
    }
    this.entries.delete(mount);
    this.entries.set(mount, entry);
    return JSON.parse(entry.text);
  }

  keep(mount: string, payload: string, state: unknown): void {
    this.drop(mount);
    let text: string;
    try {
      text = JSON.stringify(state);
    } catch (error) {
      if (error instanceof RangeError) return;
      throw error;
    }
    if (text.length > this.limit) return;
    this.entries.set(mount, { payload, text });
    this.characters += text.length;
    while (this.characters > this.limit) this.drop(this.entries.keys().next().value!);
  }

  private drop(mount: string): void {
    const entry = this.entries.get(mount);
    if (!entry) return;
    this.characters -= entry.text.length;
    this.entries.delete(mount);
  }
}
