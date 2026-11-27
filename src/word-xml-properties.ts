const FLAT_PROPERTIES = /<((?:[A-Za-z_][\w.-]*:)?[pr]Pr)>(?:<[A-Za-z_][^<>]*\/>)+<\/\1>/g;

export class WordXmlProperties<Node> {
  private readonly cache = new Map<string, { scope: object; node: Node }>();
  private readonly pattern = new RegExp(FLAT_PROPERTIES);
  private written = 0;
  private boundary = -1;

  constructor(private readonly parse: (text: string) => void, private readonly scope: () => object | undefined,
    private readonly snapshot: () => Node, private readonly replay: (template: Node) => void) {}

  tagEnded(position: number) { this.boundary = position; }

  private writeSax(text: string) {
    if (!text) return;
    this.written += text.length;
    this.parse(text);
  }

  write(text: string) {
    let start = 0;
    this.pattern.lastIndex = 0;
    for (let match: RegExpExecArray | null; (match = this.pattern.exec(text));) {
      const spelling = match[0];
      if (spelling.length > 2048) continue;
      this.writeSax(text.slice(start, match.index));
      start = this.pattern.lastIndex;
      const scope = this.written === this.boundary ? this.scope() : undefined;
      const cached = scope && this.cache.get(spelling);
      if (cached && cached.scope === scope) {
        this.replay(cached.node);
        continue;
      }
      this.writeSax(spelling);
      if (scope && this.scope() === scope && this.written === this.boundary) {
        if (this.cache.size >= 1024) this.cache.delete(this.cache.keys().next().value!);
        this.cache.set(spelling, { scope, node: this.snapshot() });
      }
    }
    this.writeSax(text.slice(start));
  }
}
