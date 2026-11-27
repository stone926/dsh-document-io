export function selectedSlideFixture(raw, lines, blocks, page) {
  const selected = { ...raw, pages: { [page]: raw.pages[page] } };
  const refs = new Map();
  const pictureIndexes = new Map();
  for (const kind of ['texts', 'tables', 'pictures']) {
    const items = [];
    for (const [index, item] of (raw[kind] ?? []).entries()) {
      if (!item.prov?.some(location => location.page_no === page)) continue;
      const self_ref = `#/${kind}/${items.length}`;
      refs.set(item.self_ref ?? `#/${kind}/${index}`, self_ref);
      if (kind === 'pictures') pictureIndexes.set(index, items.length);
      items.push({ ...item, self_ref });
    }
    selected[kind] = items;
  }
  const selectedLines = [], selectedBlocks = [];
  for (const block of blocks) {
    const locations = block.locations.filter(location => location.page === page);
    if (!locations.length) continue;
    const startLine = selectedLines.length + 1;
    const blockId = refs.get(block.blockId) ?? block.blockId;
    const body = lines.slice(block.startLine - 1, block.endLine);
    if (body[0] === `[Table ${block.blockId}]`) body[0] = `[Table ${blockId}]`;
    if (body[0] === `[Figure ${block.blockId}]`) body[0] = `[Figure ${blockId}]`;
    selectedLines.push(...body);
    selectedBlocks.push({ ...block, blockId, locations, startLine, endLine: selectedLines.length });
  }
  return { raw: selected, lines: selectedLines, blocks: selectedBlocks, pictureIndexes };
}
