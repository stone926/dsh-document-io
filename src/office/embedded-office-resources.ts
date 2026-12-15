import { hash, jsonBytes } from '../resource-registry.js';
import { aborted, DocumentError } from '../errors.js';
import { chooseEmbeddedSemanticName } from './embedded-document-payload.js';
import { EMBEDDED_OFFICE_MANIFEST, MAX_EMBEDDED_OFFICE_DEPTH, embeddedOfficeArtifactKey,
  parseEmbeddedOfficeManifest } from './embedded-office-artifacts.js';
import type { EmbeddedOfficePlacement } from './embedded-office-artifacts.js';
import type { DocumentResources } from '../document-resources.js';
import type { BoundResource, ResourceSource, TextResource } from '../resource-types.js';
import type { DerivedArtifact, Source } from '../service-types.js';
import { parseResourceUri, resourceUri } from '../resource-uri.js';

export interface EmbeddedOfficeReference extends EmbeddedOfficePlacement { uri: string; ordinal: number }

export async function displayEmbeddedOfficeLinks(
  registry: DocumentResources['registry'], bound: BoundResource, resource: TextResource,
): Promise<TextResource> {
  const prefix = `${bound.state.alias ?? bound.state.mount}/embedded/`;
  const signal = bound.args.signal;
  const links = new Map<string, string | undefined>();
  for (const reference of resource.references) {
    if (reference.status !== 'available' || reference.kind !== 'text' || !reference.uri.startsWith('docio://')
      || links.has(reference.uri)) continue;
    const { mount, route, version } = parseResourceUri(reference.uri);
    if (!mount.startsWith(prefix) || version === undefined) continue;
    const current = await registry.version(mount, signal).catch(error => {
      if (error instanceof DocumentError && error.reason === 'alias-not-registered') return undefined;
      throw error;
    });
    const stable = current === version && !await registry.hasSourceChanged(mount, signal);
    links.set(reference.uri, stable ? resourceUri(mount, route) : undefined);
  }
  if (![...links.values()].some(Boolean)) return resource;
  const lines = resource.lines.slice();
  const first = resource.lineWindow?.start ?? 1;
  const references = resource.references.map(reference => {
    const original = reference.uri;
    const uri = original && links.get(original);
    if (!original || !uri || reference.status !== 'available') return reference;
    for (const range of reference.lines ?? []) {
      const start = Math.max(range.start, first);
      const end = Math.min(range.end, first + lines.length - 1);
      for (let number = start; number <= end; number++) {
        const index = number - first;
        const line = lines[index]!;
        if ((line.startsWith('[embedded ') && (line.includes(` ${original}]`) || line.includes(` ${original}; `)))
          || (resource.representation === 'embedded-office-index-v1' && (line.endsWith(` ${original}`) || line.includes(` ${original} (`)))) {
          lines[index] = line.replace(original, uri);
        }
      }
    }
    return { ...reference, uri };
  });
  return { ...resource, lines, references };
}

export function embeddedOfficeSource(parent: Source, source: ResourceSource, read: () => Promise<Buffer>): Source {
  const { bytes } = source.embedding!;
  return {
    identity: source.sourceIdentity, path: source.sourcePath, version: parent.version, size: bytes,
    world: parent.world, scope: parent.scope, embedding: source.embedding,
    isArchived: parent.isArchived,
    stat: async signal => {
      const current = await parent.stat(signal);
      return current && { kind: current.kind, version: current.version, size: bytes };
    },
    async *open(signal, maximum) {
      aborted(signal);
      if (maximum !== undefined && maximum < bytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Embedded Office input exceeds its byte limit.');
      const payload = await read();
      if (payload.byteLength !== bytes) throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Embedded Office document has a different size.');
      aborted(signal);
      yield payload;
    },
  };
}

export async function prepareEmbeddedOfficeReferences(owner: Pick<DocumentResources, 'bind' | 'registry' | 'config'>,
  bound: BoundResource, parsed: DerivedArtifact, signal?: AbortSignal): Promise<EmbeddedOfficeReference[]> {
  const manifest = parsed.artifacts[EMBEDDED_OFFICE_MANIFEST];
  const parent = bound.state.source;
  const depth = (parent.embedding?.depth ?? 0) + 1;
  const maxDepth = owner.config?.maxEmbeddedDepth ?? MAX_EMBEDDED_OFFICE_DEPTH;
  if (!manifest || depth > maxDepth) return [];
  const parentAlias = owner.registry.addressName(bound.state.mount);
  const { sourcePath, sourceIdentity, sourceHash, world } = parent.embedding?.root ?? parent;
  const ordinals = new Map<number, number>();
  const aliases = new Map<string, string>();
  const references: EmbeddedOfficeReference[] = [];
  for (const placement of parseEmbeddedOfficeManifest(manifest, owner.config?.maxInputBytes, owner.config?.maxArchiveEntries)) {
    aborted(signal);
    const { page, format, sha256, bytes, addressSha256, relatedPart, sourceId, originalFilename, documentTitle, hostTitle, sheetNames } = placement;
    const ordinal = (ordinals.get(page) ?? 0) + 1;
    ordinals.set(page, ordinal);
    const key = embeddedOfficeArtifactKey(placement);
    const filename = placement.uniqueOriginalFilename ? originalFilename : undefined;
    const semanticName = placement.semanticName ?? chooseEmbeddedSemanticName({
      format,
      digest: addressSha256 ?? sha256,
      originalFilename,
      documentTitle,
      hostTitle,
      sheetNames,
    });
    const address = filename
      ? ['filename', filename]
      : relatedPart
        ? ['part', relatedPart]
        : ['source', sourceId];
    const identity = hash(jsonBytes([parent.sourceIdentity, parentAlias, format, address]));
    let uri = aliases.get(identity);
    if (!uri) {
      const payload = parsed.artifacts[key];
      if (!Buffer.isBuffer(payload)) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Embedded Office source artifact is missing.');
      const displayLabel = originalFilename ?? semanticName;
      const source: ResourceSource = {
        sourcePath: `${parent.sourcePath} — ${displayLabel}`,
        sourceIdentity: identity,
        sourceHash: sha256, world: parent.world, scope: parent.scope,
        embedding: {
          root: { sourcePath, sourceIdentity, sourceHash, world },
          depth,
          bytes,
          parentAlias,
          ...(filename && { filename }),
          semanticName,
          ...(addressSha256 && { addressSha256 }),
        },
      };
      const registered = await owner.bind({ source: embeddedOfficeSource(bound.source, source, async () => payload), format, signal });
      if (registered.state.format !== format || registered.state.source.sourceIdentity !== identity) {
        throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Embedded Office source identity does not match its manifest.');
      }
      uri = resourceUri(owner.registry.addressName(registered.state.mount), 'reading.txt', registered.version);
      aliases.set(identity, uri);
    }
    references.push({ ...placement, semanticName, ordinal, uri });
  }
  return references;
}
