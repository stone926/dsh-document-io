import { embeddedOfficeFilenameKey, type EmbeddedOfficeNameOccurrence } from '../office/embedded-office-artifacts.js';
import { DocumentError, isSourceFailure, memoryFailure } from '../errors.js';
import { embeddedOleTarget } from './pptx-compat-objects.js';
import { PptxCompatibility } from './pptx-compat.js';
import { pptxFailures, pptxRelationshipKind, type PptxPackage } from './pptx-package.js';
import { PptxPictures } from './pptx-pictures.js';
import { descendants, P } from './pptx-xml.js';
import type { DocumentConfig } from '../service-types.js';

type NameEvidence = Omit<EmbeddedOfficeNameOccurrence, 'sourceId'>;

export async function readPptxOleNameInventory(pkg: PptxPackage, config: DocumentConfig, names: ReadonlySet<string>,
  verify: (data: Buffer) => Promise<NameEvidence | undefined>, signal?: AbortSignal): Promise<EmbeddedOfficeNameOccurrence[] | undefined> {
  const { slides, liveSlideCount } = pkg.directory;
  if (slides.length !== liveSlideCount || liveSlideCount > config.maxDocumentPages) return;
  const scan = pkg.forkInventory(config);
  const pictures = new PptxPictures(pkg.archive, config, signal);
  const payloads = new Map<string, NameEvidence | null>(), previews = new Set<string>();
  const occurrences: EmbeddedOfficeNameOccurrence[] = [];
  let objects = 0, objectBytes = 0, previewBytes = 0;
  try {
    for (const part of slides) {
      scan.check();
      const root = await scan.xml(part, 'sld');
      if (descendants(root, P, 'oleObj').next().done) continue;
      const relations = await scan.relations(part);
      const live = await new PptxCompatibility().liveOleBindings(root, part, id => {
        const relation = relations.get(id);
        const target = relation && pptxRelationshipKind(relation) === 'image' ? scan.target(relation) : undefined;
        if (target && !previews.has(target)) {
          previews.add(target);
          previewBytes += scan.archive.size(target) ?? 0;
          if (previewBytes > config.maxUncompressedBytes) pptxFailures.tooLarge('Embedded Office name inventory exceeds its preview budget.');
        }
        return pictures.available(id, relations);
      });
      for (const binding of live) {
        if (binding.equation) continue;
        const target = embeddedOleTarget(scan, relations.get(binding.relationshipId));
        if (!target) continue;
        scan.check();
        if (++objects > config.maxArchiveEntries) return;
        if (!payloads.has(target)) {
          const size = scan.archive.size(target);
          if (size === undefined || size > config.maxInputBytes || objectBytes + size > config.maxUncompressedBytes) return;
          objectBytes += size;
          payloads.set(target, await verify(scan.archive.readSync(target, config.maxInputBytes)) ?? null);
        }
        const evidence = payloads.get(target);
        if (evidence && names.has(embeddedOfficeFilenameKey(evidence.originalFilename))) {
          occurrences.push({ sourceId: binding.sourceId, ...evidence });
        }
      }
    }
    scan.check();
    return occurrences;
  } catch (error) {
    const exhausted = memoryFailure(error);
    if (exhausted) throw exhausted;
    if (!(error instanceof DocumentError) || !isSourceFailure(error.code, error.reason) && error.code !== 'DOCUMENT_TIMEOUT') throw error;
  } finally {
    pictures.dispose();
  }
}
