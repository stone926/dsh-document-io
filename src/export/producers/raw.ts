import type { DocumentResources } from '../../document-resources.js';
import type { BoundResource, ExportFile, ResourceAlert } from '../../resource-types.js';
import { isWord } from '../../document-formats.js';
import { checkedExportBytes } from '../../export-options.js';
import { distinctLeafAlerts } from '../../reading-facts.js';
import { jsonBytes } from '../../resource-registry.js';
import { fail } from '../../resource-projection-utils.js';
import { defaultMainFileName } from '../capabilities.js';
import type { PreparedExport, RawExportFormat } from '../types.js';

export async function produceRawExport(
  owner: Pick<DocumentResources, 'config' | 'registry' | 'sourceDto' | 'word'>,
  bound: BoundResource,
  format: RawExportFormat,
  requestedRoute: string | undefined,
  includeEvidence: boolean,
): Promise<PreparedExport> {
  const { state, source } = bound;
  const alerts: ResourceAlert[] = [];

  if (format === 'xml') {
    if (!isWord(state.format)) {
      fail('INVALID_ARGUMENT', 'xml export applies only to Word (DOC/DOCX) object resources.');
    }
    const route = requestedRoute ?? 'reading.txt';
    const xml = await owner.word.exportObjectXml(bound, route);
    const data = Buffer.from(xml.xml, 'utf8');
    checkedExportBytes(data.length, owner.config.maxArtifactBytes);
    alerts.push(...xml.alerts);
    const evidenceFiles: ExportFile[] = [];
    if (includeEvidence) {
      evidenceFiles.push({
        name: 'coverage.json',
        data: jsonBytes({
          scope: xml.selection,
          representation: 'word-source-xml-v2',
          semanticFidelity: 'not-proven',
          originalBytesPreserved: false,
        }),
        encoding: 'utf8',
      });
    }
    return {
      format: 'xml',
      category: 'raw',
      source: owner.sourceDto(state, bound.version),
      representation: 'word-source-xml-v2',
      selection: xml.selection,
      defaultFileName: 'source.xml',
      main: 'source.xml',
      mainFiles: [{ name: 'source.xml', data, encoding: 'utf8' }],
      assetFiles: [],
      assetRecords: [],
      evidenceFiles,
      coverage: {
        selectedProcessingComplete: true,
        projectionComplete: true,
        assets: 'not-applicable',
        semanticQuality: 'not-verified',
      },
      alerts: distinctLeafAlerts(alerts),
    };
  }

  if (requestedRoute === 'normalization/source.docx') {
    if (!isWord(state.format)) {
      fail('RESOURCE_TYPE_MISMATCH', 'normalization/source.docx applies only to Word documents.');
    }
    const normalized = await owner.word.readNormalizedSource(bound);
    checkedExportBytes(normalized.bytes.length, owner.config.maxArtifactBytes);
    alerts.push(...normalized.alerts);
    const fileName = 'normalized.docx';
    const evidenceFiles: ExportFile[] = [];
    if (includeEvidence) {
      evidenceFiles.push({
        name: 'coverage.json',
        data: jsonBytes({
          scope: requestedRoute,
          representation: 'word-normalized-source-v2',
          semanticFidelity: 'not-proven',
          originalBytesPreserved: false,
        }),
        encoding: 'utf8',
      });
    }
    return {
      format: 'original',
      category: 'raw',
      source: owner.sourceDto(state, bound.version),
      representation: 'word-normalized-source-v2',
      selection: requestedRoute,
      defaultFileName: fileName,
      main: fileName,
      mainFiles: [{ name: fileName, data: normalized.bytes, encoding: 'binary' }],
      assetFiles: [],
      assetRecords: [],
      evidenceFiles,
      coverage: {
        selectedProcessingComplete: true,
        projectionComplete: true,
        assets: 'not-applicable',
        semanticQuality: 'not-verified',
      },
      alerts: distinctLeafAlerts(alerts),
    };
  }

  const allowedOriginalRoute = requestedRoute === undefined
    || requestedRoute === 'reading.txt'
    || requestedRoute === `original.${state.format}`;
  if (!allowedOriginalRoute) {
    fail('INVALID_ARGUMENT', 'original export requires a document path, document root URI (reading.txt), version root, or embedded document URI.');
  }

  const data = await owner.registry.bytes(state, 'source.bin');
  checkedExportBytes(data.length, owner.config.maxArtifactBytes);
  const embeddedFilename = state.source.embedding?.filename;
  const fileName = defaultMainFileName('original', source.path, state.format, requestedRoute, embeddedFilename);
  const evidenceFiles: ExportFile[] = [];
  if (includeEvidence) {
    evidenceFiles.push({
      name: 'coverage.json',
      data: jsonBytes({
        scope: fileName,
        representation: 'original-source-bytes-v2',
        semanticFidelity: 'not-proven',
        originalBytesPreserved: true,
      }),
      encoding: 'utf8',
    });
  }
  return {
    format: 'original',
    category: 'raw',
    source: owner.sourceDto(state, bound.version),
    representation: 'original-source-bytes-v2',
    selection: `original ${state.format} bytes`,
    defaultFileName: fileName,
    main: fileName,
    mainFiles: [{ name: fileName, data, encoding: 'binary' }],
    assetFiles: [],
    assetRecords: [],
    evidenceFiles,
    coverage: {
      selectedProcessingComplete: true,
      projectionComplete: true,
      assets: 'not-applicable',
      semanticQuality: 'not-verified',
    },
    alerts: distinctLeafAlerts(alerts),
  };
}
