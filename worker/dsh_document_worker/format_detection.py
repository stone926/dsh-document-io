import zipfile
from urllib.parse import unquote
from defusedxml import ElementTree as ET
from .errors import DocumentError


def detect_format(source, config):
    if source.stat().st_size > config.get('maxInputBytes', 100 * 1024**2):
        raise DocumentError('DOCUMENT_TOO_LARGE', 'Document exceeds its input byte budget.')
    with source.open('rb') as stream:
        magic = stream.read(8)
    try:
        if magic.startswith(b'%PDF-'):
            return dict(format='pdf')
        if magic == bytes.fromhex('d0cf11e0a1b11ae1'):
            import olefile
            with olefile.OleFileIO(source, write_mode=False, raise_defects=olefile.DEFECT_FATAL) as ole:
                if len(ole.listdir(streams=True, storages=True)) > config.get('maxArchiveEntries', 50000):
                    raise DocumentError('DOCUMENT_TOO_LARGE', 'CFB directory exceeds its entry budget.')
                formats = [fmt for fmt, streams in [('doc', ['WordDocument']), ('xls', ['Workbook', 'Book']), ('ppt', ['PowerPoint Document'])]
                           if any(ole.exists(name) for name in streams)]
                if not formats and (ole.exists('EncryptedPackage') or ole.exists('EncryptionInfo')):
                    raise DocumentError('DOCUMENT_ENCRYPTED', 'Office package requires decryption before reading.')
        elif magic.startswith(b'PK\x03\x04'):
            from .opc_paths import resolve_target
            with zipfile.ZipFile(source) as archive:
                infos = archive.infolist()
                if len(infos) > config.get('maxArchiveEntries', 50000):
                    raise DocumentError('DOCUMENT_TOO_LARGE', 'Office package exceeds its entry budget.')
                names = [item.filename for item in infos]
                if len(set(names)) != len(names):
                    raise DocumentError('DOCUMENT_CORRUPT', 'Office package contains duplicate entry names.')

                def xml(name):
                    info = archive.getinfo(name)
                    if info.file_size > config.get('maxXmlBytes', 512 * 1024**2):
                        raise DocumentError('DOCUMENT_TOO_LARGE', 'Office format metadata exceeds its byte budget.')
                    if info.flag_bits & 1:
                        raise DocumentError('DOCUMENT_ENCRYPTED', 'Office metadata requires decryption before reading.')
                    return ET.fromstring(archive.read(info), forbid_dtd=True)

                roots = xml('_rels/.rels')
                mains = [r for r in roots if r.get('Type', '').rsplit('/', 1)[-1] == 'officeDocument' and r.get('TargetMode') != 'External']
                if len(mains) != 1:
                    raise DocumentError('DOCUMENT_TYPE_MISMATCH', 'Package does not identify one supported main document.')
                part, _fragment = resolve_target('', mains[0].get('Target', ''))
                if part not in names:
                    raise DocumentError('DOCUMENT_CORRUPT', 'Office main document relationship is invalid or missing.')
                types = xml('[Content_Types].xml')
                overrides = {unquote(t.get('PartName', '')).lstrip('/'): t.get('ContentType', '') for t in types if t.tag.rsplit('}', 1)[-1] == 'Override'}
                defaults = {t.get('Extension', '').lower(): t.get('ContentType', '') for t in types if t.tag.rsplit('}', 1)[-1] == 'Default'}
                main_type = overrides.get(part, defaults.get(part.rsplit('.', 1)[-1].lower(), ''))
                supported = {'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml': 'docx',
                             'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml': 'xlsx',
                             'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml': 'pptx',
                             'application/vnd.ms-word.document.macroEnabled.main+xml': 'docx',
                             'application/vnd.ms-excel.sheet.macroEnabled.main+xml': 'xlsx',
                             'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml': 'pptx'}
                formats = [supported[main_type]] if main_type in supported else []
        else:
            formats = []
        if len(formats) != 1:
            raise DocumentError('DOCUMENT_TYPE_MISMATCH', 'Content does not identify one supported document format.')
        return dict(format=formats[0])
    except (DocumentError, MemoryError):
        raise
    except KeyError as error:
        raise DocumentError('DOCUMENT_TYPE_MISMATCH', 'ZIP does not contain supported Office format metadata.') from error
    except Exception as error:
        raise DocumentError('DOCUMENT_CORRUPT', 'Document container cannot be read to identify its format.') from error
