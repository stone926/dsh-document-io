from base64 import b64encode
from copy import deepcopy
from hashlib import sha256
from io import BytesIO

import pytest
from PIL import Image

from dsh_document_worker.errors import DocumentError
from dsh_document_worker.word_field_pictures import picture_payload, publish_field_picture


def fixture():
    output = BytesIO()
    Image.new('RGB', (2, 3), (24, 100, 210)).save(output, format='PNG')
    pixels = output.getvalue()
    picture = dict(status='ready', mediaType='image/png', sha256=sha256(pixels).hexdigest(),
        byteLength=len(pixels), payloadBase64=b64encode(pixels).decode(), width=2, height=3,
        provenance=dict(stream='Data', picLocation=100, displayRole=dict(status='verified', role='primary-display-pib')))
    field = dict(sourceId='legacy-field-11', sourceKind='cached-picture', fieldType=35, depth=0,
        beginCp=11, separatorCp=20, endCp=22, cachedResultCpRange=[21, 22], originalSha256='a'*64,
        mappingStatus='mapped', currentViewAdmission='accepted', picture=picture,
        locator=dict(kind='doc-binary-field', beginCp=11, resultCpStart=21, resultCpEnd=22))
    obj = dict(sourceId='picture-1', kind='picture', route='body/pictures/1', attributes=dict(disposition='unresolved', target='word/media/empty.png'),
        locator=dict(kind='ooxml', origin='normalized', part='word/document.xml', nodePath=[0, 0, 0]), representationIds=[])
    return pixels, field, obj, dict(objects=[obj], representations=[])


def test_original_preview_is_verified_pixels_with_separate_source_identity(tmp_path):
    pixels, field, obj, graph = fixture()
    before = deepcopy(field)
    proof = dict(status='bound', pictureSha256=field['picture']['sha256'])
    asset = publish_field_picture(graph, obj, field, tmp_path, binding=proof)
    saved = (tmp_path / asset['path']).read_bytes()
    with Image.open(BytesIO(pixels)) as source, Image.open(BytesIO(saved)) as target:
        assert target.size == source.size and target.tobytes() == source.tobytes()
    assert sha256(saved).hexdigest() == asset['sha256']
    rep = graph['representations'][0]
    assert rep['role'] == 'preview' and rep['kind'] == 'static-image' and 'text' not in rep
    assert rep['provenance']['pictureSha256'] == sha256(pixels).hexdigest()
    assert rep['provenance']['normalizationBinding'] == proof
    assert obj['attributes']['target'] == 'word/media/empty.png'
    assert field == before


@pytest.mark.parametrize('change', ['hidden', 'unknown', 'unmapped', 'role', 'hash', 'base64', 'length', 'dimensions', 'bool-width'])
def test_invalid_or_unadmitted_source_never_publishes(change, tmp_path):
    _, field, obj, graph = fixture()
    if change == 'hidden': field['currentViewAdmission'] = 'excluded'
    elif change == 'unknown': field['currentViewAdmission'] = 'not-established'
    elif change == 'unmapped': field['mappingStatus'] = 'unmapped'
    elif change == 'role': field['picture']['provenance']['displayRole']['role'] = 'fill'
    elif change == 'hash': field['picture']['sha256'] = '0'*64
    elif change == 'base64': field['picture']['payloadBase64'] += '\n'
    elif change == 'length': field['picture']['byteLength'] += 1
    elif change == 'dimensions': field['picture']['width'] = 3
    else: field['picture']['width'] = True
    before = deepcopy(graph)
    with pytest.raises(ValueError):
        publish_field_picture(graph, obj, field, tmp_path)
    assert graph == before and not list(tmp_path.rglob('*.png'))


def test_picture_byte_and_pixel_limits_precede_publication(tmp_path):
    _, field, obj, graph = fixture()
    with pytest.raises(DocumentError, match='byte budget'):
        picture_payload(field['picture'], dict(maxWordPictureBytes=1))
    with pytest.raises(DocumentError):
        publish_field_picture(graph, obj, field, tmp_path, dict(maxImagePixels=1))
    assert not graph['representations'] and not list(tmp_path.rglob('*.png'))
