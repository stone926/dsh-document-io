from base64 import b64decode, b64encode
from copy import deepcopy
from hashlib import sha256
import re

from .errors import DocumentError


def picture_payload(picture, config=None):
    config = config or {}
    if (not isinstance(picture, dict) or picture.get('status') != 'ready'
            or picture.get('mediaType') != 'image/png'
            or not isinstance(picture.get('sha256'), str)
            or not re.fullmatch(r'[a-f0-9]{64}', picture['sha256'])
            or any(type(picture.get(key)) is not int or picture[key] < 1 for key in ('width', 'height', 'byteLength'))
            or not isinstance(picture.get('payloadBase64'), str)):
        raise ValueError('Cached picture metadata is incomplete or malformed.')
    limit = config.get('maxWordPictureBytes', 16 * 1024**2)
    if picture['byteLength'] > limit or len(picture['payloadBase64']) > 4 * ((limit + 2) // 3):
        raise DocumentError('DOCUMENT_TOO_LARGE', 'Original cached picture exceeds its byte budget.')
    payload = b64decode(picture['payloadBase64'], validate=True)
    if (b64encode(payload).decode('ascii') != picture['payloadBase64']
            or len(payload) != picture['byteLength'] or sha256(payload).hexdigest() != picture['sha256']):
        raise ValueError('Cached picture bytes do not match their declared identity.')
    return payload


def publish_field_picture(graph, obj, field, output, config=None, binding=None):
    from .word_materializers import materialize_static_image
    config = config or {}
    if (field.get('sourceKind') != 'cached-picture' or field.get('mappingStatus') != 'mapped'
            or field.get('currentViewAdmission') != 'accepted' or field.get('diagnostics')):
        raise ValueError('Original picture field is not admitted to the current reading.')
    if output is None:
        raise ValueError('Original picture publication requires an owned artifact directory.')
    picture = field.get('picture')
    role = (picture or {}).get('provenance', {}).get('displayRole', {})
    if role.get('status') != 'verified' or role.get('role') != 'primary-display-pib':
        raise ValueError('The embedded asset is not bound to the primary picture property.')
    payload = picture_payload(picture, config)
    image = materialize_static_image(payload, config)
    if (image['width'], image['height']) != (picture['width'], picture['height']):
        raise ValueError('Cached picture dimensions disagree with decoded pixels.')
    pixels = image['data']
    digest = sha256(pixels).hexdigest()
    rep_id = obj['sourceId'] + ':original-field-preview'
    if any(rep['id'] == rep_id for rep in graph['representations']):
        raise ValueError('Original picture representation is already published.')
    directory = output / 'word-assets'
    directory.mkdir(parents=True, exist_ok=True)
    target = directory / (digest + '.png')
    target.write_bytes(pixels)
    artifact = dict(path='word-assets/' + target.name, mediaType='image/png', bytes=len(pixels), sha256=digest,
                    width=image['width'], height=image['height'], **image['provenance'])
    provenance = dict(backend='original-doc-cached-picture', activation='none',
        sourceKind='cached-picture', originalSha256=field.get('originalSha256'),
        sourceField=deepcopy(field.get('locator')), pictureSha256=picture['sha256'],
        pictureSource=deepcopy(picture.get('provenance', {})), **image['provenance'])
    if binding is not None:
        provenance.update(normalizedCorrespondence='explicit-bookmark-bound', normalizationBinding=deepcopy(binding))
    else:
        provenance['normalizedCorrespondence'] = 'not-used'
    graph['representations'].append(dict(id=rep_id, sourceId=obj['sourceId'], ownerId=obj['sourceId'],
        kind='static-image', role='preview', origin='deterministic-transform', status='ready', execution='ready',
        admission='accepted', sourceCoverage='accounted', correctness='not-independently-verified',
        visualMatch='not-verified', artifact=artifact, provenance=provenance))
    obj['representationIds'].insert(0, rep_id)
    obj['attributes'].update(disposition='represented', image=artifact, originalField=deepcopy(field))
    obj['locator']['originalField'] = deepcopy(field.get('locator'))
    if binding is not None:
        obj['attributes']['normalizedFieldBinding'] = deepcopy(binding)
    return artifact
