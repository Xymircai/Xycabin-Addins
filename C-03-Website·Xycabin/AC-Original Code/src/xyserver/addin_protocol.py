"""Wire format shared by the standalone publisher and the two signed HTTPS views."""
import base64
import hashlib
import json
import secrets
import time

from cryptography.hazmat.primitives.serialization import Encoding, PublicFormat

DOMAIN = b'auditcabin-addin-publish-v1\0'
BASE = '/api/automation/release-downloads/'
SLUGS = ('word', 'excel')
WINDOW = 300


def digest(data):
    return hashlib.sha256(data).hexdigest()


def fingerprint(key):
    blob = key.public_bytes(Encoding.OpenSSH, PublicFormat.OpenSSH).split()[1]
    raw = hashlib.sha256(base64.b64decode(blob)).digest()
    return 'SHA256:' + base64.b64encode(raw).decode().rstrip('=')


def message(method, path, envelope):
    return DOMAIN + method.encode('ascii') + b'\n' + path.encode('ascii') + b'\n' + envelope.encode('ascii')


def signed_request(key, slug='', version='', mode='status', notes='', binary=b''):
    """The first signed length delimits UTF-8 notes. The remaining bytes are the installer."""
    method, path = ('POST', BASE + slug + '/') if slug else ('GET', BASE)
    text = notes.encode('utf8')
    meta = dict(slug=slug, version=version, mode=mode, time=int(time.time()), nonce=secrets.token_hex(16),
                size=len(binary), sha256=digest(binary), notes_size=len(text), notes_sha256=digest(text))
    envelope = base64.b64encode(json.dumps(meta, separators=(',', ':')).encode()).decode()
    signature = key.sign(message(method, path, envelope))
    headers = {'X-Addin-Request': envelope, 'X-Addin-Signature': base64.b64encode(signature).decode(),
               'X-Addin-Device': fingerprint(key.public_key()), 'Cache-Control': 'no-store'}
    return method, path, headers, text + binary
