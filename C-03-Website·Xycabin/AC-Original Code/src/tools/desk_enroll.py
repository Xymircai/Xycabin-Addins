"""Package the separately authorized Shanghai operator-console installation."""
from pathlib import Path
import base64
import hashlib
import sys
import zlib

deploy = Path(__file__).resolve().parent/'deploy'
body = (deploy/'server_files_service.py').read_bytes()
digest = hashlib.sha256(body).hexdigest()
compile(body, 'desk', 'exec')
payload = base64.encodebytes(zlib.compress(body,9)).decode('ascii').strip()
script = (deploy/'server_files_setup.sh.in').read_text('utf8').replace('__PAYLOAD__',payload).replace('__SHA__',digest)
compile('\n'.join(script.splitlines()[1:-1]), 'setup', 'exec')
artifact = Path(sys.argv[1])
if artifact.exists() and artifact.read_bytes()!=script.encode():
    raise SystemExit('Use a new filename')
artifact.write_bytes(script.encode())
print('PASS controller',digest,'console',hashlib.sha256(script.encode()).hexdigest())
