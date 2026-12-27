"""Build per-revision code assets from a trusted snapshot, before personalisation."""
import base64
import gzip
import hashlib
import json
import logging
import re
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path

from django.http import HttpResponse, HttpResponseNotModified
from django.utils.html import json_script
from django.utils.http import parse_etags

from .site_startup import SITE_DATA

PREFIX = '/media/site-code/'
POLICY = "script-src 'unsafe-inline'; style-src 'unsafe-inline'"
# Run before any external request. A proxy without the new route must not strand
# a signed-in user. A single reload uses the original, self-contained page.
RECOVERY = """
function cabinInlineURL(){
 const url=new URL(location.href);
 url.searchParams.set("cabin_inline","1");
 return url.href;
}
window.addEventListener("error",function(event){
 if(event.target?.hasAttribute?.("data-cabin-required"))location.replace(cabinInlineURL());
},true);
"""


@dataclass(frozen=True)
class Asset:
    url: str
    integrity: str
    content: bytes
    compressed: bytes
    mime: str


def _asset(name, text):
    data = text.encode('utf-8')
    sha = hashlib.sha256(data)
    integrity = 'sha256-' + base64.b64encode(sha.digest()).decode('ascii')
    mime = 'text/css' if name == 'style' else 'text/javascript'
    return Asset(PREFIX + name + '/' + sha.hexdigest(), integrity, data,
                 gzip.compress(data, compresslevel=6, mtime=0), mime + '; charset=utf-8')


def _boundary(text, token):
    if text.count(token) != 1:
        raise ValueError('Missing or ambiguous release boundary: ' + token[:60])
    return text.index(token)


def _chunks(script, static):
    # Move only public, revision-stable UI strings and icons into the signed
    # script. The catalog, permissions, session and account never enter it.
    library = _boundary(script, 'function createCabinLearning(')
    visits = _boundary(script, 'function cabinVisitFilter(')
    invoices = _boundary(script, 'function cabinInvoiceDesk(')
    if not library < invoices < visits or not script[library:visits].rstrip().endswith('return {admin,setup};\n}'):
        raise ValueError('Unknown library footer')
    module = script[library:visits]
    script = script[:library] + script[visits:]
    # Both the classic and expanded release embed these adjacent sections.
    # Keep their actual deployed code, including local resource-group variants.
    food = _boundary(script, '\n const dishes=`')
    travel = _boundary(script, '\n // Coordinates are [longitude, latitude].')
    admin = _boundary(script, 'function createCabinAdmin(')
    start = _boundary(script, '(async function () {\n "use strict";\n var D=JSON.parse(document.getElementById("site-data")')
    if not food < travel < admin < start:
        raise ValueError('Unexpected script order')
    daily = script[travel:admin].rstrip()
    console = script[admin:start].rstrip()
    if not (script[food:travel].rstrip().endswith('pick(true);\n }')
            and daily.endswith('focus(0);scale(1);\n }\n}')
            and console.endswith('return {show:show,leaveRoute:leaveRoute};\n}')):
        raise ValueError('Unknown release footer')
    _boundary(daily, 'function travelView(body){')
    _boundary(script[food:travel], 'function foodView(body){')
    loaders = Path(__file__).with_name('site_lazy.js').read_text(encoding='utf-8')
    # Pass the daybook dialog and icon factory explicitly across the chunk boundary.
    travel_source = daily[:-1].replace('function travelView(body){', 'function travelView(body,dialog,icon){')
    bridge = """
 function foodView(body){return cabinDayTool("food",body,dialog)}
 function travelView(body){return cabinDayTool("travel",body,dialog,icon)}
}
"""
    reader = 'JSON.parse(document.getElementById("site-data").textContent)'
    _boundary(script, reader)
    data = json.dumps(static, ensure_ascii=False, separators=(',', ':'))
    app = script[start:].replace(reader, 'Object.assign(' + reader + ',' + data + ')', 1)
    return {
        'library': 'cabinFeatures.library=(()=>{\n' + module + '\nreturn {createCabinLearning,cabinInvoiceDesk};})();',
        'core': script[:food] + bridge + loaders + '\n' + app,
        'admin': 'cabinFeatures.admin=' + console + ';',
        'food': 'cabinFeatures.food=(()=>{"use strict";' + script[food:travel] + '\nreturn foodView;})();',
        'travel': 'cabinFeatures.travel=(()=>{"use strict";' + travel_source + '\nreturn travelView;})();',
    }


def compile_snapshot(page):
    """No request data or account state is accepted by the asset extractor."""
    scripts = re.findall(r'<script>(.*?)</script>', page, re.S)
    styles = re.findall(r'<style>(.*?)</style>', page, re.S)
    if len(scripts) != 2 or len(styles) != 1 or page.count(POLICY) != 1:
        raise ValueError('Unexpected release template')
    init, script = scripts
    if 'function createCabinAPI(' not in script or 'id="site-bootstrap"' in page:
        raise ValueError('Expected an unpersonalised snapshot')
    match = SITE_DATA.search(page)
    if not match:
        raise ValueError('Missing offline configuration')
    config = json.loads(match[1])
    static = {k: config.pop(k) for k in ('text', 'icons') if k in config}
    page = page[:match.start()] + json_script(config, 'site-data') + page[match.end():]
    assets = {name: _asset(name, code) for name, code in _chunks(script, static).items()}
    css = assets['style'] = _asset('style', styles[0])
    core = assets['core']
    init_code = RECOVERY + init
    init_sum = base64.b64encode(hashlib.sha256(init_code.encode()).digest()).decode('ascii')
    hashes = ' '.join(f"'{assets[k].integrity}'" for k in ('core', 'admin', 'library', 'food', 'travel'))
    policy = f"script-src 'sha256-{init_sum}' {hashes}; style-src 'self' 'unsafe-inline'"
    # Preserve synchronous execution and the original cascade. Preload the core
    # while parsing the rest of the document, without prefetching any features.
    links = (f'<link rel="preload" as="script" href="{core.url}" integrity="{core.integrity}">'
             f'<link rel="stylesheet" data-cabin-required href="{css.url}" integrity="{css.integrity}">')
    attributes = ' '.join(f'data-{key}="{assets[key].url}" data-{key}-hash="{assets[key].integrity}"'
                          for key in ('admin', 'library', 'food', 'travel'))
    main = f'<script data-cabin-required src="{core.url}" integrity="{core.integrity}" {attributes}></script>'
    shell = page.replace(POLICY, policy, 1).replace('<style>' + styles[0] + '</style>', '', 1)
    shell = shell.replace('<script>' + init + '</script>', '<script>' + init_code + '</script>' + links, 1)
    return shell.replace('<script>' + script + '</script>', main, 1), assets


@lru_cache(maxsize=1)
def bundles(page):
    try:
        return compile_snapshot(page)
    except (OSError, ValueError):
        logging.getLogger(__name__).warning('Using inline AuditCabin snapshot', exc_info=True)
        return page, {}


def _accepts_gzip(header):
    for item in header.lower().split(','):
        name, _, params = item.strip().partition(';')
        if name.strip() == 'gzip':
            if not params:
                return True
            weight = re.fullmatch(r'q\s*=\s*(1(?:\.0{0,3})?|0?\.\d{1,3})', params.strip())
            return bool(weight and float(weight[1]) > 0)
    return False


def asset_response(request, page, kind, digest):
    # Only serve known, content-addressed bytes. Never resolve a filesystem path
    # from the URL, or mix catalogue data, session tokens or media into assets.
    if not request.user.is_authenticated or (kind == 'admin' and not request.user.is_staff):
        return HttpResponse(status=404, headers={'Cache-Control': 'no-store'})
    asset = bundles(page)[1].get(kind)
    if not asset or asset.url != PREFIX + kind + '/' + digest:
        return HttpResponse(status=404, headers={'Cache-Control': 'no-store'})
    compressed = _accepts_gzip(request.headers.get('Accept-Encoding', ''))
    etag = '"' + digest + ('-gzip"' if compressed else '"')
    tags = parse_etags(request.headers.get('If-None-Match', ''))
    if '*' in tags or any(tag.removeprefix('W/') == etag for tag in tags):
        response = HttpResponseNotModified()
    else:
        data = asset.compressed if compressed else asset.content
        response = HttpResponse(b'' if request.method == 'HEAD' else data, content_type=asset.mime)
        response['Content-Length'] = str(len(data))
        if compressed:
            response['Content-Encoding'] = 'gzip'
    response['ETag'] = etag
    response['Cache-Control'] = 'private, max-age=31536000, immutable'
    response['Vary'] = 'Accept-Encoding, Cookie'
    response['X-Content-Type-Options'] = 'nosniff'
    return response
