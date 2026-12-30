import base64
import hashlib
import json
import re
from functools import lru_cache
from html import escape

from django.utils.html import json_script

from site_core import IMAGE_TYPES, hero_stats

SITE_DATA = re.compile(r'<script id="site-data" type="application/json">(.*?)</script>', re.S)
HERO_STATS = re.compile(r'(<div id="hero-stats" class="hero-meta">).*?(</div><!--hero-stats-->)', re.S)
ACCOUNT_NAME = re.compile(r'(<span id="account-name"[^>]*>).*?(</span>)', re.S)
ACCOUNT_CONTROL = re.compile(r'<(?:a|button|span) id="(register-open|login-open|account-name|logout-button|admin-nav)"[^>]*>')
SITE_COPY = re.compile(r'(<(?P<tag>span|strong|p)\b[^>]*data-site="(?P<key>title|intro)"[^>]*>)[^<]*(</(?P=tag)>)')


BRAND_NAME = 'FinAxis'
LEGACY_BRANDS = ('AuditCabin', 'XyCabin')


def display_brand(value):
    for old in LEGACY_BRANDS:
        value = value.replace(old, BRAND_NAME)
    return value


def online_snapshot(snapshot):
    """Keep the offline delivery intact and request large online media on demand."""
    match = SITE_DATA.search(snapshot)
    data = json.loads(match[1])
    # Published snapshots retain their original site-data. Normalize the public
    # copy before it is split between the gate, the inline page and core.js.
    labels = data['text']
    for key in ('auth_login_title', 'auth_register_intro', 'auth_preview', 'team_intro'):
        if key in labels:
            labels[key] = display_brand(labels[key])
    if labels.get('nav_welcome') == 'Cabin':
        labels['nav_welcome'] = 'Hub'
    if 'site' in data:
        for key in ('title', 'intro'):
            if key in data['site']:
                data['site'][key] = display_brand(data['site'][key])
    media = {}

    def register(payload, content_type):
        content = base64.b64decode(payload, validate=True)
        identity = hashlib.sha256(content_type.encode() + b'\0' + content).hexdigest()
        media[identity] = (content, content_type)
        return '/media/site-assets/' + identity

    def unembed_image(record, field):
        source = record.get(field, '')
        if not source.startswith('data:'):
            return
        header, payload = source[5:].split(',', 1)
        content_type, encoding = header.split(';', 1)
        if content_type in IMAGE_TYPES.values() and encoding == 'base64':
            record[field] = register(payload, content_type)

    for member in data.get('team_members', []):
        unembed_image(member, 'photo')
    for group in data.get('media', {}).values():
        for block in group:
            unembed_image(block, 'src')
            unembed_image(block, 'poster')
    for scene in data['background']['scenes']:
        payload = scene.pop('audio_base64', None)
        if payload:
            scene['audio_url'] = register(payload, 'audio/mpeg')

    return (snapshot[:match.start()] + json_script(data, 'site-data') + snapshot[match.end():],
            media, data['text'])


@lru_cache(maxsize=1)
def _online_template(snapshot):
    """Only cache the static catalog-free revision, before applying any identity."""
    # Online data arrives in the permission-filtered bootstrap, including for direct URL loads.
    def remove_offline_catalog(match):
        data = json.loads(match[1])
        for key in ('products', 'catalog', 'downloads', 'welcome_downloads'):
            data.pop(key, None)
        return json_script(data, 'site-data')

    return SITE_DATA.sub(remove_offline_catalog, snapshot, count=1)


def signed_in_shell(page, bootstrap, labels):
    page = _online_template(page)
    user = bootstrap['user']
    role = ('admin' if user['is_admin'] else 'user') if user else 'guest'
    page = page.replace('data-role="guest"', f'data-role="{role}"', 1)
    visible = {'account-name', 'logout-button'} if user else {'login-open', 'register-open'}
    if user and user['is_admin']:
        visible.add('admin-nav')

    def account_visibility(match):
        tag = re.sub(r' hidden(?=[ >])', '', match[0])
        return tag if match[1] in visible else tag[:-1] + ' hidden>'

    page = ACCOUNT_CONTROL.sub(account_visibility, page)
    page = ACCOUNT_NAME.sub(lambda match: match[1] + escape((user.get('nickname') or user['username']) if user else '') + match[2], page, count=1)
    site = bootstrap['public']['site']
    page = SITE_COPY.sub(lambda match: match[1] + escape(site[match['key']]) + match[4], page)
    title = escape(labels['nav_welcome'] + ' · ' + site['title'])
    page = re.sub(r'(<title>).*?(</title>)', lambda match: match[1] + title + match[2], page, count=1)
    stats = hero_stats(bootstrap['public']['products'], labels)
    return HERO_STATS.sub(lambda match: match[1] + stats + match[2], page, count=1)
