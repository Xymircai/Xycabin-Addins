"""Assemble the guest login page from the site's existing account dialog and theme."""

import json
import re
from functools import lru_cache

from django.conf import settings


@lru_cache(maxsize=1)
def login_page(snapshot):
    head, body = snapshot.split('</head>', 1)
    head = re.sub(r'<meta name="description"[^>]*>\s*', '', head)
    markup = re.search(r'<dialog id="auth-dialog".*?</dialog>', body, re.S)[0]
    registration = re.search(r'<div class="site-registration">.*?</div>', body, re.S)
    data = re.search(r'<script id="site-data" type="application/json">(.*?)</script>', body, re.S)[1]
    labels = {key: value for key, value in json.loads(data)['text'].items() if key.startswith('auth_')}
    payload = json.dumps({'text': labels}, ensure_ascii=False).replace('<', '\\u003c')
    scripts = '\n'.join((settings.SITE_ROOT / 'AC-Original Code/src' / path).read_text(encoding='utf-8')
                        for path in ('site_api.js', 'site_auth.js', 'site_gate.js'))
    return (head + '</head><body id="login-gate"><div id="welcome-view" aria-hidden="true"></div>'
            '<div hidden><button id="login-open"></button><button id="register-open"></button>'
            '<span id="account-name"></span><button id="logout-button"></button></div>'
            '<noscript>请启用 JavaScript 后登录 AuditCabin。</noscript>' + markup +
            ('<footer>' + registration[0] + '</footer>' if registration else '') +
            f'<script id="gate-data" type="application/json">{payload}</script>'
            f'<script>{scripts}</script></body></html>')
