"""Read-only website/configuration checks, including real customization."""
from pathlib import Path
import copy
import argparse
import json
import re
import sys
import shutil
import subprocess
import tempfile
from html.parser import HTMLParser
sys.dont_write_bytecode = True
ROOT = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(ROOT.parent / "C-00-Shared"))
from process_support import run_process
sys.path.insert(0, str(ROOT / "AC-Original Code/src"))
from site_core import (addin_update_manifest, attach_installers, attach_tutorials, display_version,
                       embedded_snapshot, installer_assets, load, payload, render, tutorial_directory)


class Structure(HTMLParser):
    def __init__(self):
        super().__init__(); self.stack = []; self.ids = set()
    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if "id" in attrs:
            assert attrs["id"] not in self.ids, "Duplicate HTML id: " + attrs["id"]
            self.ids.add(attrs["id"])
        if tag not in ("area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "param", "source", "track", "wbr"):
            self.stack.append(tag)
    def handle_endtag(self, tag):
        assert self.stack and self.stack[-1] == tag, "HTML nesting: " + tag
        self.stack.pop()


# rule=R-22
def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--html', type=Path, default=ROOT / 'AA-Program/XyCabin.html')
    args = parser.parse_args()
    config = vars(load(ROOT / "AA-Program/C3-XycabinSite_Configure.py"))
    source = render(config, ROOT)
    structure = Structure(); structure.feed(source); assert not structure.stack
    audio_source = (ROOT / 'AC-Original Code/src/site_audio.js').read_text(encoding='utf-8')
    referenced_ids = set(re.findall(r'el\("([^"\n]+)"\)', audio_source))
    assert referenced_ids <= structure.ids, 'Audio controls absent from HTML: ' + str(referenced_ids - structure.ids)
    auth_source = (ROOT / 'AC-Original Code/src/site_auth.js').read_text(encoding='utf-8')
    auth_ids = set(re.findall(r'el\("([^"\n]+)"\)', auth_source))
    assert auth_ids <= structure.ids, 'Account controls absent from HTML: ' + str(auth_ids - structure.ids)
    assert {'auth-dialog', 'register-open', 'login-open', 'register-form', 'login-form', 'auth-forgot'} <= structure.ids
    assert "form-action 'none'" in source, 'Forms must use the CSRF-protected JSON API, never native navigation'
    embedded = json.loads(re.search(r'<script id="site-data" type="application/json">(.*?)</script>', source, re.S).group(1))
    import base64
    assert set(embedded['icons']) == {'home', 'guide', 'feedback', 'addins', 'skills', 'tools', 'theme', 'music', 'admin'}
    for identity, uri in embedded['icons'].items():
        assert uri.startswith('data:image/png;base64,')
        assert base64.b64decode(uri.split(',', 1)[1], validate=True) == (ROOT / config['ICONS'][identity]).read_bytes()
    for value in ('../outside.png', str(ROOT / 'AC-Original Code/src/assets/icons/home.png'), 'src/site_app.js', 'src/assets/icons/missing.png'):
        invalid = copy.deepcopy(config); invalid['ICONS']['home'] = value
        try:
            render(invalid, ROOT)
            raise AssertionError('invalid icon path accepted: ' + value)
        except ValueError:
            pass
    assert {"word", "excel"}.issubset({p["id"] for p in embedded["products"]})
    assert addin_update_manifest(source, 'excel') is None, "An embedded preview must not advertise an installer"
    with tempfile.TemporaryDirectory() as folder:
        installer = Path(folder) / 'Excel_Iterate_Setup.exe'
        installer.write_bytes(b'MZ test installer')
        page = attach_installers(source, {'excel': installer})
        excel = next(p for p in embedded['products'] if p['id'] == 'excel')
        manifest = addin_update_manifest(page, 'excel')
        assert manifest == {
            'product': 'excel',
            'version': excel['version'],
            'downloadPage': '/#guide/excel/downloads',
            'notes': next((v['summary'] for v in excel['versions'] if v['version'] == excel['version']), ''),
        }
        assert addin_update_manifest(page, 'word') is None, "An Excel-only publication must not advertise WordUpdater"
        word_installer = Path(folder) / 'WordUpdater_Setup.exe'
        word_installer.write_bytes(b'MZ Word updater test installer')
        combined = attach_installers(source, {'excel': installer, 'word': word_installer})
        assert addin_update_manifest(combined, 'excel') == manifest
        word = next(p for p in embedded['products'] if p['id'] == 'word')
        word_manifest = addin_update_manifest(combined, 'word')
        assert word_manifest['product'] == 'word' and word_manifest['version'] == word['version']
        assert word_manifest['downloadPage'] == '/#guide/word/downloads'
        assert addin_update_manifest(combined, 'unknown') is None
        assets = installer_assets(page)['packages']
        assets['excel']['version'] = '65535.0.0'
        assert addin_update_manifest(source, 'excel', assets) is None, "An invalid version must not be published"
    print('Add-in update manifests: version, product isolation, download route and missing-package checks PASS', flush=True)
    assert len(embedded["workflow"]) >= 1
    assert not re.search(r'<(?:script|link)[^>]*(?:src|href)=["\']https?://', source)
    api_source = (ROOT / 'AC-Original Code/src/site_api.js').read_text(encoding='utf-8')
    assert api_source in source and source.count('win.fetch(') == 1
    assert "connect-src 'self'" in source and 'credentials:"same-origin"' in api_source
    assert 'X-CSRFToken' in api_source and 'type="module"' not in source
    assert not re.search(r'(?:window|win)\.localStorage|\blocalStorage\.(?:get|set|remove)', api_source + auth_source)
    assert {'admin-nav', 'admin-content', 'admin-editor', 'logout-button', 'account-name'} <= structure.ids
    assert {'mail-help-dialog', 'mail-help-title', 'mail-help-content', 'mail-help-close', 'mail-help-done'} <= structure.ids
    assert 'navigation-inline-preview' in source and 'navigation-preview-tree' in source
    assert '<iframe' not in source
    assert {'learning-group-' + name for name in ('toggle', 'clear', 'fields', 'value', 'collapse', 'expand')} <= structure.ids
    assert 'learning-group-add' not in structure.ids
    assert not {'guide_toc_hint', 'version_help', 'guide_download_addin_note', 'guide_download_skill_note',
                'guide_download_tools_note', 'guide_download_uploaded_note'}.intersection(embedded['text'])
    # A video and a large image are omitted offline, not renumbered onto the next step.
    build = ROOT / 'AD-Temporary Space/build'
    build.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=build, prefix='guide-slots-') as temp:
        resource = {'id': 'word', 'guides': [{'id': '01', 'title': '演示'}]}
        image_dir = Path(temp) / tutorial_directory(resource, '01', kind='graphic')
        video_dir = Path(temp) / tutorial_directory(resource, '01', kind='video')
        image_dir.mkdir(parents=True)
        video_dir.mkdir(parents=True)
        (video_dir / '01.mp4').touch()
        (image_dir / '02.png').write_bytes(bytes(256 * 1024 + 1))
        (image_dir / '03.png').write_bytes((ROOT / config['ICONS']['home']).read_bytes())
        attach_tutorials(Path(temp), resource, offline=True)
        assert [item['step'] for item in resource['guides'][0]['tutorials']] == [3]
        attach_tutorials(Path(temp), resource)
        assert [item['kind'] for item in resource['guides'][0]['tutorials']] == ['video', 'image', 'image']
    assert "frame-src 'self'" in source and 'createCabinMotion' in source
    assert all(p["guides"] and p["versions"] for p in embedded["products"])
    assert len(embedded['catalog']) == 3
    assert {r['category'] for r in embedded['catalog']} == {'skills', 'tools'}
    app_source = (ROOT / 'AC-Original Code/src/site_app.js').read_text(encoding='utf-8')
    app_ids = set(re.findall(r'\$\("([^"\n]+)"\)', app_source))
    assert app_ids <= structure.ids, 'Page controls absent from HTML: ' + str(app_ids - structure.ids)
    assert {'resource-sidebar', 'resource-tree', 'welcome-page', 'guide', 'feedback', 'search-dialog', 'demo-revenue'} <= structure.ids
    for key, value in [('id', 'word'), ('id', '../escape'), ('category', 'unknown'),
                       ('filename', '../tool.exe'), ('download_url', 'javascript:alert(1)'),
                       ('download_url', 'https://user:pass@example.org/file.zip'),
                       ('download_url', None), ('guides', []), ('guides', [None])]:
        invalid = copy.deepcopy(config)
        invalid['CATALOG'][0][key] = value
        try:
            render(invalid, ROOT)
            raise AssertionError('invalid catalog accepted: ' + key)
        except ValueError:
            pass
    invalid = copy.deepcopy(config)
    invalid['PRODUCTS'][0]['feature_guides'][0] = 999
    try:
        render(invalid, ROOT)
        raise AssertionError('invalid feature route accepted')
    except ValueError:
        pass
    for product in embedded['products']:
        folder = {'word': 'C-02-WordUpdater', 'excel': 'C-01-ExcelIterate'}[product['id']]
        project_root = ROOT.parent / folder
        if not project_root.is_dir():
            print('SKIP: 单加载项环境未携带另一项目日志：' + folder, flush=True)
            continue
        devlog = (ROOT.parent / 'C-04-Devlog/B1-Project-Files.md').read_text(encoding='utf-8-sig')
        chapter = {'word': 'WordUpdater 项目档案', 'excel': 'Excel-Iterate 项目档案'}[product['id']]
        sections = re.split(r'(?m)^# ', devlog)
        block = next((s for s in sections if s.split('\n', 1)[0].strip().endswith(chapter)), None)
        assert block is not None, 'Website/devlog chapter missing: ' + product['id']
        rows = re.findall(r'^\|\s*(\d+(?:\.\d+){2,3})\s*\|\s*(.*?)\s*\|\s*$', block, re.M)
        history = {display_version(version): summary for version, summary in rows}
        assert set(history) == {v['version'] for v in product['versions']}, 'Website/devlog version sets differ'
        for item in product['versions']:
            summary = item['summary']
            assert summary == history[item['version']], 'Website/devlog summary differs: ' + product['id'] + item['version']
            assert len(summary) <= 200
            numbers = re.findall(r'(?:^|；)\s*(\d+)\.\s+', summary)
            assert numbers == [str(i) for i in range(1, len(numbers) + 1)] and numbers, 'Version features need ordered numbering'
    assert 'data-text="hero_secondary"' not in source
    assert embedded['sound']['enabled'] is config['SOUND']['enabled']
    assert embedded['feedback']['emails'] == config['FEEDBACK']['emails']
    assert 'versions_all' not in embedded['text'] and 'filter="all"' not in source
    assert '06 / FEEDBACK' not in source and 'id="sound-toggle"' in source
    custom = {k: copy.deepcopy(config[k]) for k in ("SITE", "FOOTER_LINKS", "TEXT", "PRODUCTS", "WORKFLOW", "FUTURE", "THEME", "SOUND", "BACKGROUND", "FEEDBACK", "DOWNLOADS")}
    custom["SITE"]["title"] = '自定义小屋 </script><script>alert(1)</script>'
    custom["PRODUCTS"][0]["guides"][0]["steps"] = ["__SITE_THEME__ & 新步骤"]
    custom["TEXT"]["hero_primary"] = "自定义入口"
    custom["PRODUCTS"][0]["name"] = "自定义项目名称"
    custom['SOUND'].update(enabled=False, gain=0.02, frequency_hz=880)
    custom['FEEDBACK'].update(emails=['custom@example.org'], intro='反馈 </script> & 自定义', subject='新增功能建议')
    custom['THEME'].update(version_fill='#123456', version_selected_fill='#234567', version_text='#abcdef')
    custom["FOOTER_LINKS"][0] = ("栏目 <A>", [("链接 & 示例", "#welcome")])
    changed = render(custom, ROOT)
    assert 'aria-controls="footer-menu-1">栏目 &lt;A&gt;</button>' in changed
    assert 'data-route="#welcome">链接 &amp; 示例</a>' in changed
    for index in range(1, 4):
        assert changed.count(f'class="footer-trigger" aria-expanded="false" aria-controls="footer-menu-{index}"') == 1
        assert changed.count(f'class="footer-menu" id="footer-menu-{index}" hidden') == 1
    invalid_links = copy.deepcopy(custom)
    invalid_links["FOOTER_LINKS"][0] = ("测试", [("站外", "https://example.test")])
    try:
        render(invalid_links, ROOT)
    except ValueError as error:
        assert "页脚链接" in str(error)
    else:
        raise AssertionError("External footer routes must be rejected")
    custom_data = json.loads(re.search(r'<script id="site-data" type="application/json">(.*?)</script>', changed, re.S).group(1))
    assert custom_data["site"]["title"] == custom["SITE"]["title"]
    assert "<script>alert(1)</script>" not in changed
    assert custom_data["products"][0]["guides"][0]["steps"] == ["__SITE_THEME__ & 新步骤"]
    assert custom_data["text"]["hero_primary"] == "自定义入口"
    assert custom_data["products"][0]["name"] == "自定义项目名称"
    assert custom_data['sound']['enabled'] is False and custom_data['sound']['frequency_hz'] == 880
    assert custom_data['feedback'] == custom['FEEDBACK']
    assert '--version-fill:#123456' in changed and '--version-selected-fill:#234567' in changed and '--version-text:#abcdef' in changed
    for key, value in (('gain', float('nan')), ('duration_ms', 0), ('frequency_hz', True), ('enabled', 'yes'), ('waveform', 'invalid'), ('max_gain', 0), ('max_gain', 0.01)):
        invalid = copy.deepcopy(custom)
        invalid['SOUND'][key] = value
        try:
            render(invalid, ROOT)
            raise AssertionError('invalid sound accepted: ' + key)
        except ValueError:
            pass
    assert embedded['background'] == payload(config, ROOT)['background']
    assert 0 <= embedded['sound']['gain'] <= embedded['sound']['max_gain'] <= 1
    assert '__SITE_AUDIO__' not in source and 'src="site_audio.js"' not in source
    assert embedded['background']['play_on_first_interaction'] is config['BACKGROUND']['play_on_first_interaction']
    assert 'cabinAudio.interaction(event)' in source and 'target.closest("#audio-panel")' in source
    for key, value in (('volume', float('nan')), ('volume', True), ('volume', 1.1), ('max_gain', 0), ('max_gain', True), ('max_gain', 1.1), ('autoplay', 'yes'), ('play_on_first_interaction', 'yes'), ('default_scene', 'unknown'), ('scenes', [])):
        invalid = copy.deepcopy(custom); invalid['BACKGROUND'][key] = value
        try:
            render(invalid, ROOT); raise AssertionError('invalid background accepted: ' + key)
        except ValueError:
            pass
    changed_audio = copy.deepcopy(custom)
    changed_audio['BACKGROUND']['scenes'][0]['name'] = '自定义暖阳 </script>'
    changed_audio['BACKGROUND']['default_scene'] = 'afternoon'
    changed_audio['BACKGROUND']['volume'] = 0.7
    audio_data = payload(changed_audio, ROOT)['background']
    assert audio_data['default_scene'] == 'afternoon' and audio_data['volume'] == 0.7 and audio_data['scenes'][0]['name'].endswith('</script>')
    for value in ('src/assets/missing.mp3', '../escape.mp3', str(ROOT / 'AC-Original Code/src/assets/tranquility.mp3'), 'src/site_audio.js'):
        invalid = copy.deepcopy(custom); invalid['BACKGROUND']['scenes'][1]['audio_file'] = value
        try:
            render(invalid, ROOT); raise AssertionError('invalid/missing audio asset accepted')
        except ValueError:
            pass
    invalid = copy.deepcopy(custom)
    invalid['FEEDBACK']['emails'] = ['bad@example.org\r\nBcc:test@example.org']
    try:
        render(invalid, ROOT)
        raise AssertionError('invalid feedback address accepted')
    except ValueError:
        pass
    assert 'data-theme="' + config['THEME']['default_mode'] + '"' in source
    for value in ('system', None):
        invalid = copy.deepcopy(custom)
        invalid['THEME']['default_mode'] = value
        try:
            render(invalid, ROOT)
            raise AssertionError('invalid default theme accepted')
        except ValueError:
            pass
    for value in ('http://mail.example.org/', 'javascript:alert(1)', 'https://user:pass@mail.example.org/', 'https://mail.example.org/\n'):
        invalid = copy.deepcopy(custom)
        invalid['FEEDBACK']['webmail_urls'] = {'example.org': value}
        try:
            render(invalid, ROOT)
            raise AssertionError('invalid webmail URL accepted: ' + value)
        except ValueError:
            pass
    assert embedded['feedback']['webmail_urls'] == config['FEEDBACK']['webmail_urls']
    assert 'mail.target="_blank";mail.rel="noopener noreferrer"' in source
    head = source.split('</head>', 1)[0]
    assert '/^(light|dark)$/.test(theme)' in head
    assert 'root.dataset.palette === "mono" ? root.dataset.monoTheme : root.dataset.standardTheme' in head
    assert 'value="mono"' in source and embedded['text']['palette_mono']
    custom["THEME"]["accent"] = "red; background:url(https://example.com)"
    try:
        render(custom, ROOT)
        raise AssertionError("invalid theme accepted")
    except ValueError:
        pass
    output = args.html
    output_text=output.read_bytes().decode("utf-8")
    assert embedded_snapshot(output_text) == source, "Website preview is stale"
    import base64,hashlib
    for identity,pack in installer_assets(output_text)['packages'].items():
        content=base64.b64decode(pack['base64'],validate=True)
        assert content.startswith(b'MZ') and len(content)==pack['bytes'] and hashlib.sha256(content).hexdigest()==pack['sha256']
        assert pack['version']==next(p['version'] for p in embedded['products'] if p['id']==identity)
    for value in ('http://example.org/','javascript:alert(1)','https://user:pass@example.org/','https://example.org/\n'):
        invalid=copy.deepcopy(custom);invalid['DOWNLOADS']['word']['baidu']=value
        try:render(invalid,ROOT);raise AssertionError('invalid download accepted')
        except ValueError:pass
    assert 'data-text="hero_immediate"' in source and 'id="download-main"' in source
    assert 'data-route="#welcome/downloads"' in source and 'href="#' not in source.split('<script id="site-data"')[0] and 'data-page="home"' not in source
    assert not {'resources', 'strip', 'hero-switch'} & structure.ids
    home = source.split('<div id="welcome-page"', 1)[1].split('<section id="versions"', 1)[0]
    assert re.findall(r'^<section id="welcome-([a-z]+)"', home, re.M) == [
        'view', 'map', 'theatre', 'downloads', 'pulse']
    assert {'cabin-map', 'theatre-tabs', 'theatre-preview', 'welcome-visits',
            'home-releases', 'welcome-updates', 'hero-stats'} <= structure.ids
    assert not {'welcome-life','home-daybook','home-community'} & structure.ids
    assert 'data-route="#welcome/map"' in home and '<h4>' not in home
    assert 'role="tablist"' in home and 'role="tabpanel"' in home
    node = shutil.which("node")
    if node:
        for script in re.findall(r'<script(?:\s[^>]*)?>(.*?)</script>', source, re.S):
            if script.lstrip().startswith('{'):
                continue
            run_process([node, '--check'], input=script, text=True, encoding='utf-8', check=True)
        run_process([node, str(ROOT / "AC-Original Code/src/tools/guide_probe.js"), str(output)], check=True)
        run_process([node, str(ROOT / "AC-Original Code/src/tools/download_probe.js"), str(output)], check=True)
        run_process([node, str(ROOT / "AC-Original Code/src/tools/auth_probe.js"), str(output)], check=True)
        run_process([node, str(ROOT / "AC-Original Code/src/tools/review_probe.js"), str(output)], check=True)
        run_process([node, str(ROOT / "AC-Original Code/src/tools/learning_probe.js")], check=True)
        run_process([node, str(ROOT / "AC-Original Code/src/tools/session_probe.js"), str(output)], check=True)
        run_process([node, str(ROOT / "AC-Original Code/src/tools/motion_probe.js")], check=True)
        run_process([node, str(ROOT / "AC-Original Code/src/tools/audio_probe.js"), str(output)], check=True)
        # Test customized gain/volume/scene with the same production controller.
        (ROOT / "AD-Temporary Space/build").mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", suffix=".html", prefix="audio-custom-", dir=ROOT / "AD-Temporary Space/build", delete=False) as temporary:
            temporary.write(render(changed_audio, ROOT)); custom_path = Path(temporary.name)
        try:
            run_process([node, str(ROOT / "AC-Original Code/src/tools/audio_probe.js"), str(custom_path)], check=True)
        finally:
            custom_path.unlink()
    else:
        print("SKIP: 缺少 Node.js；脚本语法及 guide/auth/learning/motion/audio/download 探针未执行，相关交互另行验收（记入门禁摘要）")
    print("SiteProbe: central source, project histories, sound/feedback/HTTPS customization, default theme, escaping, version sources and current preview PASS")


if __name__ == "__main__":
    main()
