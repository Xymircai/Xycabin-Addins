"""Build a self-contained, offline website from C3-XycabinSite_Configure.py."""
from pathlib import Path
import copy
import argparse
import base64
import html
import json
import math
import hashlib
import re
import sys
from tempfile import NamedTemporaryFile
from types import ModuleType
from urllib.parse import quote, urlsplit
from configurators import CONFIGURE, BY_PRODUCT
sys.dont_write_bytecode = True

FAVICON_FILE = "AC-Original Code/src/site_favicon.ico"
FAVICON_TYPE = "image/vnd.microsoft.icon"


VERSION_PART = r'(?:0|[1-9][0-9]{0,9})'
VERSION_NUMBER = re.compile(rf'{VERSION_PART}(?:\.{VERSION_PART}){{2}}')
LEGACY_VERSION = re.compile(rf'{VERSION_PART}(?:\.{VERSION_PART}){{3}}')


def release_version(value, *, legacy=False):
    """Validate website versions and recognize the original installer format when reading old data."""
    version = value.removeprefix('v') if isinstance(value, str) else ''
    if not VERSION_NUMBER.fullmatch(version) and not (legacy and LEGACY_VERSION.fullmatch(version)):
        return ''
    if any(int(part) > 2147483647 for part in version.split('.')):
        return ''
    return version


def display_version(value):
    version = release_version(value, legacy=True)
    if version and version.count('.') == 3 and version.endswith('.0'):
        return version[:-2]
    return version or value


def load(path):
    path = Path(path).resolve()
    module = ModuleType("_xy_site_config")
    module.__file__ = str(path)
    exec(compile(path.read_bytes(), str(path), "exec"), vars(module))
    return module


MEDIA_FOLDERS = {
    'welcome': '01-A-Cabin', 'addins': '02-WPS插件', 'skills': '03-Skill仓库',
    'tools': '04-效率工具', 'upload': '05-欢迎上传', 'team': '06-开发团队', 'feedback': '07-问题反馈',
}
IMAGE_TYPES = {'.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
               '.webp': 'image/webp', '.gif': 'image/gif', '.svg': 'image/svg+xml'}
VIDEO_TYPES = {'.mp4': 'video/mp4', '.webm': 'video/webm'}
TUTORIAL_TYPES = {**VIDEO_TYPES, '.gif': IMAGE_TYPES['.gif'], '.webp': IMAGE_TYPES['.webp']}
GUIDE_ID = re.compile(r'[a-z0-9][a-z0-9_-]{0,31}')


def identify_guides(resource):
    """Legacy guides use their previous position as the initial, stable identifier."""
    used = set()
    for index, guide in enumerate(resource.get('guides', []), 1):
        identity = guide.get('id', f'{index:02d}')
        if not isinstance(identity, str) or not GUIDE_ID.fullmatch(identity) or identity in used:
            raise ValueError(f"{resource['id']} 的功能标识须有效且唯一")
        guide['id'] = identity
        used.add(identity)


def tutorial_directory(resource, identity):
    if not GUIDE_ID.fullmatch(identity) or not re.fullmatch(r'[a-z][a-z0-9_-]{0,63}', resource['id']):
        raise ValueError('无效的资源或功能标识')
    category = resource.get('category', 'addins')
    page = category if category in ('addins', 'skills', 'tools') else 'upload'
    return Path('AB-Graphic') / MEDIA_FOLDERS[page] / '功能介绍' / resource['id'] / identity


def tutorial_files(root, resource, identity):
    folder = root.resolve() / tutorial_directory(resource, identity)
    if not folder.is_dir() or folder.resolve() != folder:
        return []
    return sorted((path for path in folder.iterdir() if path.is_file() and not path.is_symlink()
                   and path.suffix.lower() in TUTORIAL_TYPES), key=lambda path: path.name.casefold())


def attach_tutorials(root, resource, *, offline=False):
    for guide in resource['guides']:
        items = []
        for path in tutorial_files(root, resource, guide['id']):
            image = path.suffix.lower() not in VIDEO_TYPES
            url = f"/media/tutorials/{resource['id']}/{guide['id']}/{quote(path.name, safe='')}"
            items.append({
                'kind': 'image' if image else 'video',
                'src': inline_image(path) if offline and image else url,
                'alt': guide['title'],
            })
        if items:
            guide['tutorials'] = items
    return resource


def graphic_path(root, relative, suffixes, section=None):
    if not isinstance(relative, str) or not relative or Path(relative).is_absolute():
        raise ValueError('素材须填写 AB-Graphic 内的相对路径')
    graphics = (root / 'AB-Graphic').resolve()
    source = (root / relative).resolve()
    folder = graphics / section if section else graphics
    if not graphics.is_relative_to(root.resolve()) or not source.is_relative_to(folder) or source.suffix.lower() not in suffixes or not source.is_file():
        raise ValueError('素材缺失、格式不支持或越出对应栏目：' + relative)
    return source


def inline_image(path):
    return 'data:' + IMAGE_TYPES[path.suffix.lower()] + ';base64,' + base64.b64encode(path.read_bytes()).decode('ascii')


def page_media(config, root):
    groups = config.get('MEDIA', {})
    if not isinstance(groups, dict) or not set(groups).issubset(MEDIA_FOLDERS):
        raise ValueError('MEDIA 须按网站标签配置素材列表')
    presentation, videos = {}, {}
    for page, items in groups.items():
        if not isinstance(items, list):
            raise ValueError('栏目素材须为列表：' + page)
        blocks = []
        for item in items:
            if not isinstance(item, dict) or any(not isinstance(item.get(key, ''), str) for key in ('alt', 'caption', 'poster')):
                raise ValueError('素材条目需填写文件路径及可选图片说明、封面')
            path = graphic_path(root, item.get('file'), IMAGE_TYPES.keys() | VIDEO_TYPES.keys(), MEDIA_FOLDERS[page])
            caption = item.get('caption', '')
            block = {'caption': caption, 'alt': item.get('alt') or caption}
            if path.suffix.lower() in VIDEO_TYPES:
                media_id = hashlib.sha256(path.relative_to(root.resolve()).as_posix().encode('utf-8')).hexdigest()[:24]
                videos[media_id] = (path, VIDEO_TYPES[path.suffix.lower()])
                block.update(kind='video', src='/media/' + media_id)
                if item.get('poster'):
                    block['poster'] = inline_image(graphic_path(root, item['poster'], IMAGE_TYPES, MEDIA_FOLDERS[page]))
            else:
                block.update(kind='image', src=inline_image(path))
            blocks.append(block)
        if blocks:
            presentation[page] = blocks
    return presentation, videos


def normalize_web_directory(groups):
    if not isinstance(groups, list) or len(groups) > 24:
        raise ValueError('网址导航最多支持 24 个分组')

    def field(row, key, label, limit, required=True):
        value = row.get(key, '')
        if not isinstance(value, str) or len(value.strip()) > limit or (required and not value.strip()):
            raise ValueError(f'{label}须填写有效文字，最多 {limit} 个字符')
        return value.strip()

    directory, group_names, total = [], set(), 0
    for group in groups:
        if not isinstance(group, dict) or not isinstance(group.get('links'), list):
            raise ValueError('请选择有效的网址分组')
        name = field(group, 'name', '分组名称', 60)
        if name.casefold() in group_names:
            raise ValueError('网址分组名称不能重复')
        group_names.add(name.casefold())
        total += len(group['links'])
        if total > 150:
            raise ValueError('网址导航最多支持 150 个网址')
        links = []
        for entry in group['links']:
            if not isinstance(entry, dict):
                raise ValueError('请填写有效的网址信息')
            url = field(entry, 'url', '网址', 2000)
            try:
                address = urlsplit(url)
                valid = (address.scheme == 'https' and bool(address.hostname) and address.username is None
                         and address.password is None and address.port != 0
                         and not re.search(r'[\\\s\x00-\x1f\x7f]', url))
            except ValueError:
                valid = False
            if not valid:
                raise ValueError('网址须为有效的 HTTPS 链接')
            links.append({'name': field(entry, 'name', '网址名称', 80),
                          'description': field(entry, 'description', '说明', 160, required=False), 'url': url})
        directory.append({'name': name, 'links': links})
    return directory


def payload(config, root):
    data = {key.lower(): copy.deepcopy(config[key]) for key in ("SITE", "TEXT", "PRODUCTS", "WORKFLOW", "FUTURE", "SOUND", "BACKGROUND", "FEEDBACK", "DOWNLOADS")}
    data['categories'] = copy.deepcopy(config.get('CATEGORIES', []))
    data['web_directory'] = normalize_web_directory(config.get('WEB_DIRECTORY', []))
    members = config.get('TEAM_MEMBERS', [])
    if not isinstance(members, list):
        raise ValueError('TEAM_MEMBERS 须为团队成员列表')
    data['team_members'] = []
    fields = ('name', 'signature', 'responsibility', 'school', 'photo')
    for member in members:
        if not isinstance(member, dict) or any(not isinstance(member.get(key, ''), str) for key in fields) or not member.get('name', '').strip():
            raise ValueError('团队成员须填写姓名，其余资料须为字符串')
        details = {key: member.get(key, '') for key in fields}
        if details['photo']:
            details['photo'] = inline_image(graphic_path(root, details['photo'], IMAGE_TYPES, MEDIA_FOLDERS['team']))
        data['team_members'].append(details)
    icons = config.get('ICONS', {})
    if not isinstance(icons, dict):
        raise ValueError('ICONS 必须是图标路径字典')
    data['icons'] = {}
    for identity, relative in icons.items():
        if identity not in ('home', 'guide', 'feedback', 'addins', 'skills', 'tools', 'theme', 'music', 'admin') or not isinstance(relative, str) or Path(relative).is_absolute():
            raise ValueError('图标必须使用已支持的名称和项目内相对 PNG 路径')
        asset = graphic_path(root, relative, ('.png',))
        content = asset.read_bytes()
        if not content.startswith(b'\x89PNG\r\n\x1a\n'):
            raise ValueError('图标不是有效 PNG：' + relative)
        data['icons'][identity] = 'data:image/png;base64,' + base64.b64encode(content).decode('ascii')
    data['catalog'] = copy.deepcopy(config.get('CATALOG', []))
    if not isinstance(data['catalog'], list):
        raise ValueError('CATALOG 必须是资源列表')
    catalog_ids = {'word', 'excel'}
    for resource in data['catalog']:
        if not isinstance(resource, dict):
            raise ValueError('CATALOG 资源必须是字典')
        identity = resource.get('id', '')
        if not isinstance(identity, str) or not re.fullmatch(r'[a-z][a-z0-9_-]*', identity) or identity in catalog_ids:
            raise ValueError('资源 id 必须唯一且为小写字母、数字、下划线或连字符')
        catalog_ids.add(identity)
        if resource.get('category') not in ('skills', 'tools'):
            raise ValueError('资源分类必须是 skills 或 tools')
        for key in ('name', 'version', 'summary', 'purpose', 'filename'):
            if not isinstance(resource.get(key), str) or not resource[key].strip():
                raise ValueError('资源字段缺失：' + key)
        if not re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9._-]*\.(zip|exe)', resource['filename']):
            raise ValueError('资源下载文件名必须是单一 ZIP 或 EXE 文件名')
        url = resource.get('download_url', '')
        if not isinstance(url, str):
            raise ValueError('资源下载地址必须是字符串')
        if url:
            parsed = urlsplit(url)
            if re.search(r'[\s\x00-\x1f]', url) or parsed.scheme != 'https' or not parsed.hostname or parsed.username is not None or parsed.password is not None:
                raise ValueError('资源下载地址必须为无账号密码的 HTTPS 地址')
        if not isinstance(resource.get('guides'), list) or not resource['guides']:
            raise ValueError('资源至少需要一条功能介绍')
        for guide in resource['guides']:
            if not isinstance(guide, dict) or any(not isinstance(guide.get(k), str) for k in ('title', 'summary', 'note')) or not isinstance(guide.get('steps'), list) or not guide['steps'] or any(not isinstance(step, str) or not step.strip() for step in guide['steps']):
                raise ValueError('资源功能介绍必须包含标题、摘要、步骤和说明')
    if not data["products"] or not data["workflow"] or not data["future"]:
        raise ValueError("网站的项目、开发流程和未来计划不能为空")
    sound = data["sound"]
    if type(sound["enabled"]) is not bool or sound["waveform"] not in ("sine", "triangle", "square", "sawtooth"):
        raise ValueError("SOUND.enabled 须为布尔值，waveform 须为浏览器支持的波形")
    for key, low, high in (("frequency_hz", 20, 20000), ("duration_ms", 10, 500), ("gain", 0, 1), ("max_gain", 0.01, 1)):
        value = sound[key]
        if type(value) not in (int, float) or not math.isfinite(value) or not low <= value <= high:
            raise ValueError("SOUND." + key + " 超出有效范围")
    if sound["gain"] > sound["max_gain"]:
        raise ValueError("SOUND.gain 不可大于 max_gain")
    background = data["background"]
    value = background["volume"]
    if type(value) not in (int, float) or not math.isfinite(value) or not 0 <= value <= 1:
        raise ValueError("BACKGROUND.volume 须为0～1的有限数值")
    value = background["max_gain"]
    if type(value) not in (int, float) or not math.isfinite(value) or not 0 < value <= 1:
        raise ValueError("BACKGROUND.max_gain 须为大于0且不超过1的有限数值")
    if type(background["autoplay"]) is not bool:
        raise ValueError("BACKGROUND.autoplay 须为布尔值")
    background.setdefault("play_on_first_interaction", True)
    if type(background["play_on_first_interaction"]) is not bool:
        raise ValueError("BACKGROUND.play_on_first_interaction 须为布尔值")
    scenes = background["scenes"]
    if not isinstance(scenes, list) or not scenes:
        raise ValueError("BACKGROUND.scenes 至少须保留一种音景")
    ids = set()
    for scene in scenes:
        if scene["id"] not in ("afternoon", "tranquility") or scene["id"] in ids:
            raise ValueError("背景音景id须为已支持且不重复的算法名称")
        ids.add(scene["id"])
        if any(not isinstance(scene[k], str) or not scene[k].strip() for k in ("name", "description")):
            raise ValueError("音景名称与描述须为非空字符串")
        if scene["id"] == "tranquility":
            relative = scene.get("audio_file")
            if not isinstance(relative, str) or not relative or Path(relative).is_absolute():
                raise ValueError("audio_file 必须是网站项目内的相对MP3路径")
            asset = graphic_path(root, relative, ('.mp3',))
            scene["audio_base64"] = base64.b64encode(asset.read_bytes()).decode("ascii")
    if background["default_scene"] not in ids:
        raise ValueError("默认背景音必须在scenes中")
    feedback = data["feedback"]
    if any(not isinstance(feedback[key], str) for key in ("title", "intro", "subject", "hint")):
        raise ValueError("问题反馈文案须为字符串")
    if not isinstance(feedback["emails"], list) or not feedback["emails"]:
        raise ValueError("问题反馈至少需要一个邮箱")
    for email in feedback["emails"]:
        if not isinstance(email, str) or not re.fullmatch(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", email):
            raise ValueError("无效反馈邮箱：" + str(email))
    urls = feedback.get("webmail_urls", {})
    if not isinstance(urls, dict):
        raise ValueError("FEEDBACK.webmail_urls 须为邮箱域名到 HTTPS 官网的映射")
    for domain, url in urls.items():
        if not isinstance(domain, str) or domain != domain.lower() or not re.fullmatch(r"[a-z0-9.-]+\.[a-z]{2,}", domain):
            raise ValueError("官网映射须使用小写邮箱域名")
        if not isinstance(url, str) or re.search(r"[\s\x00-\x1f]", url):
            raise ValueError("官网地址不可含空白或控制字符")
        parsed = urlsplit(url)
        if parsed.scheme != "https" or not parsed.hostname or parsed.username is not None or parsed.password is not None:
            raise ValueError("邮箱官网只接受无账号密码的 HTTPS 地址")
    downloads=data["downloads"]
    if not isinstance(downloads,dict) or set(downloads)!={"word","excel"}:
        raise ValueError("DOWNLOADS 必须分别配置 word/excel")
    for identity, channels in downloads.items():
        if not isinstance(channels,dict) or set(channels)!={"baidu","quark"}:
            raise ValueError("下载方式必须为 baidu/quark")
        for value in channels.values():
            if not isinstance(value,str): raise ValueError("下载链接须为字符串")
            if not value: continue
            parsed=urlsplit(value)
            if re.search(r"[\s\x00-\x1f]",value) or parsed.scheme!="https" or not parsed.hostname or parsed.username is not None or parsed.password is not None:
                raise ValueError("网盘只接受无账号密码的 HTTPS 地址")
    identities = set()
    project_paths = {"excel": root.parent / "C-01-ExcelIterate", "word": root.parent / "C-02-WordUpdater"}
    for product in data["products"]:
        identity = product["id"]
        if not re.fullmatch(r"[a-z][a-z0-9_-]*", identity) or identity in identities:
            raise ValueError("项目 id 必须唯一且为小写字母、数字或下划线/连字符")
        identities.add(identity)
        program = project_paths.get(identity, root / "__absent__") / "AA-Program" / BY_PRODUCT.get(identity, "__absent__.py")
        if program.is_file():
            version = load(program).get_version()
            if product["versions"][0]["version"] == product["version"]:
                product["versions"][0]["version"] = version
            product["version"] = version
        for version in [product["version"]] + [v["version"] for v in product["versions"]]:
            if not release_version(version, legacy=True):
                raise ValueError("网站版本须为三段数字，例如 1.0.1")
        if not product["guides"] or not product["features"]:
            raise ValueError("每个项目至少需要一条功能与使用指南")
        indexes = product.get('feature_guides', [])
        if indexes and (len(indexes) != len(product['features']) or any(type(i) is not int or not 0 <= i < len(product['guides']) for i in indexes)):
            raise ValueError('feature_guides 必须逐一对应已有功能与指南')
        for guide in product["guides"]:
            for key in ("title", "summary", "note"):
                if not isinstance(guide[key], str):
                    raise ValueError("指南文案必须是字符串")
            if not guide["steps"] or any(not isinstance(s, str) for s in guide["steps"]):
                raise ValueError("指南步骤必须是非空字符串列表")
    for resource in data['products'] + data['catalog']:
        resource['version'] = display_version(resource['version'])
        for item in resource.get('versions', []):
            item['version'] = display_version(item['version'])
        identify_guides(resource)
    return data


def hero_stats(products, text):
    stats = [(item.get('download_version') or item['version'], item['name'] + text['hero_current_version'])
             for item in products]
    stats.append((str(sum(len(item['guides']) for item in products)), text['hero_guide_count']))
    return ''.join(f'<div><strong class="num">{html.escape(value)}</strong><span>{html.escape(label)}</span></div>'
                   for value, label in stats)


def render(config, root):
    data = payload(config, root)
    data['media'], _ = page_media(config, root)
    # The server publishes download entry points separately from the static guide.
    data['downloads'] = {}
    for resource in data['products'] + data['catalog']:
        resource.pop('download_url', None)
        attach_tutorials(root, resource, offline=True)
    template = (root / "AC-Original Code/src/site_template.html").read_text(encoding="utf-8")
    text_keys = set(re.findall(r'\bdata-(?:text|label-text|placeholder-text|title-text)="([^"]+)"', template))
    missing_text = sorted(key for key in text_keys if not isinstance(data['text'].get(key), str))
    if missing_text:
        raise ValueError('模板引用未配置的文案键：' + ', '.join(missing_text))
    # JSON text is never interpreted as HTML, including user-authored </script>.
    serialized = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")
    theme = config["THEME"]
    if theme["default_mode"] not in ("dark", "light"):
        raise ValueError("THEME.default_mode 须为 dark 或 light")
    colors = {
        "accent": theme["accent"], "accent-dark": theme["accent_dark"],
        "action-fill": theme.get("action_fill", "#e8a45f"),
        "copy-fill": theme.get("copy_fill", "#9cc5f4"),
        "version-fill": theme.get("version_fill", "#192e4c"),
        "version-selected-fill": theme.get("version_selected_fill", "#243e60"),
        "version-text": theme.get("version_text", "#aacdff"),
    }
    for color in colors.values():
        if not isinstance(color, str) or not re.fullmatch(r"#[a-fA-F0-9]{6}", color):
            raise ValueError("THEME 的颜色须为 #RRGGBB")
    replacements = {
        "__SITE_DATA__": serialized,
        "__SITE_FAVICON__": base64.b64encode((root / FAVICON_FILE).read_bytes()).decode("ascii"),
        "__SITE_DOWNLOADS__": (root / "AC-Original Code/src/site_downloads.js").read_text(encoding="utf-8"),
        "__SITE_AUDIO__": (root / "AC-Original Code/src/site_audio.js").read_text(encoding="utf-8"),
        "__SITE_AUTH__": (root / "AC-Original Code/src/site_auth.js").read_text(encoding="utf-8"),
        "__SITE_GUIDE_EDITOR__": (root / "AC-Original Code/src/site_guide_editor.js").read_text(encoding="utf-8"),
        "__SITE_DAILY__": (root / "AC-Original Code/src/site_fortune.js").read_text(encoding="utf-8") + '\n' + (root / "AC-Original Code/src/site_daily.js").read_text(encoding="utf-8"),
        "__SITE_VISITS__": (root / "AC-Original Code/src/site_visits.js").read_text(encoding="utf-8"),
        "__SITE_UPLOADS__": (root / "AC-Original Code/src/site_uploads.js").read_text(encoding="utf-8"),
        "__SITE_LEARNING__": (root / "AC-Original Code/src/site_learning.js").read_text(encoding="utf-8"),
        "__SITE_BATCH__": (root / "AC-Original Code/src/site_batch.js").read_text(encoding="utf-8"),
        "__SITE_API__": (root / "AC-Original Code/src/site_api.js").read_text(encoding="utf-8"),
        "__SITE_MOTION__": (root / "AC-Original Code/src/site_motion.js").read_text(encoding="utf-8"),
        "__SITE_ADMIN__": (root / "AC-Original Code/src/site_admin.js").read_text(encoding="utf-8"),
        "__SITE_APP__": (root / "AC-Original Code/src/site_app.js").read_text(encoding="utf-8"),
        "__SITE_CSS__": (root / "AC-Original Code/src/site_style.css").read_text(encoding="utf-8") + '\n' + (root / "AC-Original Code/src/site_admin.css").read_text(encoding="utf-8") + '\n' + (root / "AC-Original Code/src/site_daily.css").read_text(encoding="utf-8") + '\n' + (root / "AC-Original Code/src/site_fortune.css").read_text(encoding="utf-8"),
        "__SITE_DEFAULT_THEME__": theme["default_mode"],
        "__SITE_TITLE__": html.escape(data["site"]["title"]),
        "__SITE_HERO_STATS__": hero_stats(data['products'], data['text']),
        "__SITE_HEADLINE__": ''.join(
            '<span{}>{}</span>'.format(' class="accent"' if index else '', html.escape(line))
            for index, line in enumerate(data['site']['headline'])
        ),
        "__SITE_DESCRIPTION__": html.escape(data["site"]["intro"], quote=True),
        "__SITE_THEME__": ";".join("--" + name + ":" + color for name, color in colors.items()),
    }
    # Render empty labels and tokens in one pass to keep configurable text literal.
    empty_label = (r'(?P<element><(?P<tag>[a-z][a-z0-9]*)\b[^>]*\bdata-(?P<section>text|site|feedback)'
                   r'="(?P<key>[^"]+)"[^>]*>)(?=</(?P=tag)>)')
    nav_icon = (r'(?P<nav_icon><span class="nav-icon" data-site-icon="(?P<icon_id>[a-z]+)"[^>]*>)'
                r'(?P<icon_fallback>[^<]*)(?=</span>)')

    def render_field(match):
        if match['element'] is not None:
            return match['element'] + html.escape(data[match['section']].get(match['key'], ''))
        if match['nav_icon'] is not None:
            icon = data['icons'].get(match['icon_id'])
            glyph = (f'<span class="sidebar-icon-mask" style="mask-image:url({icon})"></span>'
                     if icon else match['icon_fallback'])
            return match['nav_icon'] + glyph
        return replacements[match.group()]

    return re.sub('|'.join((*map(re.escape, replacements), empty_label, nav_icon)), render_field, template)


ASSET_PATTERN = r'(<script id="installer-assets" type="application/json">)(.*?)(</script>)'
INSTALLER_FILENAMES = {"word": "WordUpdater_Setup.exe", "excel": "Excel_Iterate_Setup.exe"}

def installer_assets(text):
    matches=list(re.finditer(ASSET_PATTERN,text,re.S))
    if len(matches)!=1: raise ValueError("网页须有唯一安装包数据区")
    data=json.loads(matches[0].group(2))
    if not isinstance(data,dict) or set(data)!={"packages"} or not isinstance(data["packages"],dict): raise ValueError("安装包数据格式不正确")
    return data

def addin_update_manifest(text, identity, packages=None):
    """Public version metadata for the installer contained in the deployed page."""
    filename = INSTALLER_FILENAMES.get(identity)
    if filename is None:
        return None
    if packages is None:
        packages = installer_assets(text)["packages"]
    asset = packages.get(identity)
    if not isinstance(asset, dict) or asset.get("filename") != filename or not asset.get("base64"):
        return None
    version = asset.get("version")
    if not release_version(version, legacy=True) or version.startswith("v"):
        return None
    if any(int(part) > 65534 for part in version.split(".")):
        return None
    data = re.search(r'<script id="site-data" type="application/json">(.*?)</script>', text, re.S)
    if data is None:
        return None
    product = next((p for p in json.loads(data.group(1))["products"] if p["id"] == identity), None)
    if product is None or display_version(product["version"]) != display_version(version):
        return None
    version = display_version(version)
    notes = next((v["summary"] for v in product["versions"] if display_version(v["version"]) == version), "")
    return {"product": identity, "version": version, "downloadPage": f"/#guide/{identity}/downloads", "notes": notes}

def embedded_snapshot(text):
    installer_assets(text)
    return re.sub(ASSET_PATTERN,lambda m:m.group(1)+'{"packages":{}}'+m.group(3),text,flags=re.S)

def attach_installers(text, packages):
    if installer_assets(text)["packages"]: raise ValueError("不能将带安装包的网页重新用作内嵌快照")
    data=json.loads(re.search(r'<script id="site-data" type="application/json">(.*?)</script>',text,re.S).group(1))
    products={p["id"]:p for p in data["products"]}
    assets={}
    for identity,path in packages.items():
        filename=INSTALLER_FILENAMES.get(identity)
        if filename is None: raise ValueError("未知安装包项目")
        content=Path(path).read_bytes()
        if not content.startswith(b'MZ'): raise ValueError("安装包不是 Windows EXE")
        assets[identity]={"filename":filename,"version":products[identity]["version"],"bytes":len(content),"sha256":hashlib.sha256(content).hexdigest(),"base64":base64.b64encode(content).decode('ascii')}
    serialized=json.dumps({"packages":assets},ensure_ascii=False,separators=(',',':')).replace('<','\\u003c')
    return re.sub(ASSET_PATTERN,lambda m:m.group(1)+serialized+m.group(3),text,flags=re.S)

def verify_installers(text, packages):
    """Compare the final page to this delivery's verified installer files."""
    assets=installer_assets(text)['packages']
    if set(assets)!=set(packages): raise ValueError('网页安装包项目与本轮交付不一致')
    for identity,(path,expected_version) in packages.items():
        asset=assets[identity];content=Path(path).read_bytes()
        expected_name=INSTALLER_FILENAMES[identity]
        if (asset.get('filename')!=expected_name or asset.get('version')!=display_version(expected_version)
                or asset.get('bytes')!=len(content) or asset.get('sha256')!=hashlib.sha256(content).hexdigest()
                or base64.b64decode(asset.get('base64',''),validate=True)!=content):
            raise ValueError('网页安装包与正式交付不一致：'+identity)

def preview_installers(root, text):
    # Only packages fingerprinted by a successful central delivery qualify.
    record=root/'AD-Temporary Space/build/current-delivery.json'
    try: evidence=json.loads(record.read_text(encoding='utf-8'))
    except (OSError,ValueError): return {}
    data=json.loads(re.search(r'<script id="site-data" type="application/json">(.*?)</script>',text,re.S).group(1))
    versions={p['id']:p['version'] for p in data['products']};result={}
    for identity,folder,name in [('word','C-02-WordUpdater','WordUpdater'),('excel','C-01-ExcelIterate','Excel_Iterate')]:
        path=root.parent/folder/'AA-Program'/(name+'_Setup.exe');item=evidence.get(str(path.resolve()),{})
        try:
            content=path.read_bytes()
            if display_version(item.get('version'))==versions[identity] and item.get('bytes')==len(content) and item.get('sha256')==hashlib.sha256(content).hexdigest(): result[identity]=path
        except OSError: pass
    return result

def generate(config, root, target=None, standalone=True):
    root = Path(root).resolve()
    text=render(config,root)
    if standalone: text=attach_installers(text,preview_installers(root,text))
    content=text.encode("utf-8")
    target = Path(target).resolve() if target is not None else root / "AA-Program/XyCabin.html"
    target.parent.mkdir(parents=True, exist_ok=True)
    if not target.is_file() or target.read_bytes() != content:
        with NamedTemporaryFile(dir=target.parent, prefix='.site-', delete=False) as temporary:
            temporary.write(content)
        staged = Path(temporary.name)
        try:
            staged.replace(target)
        finally:
            staged.unlink(missing_ok=True)
    print("网站预览：" + str(target))
    return target


def build(root, target=None):
    root = Path(root).resolve()
    config = vars(load(root / "AA-Program/C3-XycabinSite_Configure.py"))
    return generate(config, root, target or root / "AD-Temporary Space/build/site-embedded.snapshot.html", standalone=False)


def validate_snapshot(path, project=None, require_embedded=False):
    """Read-only validation of the immutable HTML supplied to an add-in build."""
    path = Path(path).resolve()
    text = path.read_text(encoding="utf-8")
    if require_embedded and installer_assets(text)["packages"]:
        raise ValueError("加载项只能编译不含安装包数据的内嵌快照，请使用统一重建入口")
    match = re.search(r'<script id="site-data" type="application/json">(.*?)</script>', text, re.S)
    if not match:
        raise ValueError("网站快照缺少数据区：" + str(path))
    data = json.loads(match.group(1))
    ids = {p["id"]: p for p in data["products"]}
    if not {"word", "excel"}.issubset(ids):
        raise ValueError("网站快照必须包含两个加载项")
    if project is not None:
        project = Path(project).resolve()
        host = json.loads((project / "AC-Original Code/project.json").read_text(encoding="utf-8-sig"))["host"]
        expected = load(project / "AA-Program" / CONFIGURE[project.name]).get_version()
        if ids["word" if host == "Word" else "excel"]["version"] != display_version(expected):
            raise ValueError("网站快照与程序版本不一致：" + str(project))
    return path


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--update-manifest", type=Path, metavar="PUBLISHED_HTML",
                        help="read the published webpage and write an add-in update manifest to stdout")
    parser.add_argument("--product", choices=tuple(INSTALLER_FILENAMES), default="excel",
                        help="add-in to export with --update-manifest")
    args = parser.parse_args()
    if args.update_manifest:
        manifest = addin_update_manifest(args.update_manifest.read_text(encoding="utf-8"), args.product)
        if manifest is None:
            parser.error("网页尚未包含版本一致的安装包：" + args.product)
        print(json.dumps(manifest))
    else:
        site_root = Path(__file__).resolve().parents[2]
        generate(vars(load(site_root / "AA-Program/C3-XycabinSite_Configure.py")), site_root)
