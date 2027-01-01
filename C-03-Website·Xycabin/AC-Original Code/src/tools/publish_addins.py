"""校验本地加载项交付记录并发布到 FinAxis。默认同时处理 word 和 excel。"""
import argparse
import ast
import http.client
import json
import os
from pathlib import Path
import re
import sys

from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
from cryptography.hazmat.primitives.serialization import load_ssh_private_key, load_ssh_public_key

SRC = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SRC))
from xyserver.addin_protocol import SLUGS, digest, fingerprint, signed_request

HOST = 'www.gyrsmsj.com'
ROOT = SRC.parents[2]
PRODUCTS = {
    'word': ('C-02-WordUpdater', 'C2-Wordupdater_Configure.py', 'WordUpdater_Setup.exe', '三. WordUpdater'),
    'excel': ('C-01-ExcelIterate', 'C1-Exceliterate_Configure.py', 'Excel_Iterate_Setup.exe', '二. Excel-Iterate'),
}


def require(ok, message):
    if not ok:
        raise ValueError(message)


def literal(path, name):
    # Never run installer configuration code in the signing process.
    module = ast.parse(path.read_text('utf-8-sig'))
    values = [node.value for node in module.body if isinstance(node, ast.Assign)
              and any(isinstance(t, ast.Name) and t.id == name for t in node.targets)]
    require(len(values) == 1, f'{path.name} 中的 {name} 应唯一')
    return ast.literal_eval(values[0])


def release_notes(summary):
    notes = re.sub(r'[；。]\s*(?=\d+\.\s)', '。\n', summary.strip())
    notes = re.sub(r'(?<=\S)[ \t]+(?=\d+\.\s)', '\n', notes)
    lines = notes.splitlines()
    require(lines and len(notes) <= 4000 and all(re.fullmatch(rf'{i}\. \S.*', line)
            for i, line in enumerate(lines, 1)), '更新说明编号应从 1 开始且连续')
    return notes


def check_delivery(chapter, filename, version, summary, binary):
    table = re.findall(r'^\|\s*' + re.escape(version) + r'\s*\|([^|\n]+)\|\s*$', chapter, re.M)
    require(len(table) == 1 and table[0].strip() == summary, f'{filename} 的 B1 版本摘要与 C3 不一致')
    rounds = re.split(r'(?m)^\*\*第 \d+ 轮 · ', chapter)
    require(len(rounds) > 1, 'B1 缺少交付证据')
    latest = rounds[1]
    require(re.search(r'(?<![\d.])' + re.escape(version) + r'(?![\d.])', latest.splitlines()[0])
            and re.search(r'退出码\s*0(?!\d)', latest), f'{filename} 缺少本版本成功交付记录')
    records = re.findall(re.escape(filename) + r'[^。\n]{0,30}?([\d,]+)\s*字节[^。\n]{0,25}?'
                         r'SHA-256[^a-fA-F0-9\n]{0,12}([0-9a-fA-F]{64})(?![0-9a-fA-F])', latest)
    require(len(records) == 1 and int(records[0][0].replace(',', '')) == len(binary)
            and records[0][1].lower() == digest(binary), f'{filename} 大小或 SHA-256 与 B1 最近交付记录不符')


def local_release(slug, root=ROOT):
    folder, config, filename, title = PRODUCTS[slug]
    program = root / folder / 'AA-Program'
    version = literal(program / config, 'INSTALLER_VERSION')
    require(re.fullmatch(r'(?:0|[1-9]\d{0,4})(?:\.(?:0|[1-9]\d{0,4})){2}', version)
            and max(map(int, version.split('.'))) <= 65534, f'{slug} 版本格式无效')
    site = root / 'C-03-Website·Xycabin/AA-Program/C3-XycabinSite_Configure.py'
    products = [p for p in literal(site, 'PRODUCTS') if p['id'] == slug]
    require(len(products) == 1 and products[0]['version'] == version, f'{slug} 加载项与 C3 版本不一致')
    history = products[0]['versions']
    require(history and history[0]['version'] == version and sum(v['version'] == version for v in history) == 1,
            f'{slug} C3 最新版本摘要不唯一或不匹配')
    summary = history[0]['summary'].strip()
    notes = release_notes(summary)
    doc = (root / 'C-04-Devlog/B1-Project-Files.md').read_text('utf-8-sig')
    chapters = [c for c in doc.split('\n# ') if c.startswith(title + ' ')]
    require(len(chapters) == 1, f'请核对 B1 的 {title} 章节')
    binary = (program / filename).read_bytes()
    require(binary.startswith(b'MZ') and len(binary) <= 250 * 1024**2, f'{filename} 安装包无效')
    check_delivery(chapters[0], filename, version, summary, binary)
    return dict(slug=slug, version=version, notes=notes, binary=binary)


def signing_key():
    path = Path(os.environ['LOCALAPPDATA']) / 'AuditCabin/Publish/website_ed25519'
    key = load_ssh_private_key(path.read_bytes(), password=None)
    public = load_ssh_public_key(path.with_suffix('.pub').read_bytes())
    require(isinstance(key, Ed25519PrivateKey) and fingerprint(key.public_key()) == fingerprint(public),
            '本机网站发布密钥与已登记公钥不匹配')
    return key


def request(key, **payload):
    method, path, headers, body = signed_request(key, **payload)
    # HTTPSConnection checks the certificate and does not follow redirects or retry POST.
    connection = http.client.HTTPSConnection(HOST, timeout=240)
    try:
        connection.request(method, path, body or None, headers)
        response = connection.getresponse()
        raw = response.read(512 * 1024)
        if response.status != 200:
            detail = json.loads(raw).get('message', '') if response.getheader('Content-Type', '').startswith('application/json') else ''
            raise ValueError(f'HTTP {response.status} {detail}，请用 --dry-run 核对后再操作')
        return json.loads(raw)
    finally:
        connection.close()


def find(items, version):
    return next((v for v in items if v['version'] == version), None)


def publish(slugs, mode, dry_run):
    # Validate every requested installer and action before the first POST.
    packages = [local_release(slug) for slug in slugs]
    key = signing_key()
    online = request(key)['releases']
    pending = []
    for item in packages:
        slug, version, binary = item['slug'], item['version'], item['binary']
        rows = online[slug]
        match = find(rows, version)
        head = rows[0]['version'] if rows else '无'
        print(f"{slug} v{version} · {len(binary)} bytes · SHA-256 {digest(binary)} · 线上 {head}")
        print(item['notes'])
        if match and mode == 'create':
            same = (match['available'] and match['sha256'] == digest(binary) and match['notes'] == item['notes'])
            print('SKIP 同版本，文件摘要与说明一致' if same else 'SKIP 同版本，线上附件或说明有差异，未覆盖')
            continue
        require(mode == 'create' or match, f'{slug} 线上没有该版本，不能覆盖')
        if mode == 'create' and rows:
            require(tuple(map(int, version.split('.'))) > tuple(map(int, head.split('.'))),
                    f'{slug} 线上已有更高版本')
        if mode == 'notes-only':
            item['binary'] = b''
        pending.append((item, match))
        print('PLAN', mode, slug, version, flush=True)
    if dry_run:
        print('PASS dry-run 未提交附件或说明')
        return
    for item, prior in pending:
        slug, version = item['slug'], item['version']
        response = request(key, mode=mode, **item)
        stored = find(response['releases'][slug], version)
        expected = prior['sha256'] if mode == 'notes-only' else digest(item['binary'])
        require(stored and stored['available'] and stored['sha256'] == expected and stored['notes'] == item['notes'],
                f'{slug} 线上回执不一致，请先检查附件状态')
        print('PASS', response['result'], slug, version, stored['published_at'], expected, flush=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('product', nargs='?', choices=SLUGS, help='留空同时发布两款加载项')
    parser.add_argument('--dry-run', action='store_true', help='校验并对比线上版本，不提交附件')
    group = parser.add_mutually_exclusive_group()
    group.add_argument('--replace', action='store_true', help='替换相同版本的安装包和说明')
    group.add_argument('--notes-only', action='store_true', help='仅更新相同版本的说明')
    args = parser.parse_args()
    mode = 'replace' if args.replace else 'notes-only' if args.notes_only else 'create'
    try:
        publish([args.product] if args.product else SLUGS, mode, args.dry_run)
    except (ValueError, TypeError, KeyError, OSError, http.client.HTTPException) as exc:
        parser.exit(1, f'发布停止，{exc}\n')


if __name__ == '__main__':
    main()
