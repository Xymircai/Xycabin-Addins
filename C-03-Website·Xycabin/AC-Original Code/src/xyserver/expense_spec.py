"""JSON contract shared by the graph, expense attachments and isolated workers."""

import re
import sys
import unicodedata
from pathlib import Path

EXPENSE = "expense"
WORD = "notes_word"
SPECIAL = (EXPENSE, WORD)
MAX_COMPANIES = 32
MAX_TOTAL = 64 * 1024**2
MAX_FILES = MAX_COMPANIES * 2 + 2
AUTO_ROLES = ("ledger", "paper", "process", "workbook", "rules")
ROLES = {
    "ledger": ("序时账", 32),
    "paper": ("管理费用底稿模板", 1),
    "process": ("公司过程表", 32),
    "rules": ("主体对应与分类规则", 1),
}
MAX_OUTPUT = 96 * 1024**2
FLASH = "deepseek-flash"
BLOCKED = re.compile(r'[\x00-\x1f\x7f-\x9f<>:"/\\|?*\u202a-\u202e\u2066-\u2069]')
DEVICE = re.compile(r"(?:con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)", re.I)
AREA = re.compile(r"([A-Z]{1,3})([1-9]\d{0,6}):([A-Z]{1,3})([1-9]\d{0,6})")


def office_runtime():
    """Load the same pinned pure-Python wheels as account_excel on offline installations."""
    for name in (
        "openpyxl-3.1.5-py2.py3-none-any.whl",
        "et_xmlfile-2.0.0-py3-none-any.whl",
        "defusedxml-0.7.1-py2.py3-none-any.whl",
    ):
        path = Path(__file__).resolve().with_name(name)
        if path.is_file() and str(path) not in sys.path:
            sys.path.insert(0, str(path))


def canonical(name):
    return unicodedata.normalize("NFKC", name).casefold()


def safe_leaf(name):
    return bool(
        isinstance(name, str)
        and 0 < len(name) <= 160
        and name.isprintable()
        and name == name.strip(" .")
        and not BLOCKED.search(name)
        and not DEVICE.match(name)
        and not name.startswith("~$")
        and len(name.encode("utf8")) <= 225
    )


def safe_xlsx(name):
    return safe_leaf(name) and name.lower().endswith(".xlsx")


def directory(path):
    """This is text for the LINK field, never a server-side filesystem path."""
    if not isinstance(path, str) or len(path) > 180:
        raise ValueError("请输入不超过 180 字符的本机目录。")
    path = path.strip().replace("/", "\\")
    if not path:
        return ".\\"
    if not re.fullmatch(r"[A-Za-z]:\\[^:]*", path):
        raise ValueError("请输入盘符开头的本机目录，例如 D:\\审计资料。留空使用同目录链接。")
    fields = path[3:].rstrip("\\")
    if fields and not all(safe_leaf(t) for t in fields.split("\\")):
        raise ValueError("目录名不能含特殊字符、网络地址或相对路径。")
    return path[0].upper() + ":\\" + (fields + "\\" if fields else "")


def special(node):
    return node.get("provider") in SPECIAL


def vendor(node):
    if special(node):
        return "deepseek" if node["options"]["ai"] else ""
    return "" if node["provider"] == "manual" else node["provider"]


def validate(node, require, ceiling):
    word = node["provider"] == WORD
    required = {"year", "ai"} | ({"area", "subject", "folder"} if word else {"month"})
    cfg = node.get("options")
    require(
        isinstance(cfg, dict) and cfg.keys() == required and node.get("prompt") == node.get("model") == "",
        "请检查专项任务参数。",
    )
    require(
        type(cfg["year"]) is int and 2000 <= cfg["year"] <= 2099 and type(cfg["ai"]) is bool,
        "请填写 2000 至 2099 年之间的本期年度。",
    )
    if word:
        title = cfg["subject"]
        require(
            isinstance(title, str)
            and title.strip()
            and len(title) <= 50
            and title.isprintable()
            and not title.lower().startswith("sk-"),
            "请填写有效的 Notes 科目名称。",
        )
        require(
            isinstance(cfg["area"], str) and (not cfg["area"] or AREA.fullmatch(cfg["area"])),
            "范围请填写从表头到合计的矩形，例如 B1010:G1035。",
        )
        try:
            directory(cfg["folder"])
        except ValueError as e:
            require(False, str(e))
    else:
        require(type(cfg["month"]) is int and 1 <= cfg["month"] <= 12, "请选择 1 至 12 月的截止月。")
    require(isinstance(node["files"], list) and len(node["files"]) <= sum(v[1] for v in ROLES.values()))
    seen = set()
    totals = {r: 0 for r in ROLES}
    for f in node["files"]:
        require(
            isinstance(f, dict)
            and set(f) == {"id", "name", "size", "text", "role"}
            and isinstance(f["id"], str)
            and re.fullmatch("[0-9a-f]{32}", f["id"])
            and safe_xlsx(f["name"])
            and isinstance(f["text"], str)
            and 0 < len(f["text"]) <= 256
            and type(f["size"]) is int
            and 0 < f["size"] <= ceiling,
            "请重新选择已上传的 .xlsx 文件。",
        )
        role = f["role"]
        require(
            isinstance(role, str) and role in ROLES and (not word or role == "process"), "附件用途不正确。"
        )
        ident = canonical(f["name"])
        require(ident not in seen and f["id"] not in seen, "节点内文件名或原件重复，请先移除旧文件。")
        seen.update((ident, f["id"]))
        totals[role] += 1
        require(totals[role] <= ROLES[role][1], f"{ROLES[role][0]}最多添加 {ROLES[role][1]} 份。")
    require(sum(f["size"] for f in node["files"]) <= MAX_TOTAL, "专项节点的原始文件合计不能超过 64 MiB。")


def source_for(node, nodes):
    return [nodes[k] for k in node["after"] if nodes[k].get("provider") == EXPENSE]


def validate_start(node, nodes, require):
    roles = {f["role"] for f in node["files"]}
    if node["provider"] == EXPENSE:
        for role in ("ledger", "paper", "process"):
            require(role in roles, "「" + node["name"] + "」请先添加" + ROLES[role][0] + "。")
    elif node["provider"] == WORD:
        sources = source_for(node, nodes)
        require(
            len(sources) + bool(roles) == 1,
            "「" + node["name"] + "」请直连一个管理费用任务，或直接上传过程表。不能混用两个来源。",
        )
