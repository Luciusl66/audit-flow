"""Admission checks run before resolving any operator-supplied file."""
import errno
import hashlib
import json
import os
from pathlib import Path, PureWindowsPath
import socket
import stat
import sys
import tempfile
from zipfile import ZipFile

from defusedxml.ElementTree import fromstring

from core.schema import AuditError

ROOT = Path(__file__).resolve().parents[2]
VAULT = Path("/var/lib/audit-flow")
BLOCKED = "未验证专用账户、文件权限及网络隔离，拒绝启动真实数据模式。请联系管理员。"


def require(condition, message="结构或口径不明确，请在本地复核。"):
    if not condition:
        raise AuditError(message)


def local(root, name):
    """Only existing regular files/directories under one trusted local root."""
    name = str(name)
    win = PureWindowsPath(name)
    require(name and not win.drive and not win.root and ":" not in name and "\\" not in name
            and not any(p in {"", ".", ".."} or p.endswith((" ", ".")) or PureWindowsPath(p).is_reserved()
                        for p in name.split("/")), "拒绝不安全路径。")
    require(root.absolute() == root.resolve() and root.is_dir(), "工作区不可用。")
    path = root
    for part in name.split("/"):
        path = path / part
        info = path.lstat()
        require(not stat.S_ISLNK(info.st_mode) and not getattr(info, "st_file_attributes", 0) & 1024
                and (stat.S_ISDIR(info.st_mode) or stat.S_ISREG(info.st_mode) and info.st_nlink == 1)
                and info.st_dev == root.stat().st_dev, "拒绝链接、设备或跨卷路径。")
    require(path.resolve() == path)
    return path


def no_sockets():
    for family in (socket.AF_INET, socket.AF_INET6):
        try:
            with socket.socket(family, socket.SOCK_STREAM):
                raise AuditError(BLOCKED)
        except OSError as exc:
            require(exc.errno in (errno.EPERM, errno.EACCES, errno.EAFNOSUPPORT), BLOCKED)


def protected_root():
    require(sys.platform == "linux", BLOCKED)
    import pwd
    import resource
    try:
        uid = pwd.getpwnam("auditflow").pw_uid
        require(os.getuid() == os.geteuid() == uid != 0 and sys.flags.isolated
                and ROOT == Path("/opt/audit-flow") and not os.access(ROOT, os.W_OK), BLOCKED)
        require(not any(os.getenv(k) for k in ("DISPLAY", "WAYLAND_DISPLAY", "DBUS_SESSION_BUS_ADDRESS")), BLOCKED)
        status = dict(line.split(":", 1) for line in Path("/proc/self/status").read_text().splitlines())
        require(int(status["NoNewPrivs"]) == 1 and int(status["Seccomp"]) == 2
                and not any(int(status[k], 16) for k in ("CapEff", "CapPrm", "CapBnd")), BLOCKED)
        interfaces = Path("/proc/net/dev").read_text().splitlines()[2:]
        require({line.split(":", 1)[0].strip() for line in interfaces} <= {"lo"}, BLOCKED)
        no_sockets()
        require(all(not stat.S_ISSOCK(os.fstat(i).st_mode) for i in range(3)), BLOCKED)
        require(not any(f.exists() and int(f.name) > 2 for f in Path("/proc/self/fd").iterdir()), BLOCKED)
        info = VAULT.stat()
        require(VAULT.resolve() == VAULT and info.st_uid == uid and stat.S_IMODE(info.st_mode) == 0o700, BLOCKED)
        resource.setrlimit(resource.RLIMIT_CORE, (0, 0))
        os.umask(0o077)
        scratch = VAULT / "scratch"
        scratch.mkdir(exist_ok=True, mode=0o700)
        tempfile.tempdir = str(local(VAULT, "scratch"))
        return VAULT
    except Exception:
        raise AuditError(BLOCKED) from None


def digest(data):
    return hashlib.sha256(data).hexdigest()


def read_json(path):
    def unique(pairs):
        require(len(dict(pairs)) == len(pairs), "配置含重复字段。")
        return dict(pairs)
    require(path.stat().st_size <= 2_000_000, "配置过大。")
    return json.loads(path.read_text(encoding="utf-8-sig"), object_pairs_hook=unique)


def entries(archive):
    members = archive.infolist()
    require(len(members) <= 2000 and sum(m.file_size for m in members) <= 100_000_000, "压缩包过大。")
    seen = set()
    for item in members:
        name = item.filename.rstrip("/")
        key = name.casefold()
        require(name and "\\" not in name and ":" not in name and key not in seen and not item.flag_bits & 1
                and not stat.S_ISLNK(item.external_attr >> 16)
                and all(p not in ("", ".", "..") for p in name.split("/"))
                and item.file_size <= 40_000_000 and item.file_size <= 300 * max(item.compress_size, 1),
                "压缩包存在重名、路径、加密或体积风险。")
        seen.add(key)
        if not item.is_dir():
            yield item


def inspect_xlsx(path, *, template=False):
    with ZipFile(path) as archive:
        for part in entries(archive):
            name = part.filename.lower()
            require(not any(k in name for k in ("externallinks", "connections", "querytable", "activex",
                    "embeddings", "vbaproject", "macrosheet", "customui", "webextension", ".bin")),
                    "拒绝活动内容或外部连接。")
            if name.endswith(".rels"):
                for rel in fromstring(archive.read(part)):
                    target = rel.get("Target", "")
                    require(rel.get("TargetMode", "internal").lower() == "internal" and ":" not in target
                            and "\\" not in target and not target.startswith("//"), "拒绝外部引用。")
            if name == "[content_types].xml":
                types = archive.read(part).lower()
                require(not any(k in types for k in (b"macro", b"vba", b"oleobject", b"activex")), "拒绝宏。")
            if template:
                require(name.startswith(("xl/worksheets/sheet", "xl/theme/", "docprops/")) or name in {
                    "[content_types].xml", "_rels/.rels", "xl/_rels/workbook.xml.rels", "xl/workbook.xml",
                    "xl/styles.xml", "xl/sharedstrings.xml", "xl/calcchain.xml"}, "复杂模板须人工复核。")
                if name.endswith(".xml") and not name.startswith("xl/theme/"):
                    root = fromstring(archive.read(part))
                    require(not any(e.tag.rsplit("}", 1)[-1] in {
                        "extLst", "oleObjects", "controls", "hyperlink", "legacyDrawing", "drawing",
                        "sheetProtection", "workbookProtection", "externalReferences", "tableParts"
                    } and not (e.tag.endswith("}workbookProtection") and not e.attrib) for e in root.iter()), "模板含暂不支持的保护或扩展结构。")
