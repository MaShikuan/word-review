"""Privacy checks used before source, executable, and release upload."""
import getpass
import os
from pathlib import Path
import re


def markers():
    values = set()
    for name in ('USERPROFILE','LOCALAPPDATA','APPDATA','CODEX_HOME','TEMP','TMP',
                 'WORD_REVIEW_DATA','WORD_REVIEW_BUILD_TEMP','WORD_REVIEW_CODEX_EXE'):
        value = os.getenv(name)
        if value:
            values.add(value)
    values.update((str(Path.home()), str(Path(__file__).resolve().parent)))
    for name in (getpass.getuser(), os.getenv('COMPUTERNAME', '')):
        if len(name) >= 5 and name.lower() not in ('admin','administrator','public','guest'):
            values.add(name)
    values.update(os.getenv('WORD_REVIEW_PRIVATE_TERMS','').splitlines())
    result = set()
    for v in values:
        v = v.strip().rstrip('\\/').lower()
        if len(v) < 3:
            continue
        for txt in (v, v.replace('\\','/'), v.replace('\\','\\\\')):
            for enc in ('utf8','utf-16le','gb18030'):
                result.add(txt.encode(enc))
    return tuple(result)


RULES = (
    (rb'-----begin [a-z ]*private key-----', '私钥'),
    (rb'(?:gh[pousr]_|github_pat_|sk-(?:proj-)?|akia)[a-z0-9_-]{16,}', '访问令牌'),
    (rb'(?:password|api[_-]?key|access[_-]?token)\s*[:=]\s*[\x22\x27][^ \r\n\x22\x27]{6,}', '凭据'),
    (rb'[\w.+-]{1,64}@[a-z0-9.-]+\.[a-z]{2,}', '邮箱地址'),
    (rb'(?<![a-z0-9])[a-z]:[\\/](?!:)|\\\\[a-z0-9_.-]{2,}\\[^\\/\s]+|/(?:home|users)/[^/\s]+/', '绝对本机路径'),
    (rb'[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}', '疑似会话标识'),
    (rb'(?<!\d)1[3-9]\d{9}(?!\d)|(?<!\d)\d{17}[\dx](?!\d)', '个人号码'),
)


def scan_bytes(data, markers=None, binary=False):
    hay = data.lower()
    if markers is None:
        markers = globals()['markers']()
    if any(key in hay for key in markers):
        return '本机用户目录或个人标识'
    if binary:
        return None
    for pattern, label in RULES:
        if re.search(pattern, hay):
            return label
    return None


def require_clean(data, label, keys=None, binary=False):
    issue = scan_bytes(data, keys, binary)
    if issue:
        raise ValueError(f'隐私检查发现{issue}，位置为 {label}')


def check_program(path):
    from PyInstaller.archive.readers import CArchiveReader
    import io
    import zipfile
    keys = markers()
    require_clean(path.read_bytes(), 'Windows 程序', keys, True)
    arc = CArchiveReader(str(path))
    modules = {'review','bridge','automatic','runtime_config','citation_fields',
               'citation_audit','desktop_queue'}
    seen = set()

    def inspect(name, data):
        require_clean(name.encode(), '内嵌文件名', keys)
        owned = name in modules
        require_clean(data, '程序模块' if owned else '程序依赖', keys, not owned)
        if owned:
            seen.add(name)

    for name, entry in arc.toc.items():
        if entry[-1] == 'z':
            archive = arc.open_embedded_archive(name)
            for item in archive.toc:
                inspect(item, archive.extract(item, raw=True) or b'')
        else:
            data = arc.extract(name) or b''
            inspect(name, data)
            if name.endswith('.zip'):
                with zipfile.ZipFile(io.BytesIO(data)) as archive:
                    for item in archive.infolist():
                        inspect(item.filename, archive.read(item))
    if modules - seen:
        raise ValueError('未核验所有程序模块。')
