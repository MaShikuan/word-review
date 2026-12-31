"""Resolve desktop dependencies per Windows user without changing global settings."""
import json
import os
from pathlib import Path
import subprocess
import threading
import uuid
import winreg

STORE_ID = '9PLM9XGG6VKS'
LOCAL = Path(os.environ.get('LOCALAPPDATA') or Path.home()/'AppData'/'Local')/'WordReview'
SETTINGS = LOCAL/'settings.json'
_lock = threading.Lock()
_cli = None


def read_settings():
    try:
        obj = json.loads(SETTINGS.read_text(encoding='utf-8-sig'))
        if not isinstance(obj, dict):
            raise ValueError()
        return obj
    except FileNotFoundError:
        return {}
    except (ValueError, OSError):
        raise ValueError(f'无法读取配置，请检查 {SETTINGS}') from None


def update_setting(key, value):
    data = read_settings()
    if value is None:
        data.pop(key, None)
    else:
        data[key] = str(value)
    SETTINGS.parent.mkdir(parents=True, exist_ok=True)
    tmp = SETTINGS.with_suffix('.'+uuid.uuid4().hex+'.tmp')
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    os.replace(tmp, SETTINGS)


def absolute(value):
    path = Path(os.path.expandvars(str(value).strip().strip('"'))).expanduser()
    if not path.is_absolute():
        raise ValueError('请使用完整的本地路径。')
    return path


def data_dir():
    custom = os.environ.get('WORD_REVIEW_DATA') or read_settings().get('data_dir')
    return absolute(custom) if custom else LOCAL/'审阅记录'


def registry_home():
    # Explorer may have been started before the user changed CODEX_HOME.
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, 'Environment') as key:
            return winreg.QueryValueEx(key, 'CODEX_HOME')[0]
    except OSError:
        return None


def codex_home(automatic=False):
    selected = None if automatic else read_settings().get('codex_home')
    value = selected or os.environ.get('CODEX_HOME') or registry_home()
    # A missing explicit directory must not silently switch to another account.
    return absolute(value) if value else Path.home()/'.codex'


def selected_home(path):
    root = absolute(path)
    if root.name.casefold() == 'sessions':
        root = root.parent
    if not (root/'sessions').is_dir():
        raise ValueError('请选择含 sessions 的 Codex 主目录，或直接选择 sessions。')
    return root


def child_env(home):
    env = dict(os.environ, CODEX_HOME=str(home))
    for name in ('CODEX_THREAD_ID', 'CODEX_TURN_ID'):
        env.pop(name, None)
    return env


def system_exe(name):
    return str(Path(os.environ['SystemRoot'])/'System32'/name)


def store_cli():
    ps = system_exe('WindowsPowerShell/v1.0/powershell.exe')
    script = ('[Console]::OutputEncoding=[System.Text.Encoding]::UTF8;'
              'Get-AppxPackage -Name OpenAI.Codex | Sort-Object Version -Descending | '
              'Select-Object -First 1 -ExpandProperty InstallLocation')
    try:
        root = subprocess.check_output([ps,'-NoProfile','-NonInteractive','-Command',script],
            stderr=subprocess.DEVNULL, timeout=10, creationflags=subprocess.CREATE_NO_WINDOW
        ).decode('utf-8-sig').strip()
        if root and Path(root).is_absolute():
            return Path(root)/'app'/'resources'/'codex.exe'
    except (OSError, UnicodeError, subprocess.SubprocessError):
        pass
    return None


def cli_candidates():
    # Never execute a program from a document folder or a relative PATH entry.
    explicit = os.environ.get('WORD_REVIEW_CODEX_EXE')
    if explicit:
        target = absolute(explicit)
        if target.name.casefold() != 'codex.exe':
            raise ValueError('WORD_REVIEW_CODEX_EXE 需要指向 codex.exe。')
        yield target
        return
    store = store_cli()
    if store:
        yield store
    for directory in os.environ.get('PATH', '').split(os.pathsep):
        base = Path(directory.strip('" '))
        if base.is_absolute() and base != Path.cwd():
            yield base/'codex.exe'
    yield Path.home()/'.local'/'bin'/'codex.exe'
    yield LOCAL.parent/'Microsoft'/'WinGet'/'Links'/'codex.exe'
    npm = Path(os.environ.get('APPDATA') or Path.home()/'AppData'/'Roaming')/'npm'/'node_modules'/'@openai'
    for base in (npm/'codex'/'node_modules'/'@openai', npm):
        for arch, triple in (('x64','x86_64'),('arm64','aarch64')):
            tail = Path(triple+'-pc-windows-msvc')/'codex'/'codex.exe'
            yield base/('codex-win32-'+arch)/'vendor'/tail
            yield base/'codex'/'vendor'/tail


def codex_cli(refresh=False):
    global _cli
    with _lock:
        if refresh or not _cli or not Path(_cli).is_file():
            _cli = next((str(p) for p in cli_candidates() if p.is_file()), None)
        if not _cli:
            raise ValueError('未检测到 Codex，请打开「环境设置」安装或重新检测。')
        return _cli


def login_state(home):
    if not (home/'sessions').is_dir():
        return '没有找到本地会话，请先打开原对话或选择已有目录。'
    try:
        p = subprocess.run([codex_cli(),'login','status'],env=child_env(home),
            stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,stdin=subprocess.DEVNULL,
            creationflags=subprocess.CREATE_NO_WINDOW,timeout=10)
        return '已检测到登录' if p.returncode == 0 else '未确认登录，请打开 Codex 检查账号。'
    except (OSError, ValueError, subprocess.SubprocessError):
        return '暂时无法确认登录状态。'


def install():
    winget = LOCAL.parent/'Microsoft'/'WindowsApps'/'winget.exe'
    if winget.is_file():
        try:
            p = subprocess.run([str(winget),'install','--id',STORE_ID,'--exact',
                '--source','msstore','--disable-interactivity'],stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                creationflags=subprocess.CREATE_NO_WINDOW, timeout=300)
            if p.returncode == 0:
                return '安装完成，请打开桌面端登录，再点重新检测。'
        except (OSError, subprocess.SubprocessError):
            pass
    try:
        os.startfile('ms-windows-store://pdp/?ProductId='+STORE_ID)
    except OSError:
        os.startfile('https://apps.microsoft.com/detail/'+STORE_ID)
    return '请在 Microsoft Store 完成安装，再点重新检测。'


def open_codex(home):
    exe = codex_cli()
    if 'openai.codex_' in exe.lower():
        subprocess.Popen([str(Path(os.environ['SystemRoot'])/'explorer.exe'),
                          r'shell:AppsFolder\OpenAI.Codex_2p2nqsd0c76g0!App'])
    else:
        subprocess.Popen([exe,'login'],creationflags=subprocess.CREATE_NEW_CONSOLE,
                         env=child_env(home))
