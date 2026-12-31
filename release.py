"""Windows release tool for Word 审阅. Only 'publish' contacts GitHub."""
import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
import privacy_check

ROOT = Path(__file__).resolve().parent
TEMP = Path(os.environ.get('WORD_REVIEW_BUILD_TEMP') or tempfile.gettempdir())
FILES = {
    '.gitignore', '.gitattributes', 'README.md', 'CHANGELOG.md', '使用说明.md',
    'Word 审阅.ico', 'requirements-build.txt', 'release.py', '发布到GitHub.cmd',
    'runtime_config.py', 'test_runtime_config.py', 'review.py', 'automatic.py', 'bridge.py', 'citation_audit.py',
    'citation_fields.py', 'desktop_queue.py', 'test_citation_policy.py',
    'test_changes.py', 'test_queue.py', 'test_session_paths.py', 'test_visible_span.py',
    'privacy_check.py', 'test_privacy.py'
}


def require(ok, why):
    if not ok:
        raise ValueError(why)


def cmd(*args, capture=True, cwd=ROOT):
    p = subprocess.run(args, cwd=cwd, check=True, text=True, encoding='utf-8',
                       errors='replace', stdout=subprocess.PIPE if capture else None)
    return (p.stdout or '').strip()


def git(*args):
    return cmd('git', '--no-replace-objects', *args)


def local(key):
    return subprocess.run(['git','config','--local','--get','wordreview.' + key],
                          cwd=ROOT, capture_output=True, text=True, encoding='utf-8').stdout.strip()


def private_terms():
    terms = [local('repo').partition('/')[0], local('deny').replace('|', '\n')]
    os.environ['WORD_REVIEW_PRIVATE_TERMS'] = '\n'.join(terms)


def gh(*args):
    return cmd('gh', *args)


def sha(data):
    return hashlib.sha256(data).hexdigest()


def version():
    notes = (ROOT / 'CHANGELOG.md').read_text(encoding='utf-8-sig')
    sections = re.split(r'^## +', notes, flags=re.M)
    require(len(sections) > 1, '请添加版本标题。')
    tag, _, body = sections[1].partition('\n')
    require(re.fullmatch(r'v(?:0|[1-9]\d*)(?:\.(?:0|[1-9]\d*)){2}', tag) and body.strip(),
            '请在更新记录顶部填写版本和说明，例如 ## v1.5.1')
    return tag, body.strip()


def audit_tree():
    require((ROOT / '.git').is_dir() and git('branch', '--show-current') == 'main',
            '请在原项目的 main 分支发布。')
    require(set(git('ls-files', '-z').strip('\0').split('\0')) - {''} <= FILES,
            '存在清单外的跟踪文件，已停止。')
    require(not git('ls-files', '--others', '--exclude-standard'), '有未纳入清单的文件。')
    require(git('rev-parse','--is-shallow-repository') == 'false', '发布需要完整历史。')
    root = local('cleanroot')
    if root:
        require(git('rev-list','--max-parents=0','HEAD') == root, '检测到其他历史来源。')
    expected = 'Word Review <word-review' + chr(64) + 'localhost.invalid>'
    seen = set()
    keys = privacy_check.markers()
    for commit in git('rev-list','HEAD').splitlines():
        raw = git('cat-file','commit',commit)
        header, message = raw.split('\n\n',1)
        for line in header.splitlines():
            if line.startswith(('author ', 'committer ')):
                require(line.split(' ',1)[1].rsplit(' ',2)[0] == expected and line.endswith(' +0000'),
                        '历史提交含个人身份或时区信息。')
            else:
                require(re.fullmatch(r'(?:tree|parent) [0-9a-f]{40}',line), '未知提交元数据。')
        privacy_check.require_clean(message.encode(), '提交说明', keys)
        for row in git('ls-tree','-rz',commit).rstrip('\0').split('\0'):
            meta, name = row.split('\t',1)
            mode, kind, blob = meta.split()
            require(name in FILES and mode in ('100644','100755') and kind=='blob', '历史文件不在清单内。')
            if blob not in seen:
                data = subprocess.check_output(['git','--no-replace-objects','cat-file','blob',blob],cwd=ROOT)
                privacy_check.require_clean(data, name, keys)
                seen.add(blob)


def checked_files():
    content = {}
    for name in sorted(FILES):
        f = ROOT / name
        require(f.is_file() and not f.is_symlink(), '无效的发布文件 ' + name)
        data = f.read_bytes()
        if name.endswith('.py'):
            compile(data, name, 'exec')
        privacy_check.require_clean(data, name)
        content[name] = data
    return content


def package(tag, notes, content, dest):
    TEMP.mkdir(parents=True, exist_ok=True)
    # A Windows scanner may briefly hold the EXE after the ZIP was verified.
    with tempfile.TemporaryDirectory(dir=TEMP, prefix='word-review-', ignore_cleanup_errors=True) as tmp:
        work = Path(tmp)
        for name, data in content.items():
            (work / name).write_bytes(data)
        for test in sorted(n for n in FILES if n.startswith('test_')):
            cmd(sys.executable, '-X', 'utf8', test, capture=False, cwd=work)
        cmd(sys.executable, '-m', 'PyInstaller', '--log-level', 'WARN', '--onefile',
            '--windowed', '--add-data', 'Word 审阅.ico;.', '--icon', 'Word 审阅.ico', '--name', 'Word 审阅',
            'review.py', cwd=work, capture=False)
        exe_path = work / 'dist' / 'Word 审阅.exe'
        exe = exe_path.read_bytes()
        require(exe[:2] == b'MZ', '无效程序。')
        dest.parent.mkdir(parents=True, exist_ok=True)
        tmpzip = dest.with_suffix('.part')
        with zipfile.ZipFile(tmpzip, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('Word 审阅.exe', exe)
            z.writestr('使用说明.md', content['使用说明.md'])
            z.writestr('更新说明.txt', tag + '\n\n' + notes + '\n')
            z.writestr('SHA256.txt', sha(exe) + '  Word 审阅.exe\n')
        verify_zip(tmpzip, tag, notes, content, exe)
        tmpzip.replace(dest)


def verify_zip(path, tag, notes, content, expected=None):
    with zipfile.ZipFile(path) as z:
        names = ['Word 审阅.exe','使用说明.md','更新说明.txt','SHA256.txt']
        require(z.namelist()==names and not z.comment and z.testzip() is None and
                all(not f.extra and not f.comment for f in z.infolist()), '压缩包结构异常。')
        exe = z.read(names[0])
        require(expected is None or expected==exe, '程序不一致。')
        require(z.read(names[1])==content[names[1]] and
                z.read(names[2])==(tag+'\n\n'+notes+'\n').encode() and
                z.read(names[3])==(sha(exe)+'  Word 审阅.exe\n').encode(), '附件说明或校验值不符。')
        for name in names[1:]:
            privacy_check.require_clean(z.read(name), name)
        with tempfile.TemporaryDirectory(dir=TEMP, ignore_cleanup_errors=True) as folder:
            program = Path(folder)/names[0]
            program.write_bytes(exe)
            privacy_check.check_program(program)


def prepare():
    private_terms()
    tag, notes = version()
    content = checked_files()
    git('add', '--', *sorted(FILES))
    audit_tree()
    require(len(git('ls-files', '-z').rstrip('\0').split('\0')) == len(FILES), '收录文件数量不符。')
    dest = ROOT / 'releases' / tag / ('Word-Review-' + tag + '-Windows.zip')
    receipt = dest.with_suffix('.json')
    tags = git('tag', '--list').splitlines()
    if tag in tags:
        require(not git('status', '--porcelain') and git('rev-parse', tag) == git('rev-parse', 'HEAD'),
                '此版本已存在。请先在 CHANGELOG.md 顶部添加新版本及说明。')
        verify_zip(dest, tag, notes, content)
        record = json.loads(receipt.read_text(encoding='utf-8'))
        require(record == dict(commit=git('rev-parse', 'HEAD'), sha256=sha(dest.read_bytes())),
                '发布包或提交与原记录不符。')
    else:
        def number(v):
            return tuple(map(int, v[1:].split('.')))
        require(all(number(tag) > number(t) for t in tags if re.fullmatch(r'v\d+\.\d+\.\d+', t)),
                '请使用比上一版更高的版本号。')
        package(tag, notes, content, dest)
        require(content == checked_files() and not git('diff', '--name-only'), '构建中源码发生变化。')
        if git('diff', '--cached', '--name-only'):
            import time
            for who in ('AUTHOR','COMMITTER'):
                os.environ['GIT_'+who+'_NAME'] = 'Word Review'
                os.environ['GIT_'+who+'_EMAIL'] = 'word-review' + chr(64) + 'localhost.invalid'
                os.environ['GIT_'+who+'_DATE'] = str(int(time.time()))+' +0000'
            git('-c','commit.gpgSign=false','commit','-m','Word 审阅 '+tag)
        audit_tree()
        record = dict(commit=git('rev-parse', 'HEAD'), sha256=sha(dest.read_bytes()))
        receipt.write_text(json.dumps(record), encoding='utf-8')
        git('-c','tag.gpgSign=false','tag', tag, record['commit'])
    print(tag, record['commit'][:12], '已准备', flush=True)
    return tag, notes, dest, record


def publish(tag, notes, dest, record):
    os.environ.update(GH_HOST='github.com', GIT_TERMINAL_PROMPT='0', GH_NO_UPDATE_NOTIFIER='1')
    require(local('deny'), '本机隐私屏蔽词未配置。')
    require(local('cleanroot'), '未固定已核验的历史起点。')
    local_gh = local('ghpath')
    gh_path = shutil.which('gh') or (local_gh if Path(local_gh).is_file() else '')
    require(bool(gh_path), '请安装 GitHub CLI 并登录。')
    os.environ['PATH'] = str(Path(gh_path).parent) + os.pathsep + os.environ['PATH']
    if subprocess.run(['gh','auth','status','--hostname','github.com'],
                      stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL).returncode:
        cmd('gh','auth','login','--hostname','github.com','--git-protocol','https','--web',capture=False)
    login = gh('api','user','--jq','.login')
    require(re.fullmatch(r'[A-Za-z0-9-]+',login), '无法核对登录账号。')
    repo = local('repo')
    require(repo==login+'/word-review', '未绑定当前账号和仓库。')
    url = 'https://github.com/' + repo + '.git'
    require('origin' in git('remote').splitlines(), '未配置已核验的 origin，停止发布。')
    require(git('remote','get-url','--push','--all','origin') == url, '账号或远程地址不匹配。')
    info = json.loads(gh('api','repos/'+repo))
    require(info['full_name'].casefold()==repo.casefold() and info['owner']['login'].casefold()==login.casefold()
            and info['owner']['type']=='User' and info['permissions']['admin'] and not info['archived'],
            '账号、仓库或管理权限校验失败。')
    require(local('repoid')==str(info['id']), '仓库标识不符。')
    require(info['private'] or local('publicrepoid')==str(info['id']), '未授权公开发布。')
    require(sha(dest.read_bytes())==record['sha256'], '发布包被修改。')
    audit_tree()
    ref = 'refs/tags/'+tag
    branch = 'refs/heads/main'
    require(git('rev-parse', ref) == git('rev-parse','HEAD') == record['commit'], '版本不符。')
    args = ['-c','http.version=HTTP/1.1','-c','credential.helper=', '-c','credential.helper=!gh auth git-credential',
            '-c','push.followTags=false']
    git(*args,'push','--atomic','origin',record['commit']+':'+branch,record['commit']+':'+ref)
    remote = git(*args,'ls-remote','origin',branch,ref).splitlines()
    require(set(remote)=={record['commit']+'\t'+r for r in (branch,ref)}, '远程版本校验失败。')
    releases = gh('release','list','--repo',repo,'--limit','100','--json','tagName',
                  '--jq','.[].tagName').splitlines()
    if tag not in releases:
        require(sha(dest.read_bytes()) == record['sha256'], '压缩包发生变化。')
        cmd('gh','release','create',tag,str(dest),'--repo',repo,'--verify-tag',
            '--title','Word 审阅 '+tag,'--notes',notes+'\n\nZIP SHA256: '+record['sha256'],capture=False)
    release = json.loads(gh('api','repos/'+repo+'/releases/tags/'+tag))
    require(not release['draft'] and release['tag_name']==tag and
            len(release['assets'])==1 and any(x['name']==dest.name and x.get('digest')=='sha256:'+record['sha256']
                for x in release['assets']), '请检查远程发布状态和附件，未覆盖已有文件。')
    print('远程提交、标签及附件校验通过', release['html_url'])


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('action',choices=['prepare','publish'])
    args = parser.parse_args()
    if not shutil.which('git'):
        base = cmd('powershell.exe','-NoProfile','-Command',
                   '(Get-AppxPackage OpenAI.CodexPrimaryRuntime* | Sort-Object Version -Descending | Select-Object -First 1).InstallLocation')
        require(base,'请安装 Git for Windows。')
        os.environ['PATH'] = str(Path(base)/'dependencies/native/git/cmd') + os.pathsep + os.environ['PATH']
    version_info = prepare()
    if args.action == 'publish':
        publish(*version_info)


if __name__ == '__main__':
    try:
        main()
    except (ValueError, OSError, subprocess.CalledProcessError) as error:
        sys.exit('发布停止。'+str(error))
