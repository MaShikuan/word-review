"""Offline environment detection. No real account, installer or editor calls."""
from pathlib import Path
import json
import os
import tempfile
import uuid
from unittest.mock import patch
import runtime_config as rc
import bridge as b


def run(tmp):
    old_home = b.HOME
    fake = tmp/'本地 用户'
    local = fake/'AppData'/'Local'/'WordReview'
    custom = tmp/'自定义 目录'
    record_root = custom/'sessions'/'2026'
    record_root.mkdir(parents=True)
    with (patch.object(rc,'SETTINGS',local/'settings.json'),
          patch.object(rc,'LOCAL',local),patch.object(rc,'_cli',None),
          patch.object(rc,'registry_home',return_value=None) as registry,
          patch.object(Path,'home',return_value=fake),
          patch.dict(os.environ,{'PATH':str(tmp/'bin')},clear=True)):
        assert rc.data_dir()==local/'审阅记录'
        b.HOME=rc.codex_home()
        assert b.HOME==fake/'.codex'
        with patch.object(b.subprocess,'Popen',side_effect=AssertionError('no history creation')):
            assert b.catalog()=={}
        assert not b.HOME.exists()
        registry.return_value=str(custom)
        assert rc.codex_home()==custom
        os.environ['CODEX_HOME']=str(tmp/'missing')
        assert rc.codex_home()==tmp/'missing'
        b.change_home(record_root.parent)
        assert b.HOME==rc.codex_home()==custom
        assert b.codex_env()['CODEX_HOME']==str(custom)
        assert os.environ['CODEX_HOME']==str(tmp/'missing')
        rc.update_setting('data_dir',tmp/'历史备份')
        assert rc.data_dir()==tmp/'历史备份'
        try:b.change_home(tmp/'missing')
        except ValueError:pass
        else:raise AssertionError('accepted empty path')
        assert rc.codex_home()==custom
        tid=str(uuid.uuid4())
        other=str(uuid.uuid4())
        for name in [tid,other]:
            (record_root/('rollout-'+name+'.jsonl')).write_text(json.dumps(
                dict(type='session_meta',payload=dict(id=tid)))+'\n',encoding='utf8')
        with patch.object(b,'codex_cli',side_effect=ValueError('missing')):
            assert list(b.catalog())==[tid]
            (custom/'session_index.jsonl').write_text('bad line\n'+json.dumps(
                dict(id=tid,thread_name='旧对话',updated_at='2026-12-30')),encoding='utf8')
            assert b.catalog()[tid]['name']=='旧对话'
        b.change_home(None)
        assert b.HOME==tmp/'missing'
        assert rc.data_dir()==tmp/'历史备份'
        exe=tmp/'bin'/'codex.exe'
        with patch.object(rc,'store_cli',return_value=None):
            try:rc.codex_cli()
            except ValueError:pass
            else:raise AssertionError('found unexpected CLI')
            exe.parent.mkdir()
            exe.touch()
            assert rc.codex_cli()==str(exe)
        winget=local.parent/'Microsoft'/'WindowsApps'/'winget.exe'
        winget.parent.mkdir(parents=True)
        winget.touch()
        with patch.object(rc.subprocess,'run') as call,patch.object(os,'startfile') as store:
            call.return_value.returncode=0
            assert '安装完成' in rc.install() and not store.called
            assert rc.STORE_ID in call.call_args.args[0]
            call.return_value.returncode=1
            rc.install()
            assert rc.STORE_ID in store.call_args.args[0]
    b.HOME=old_home
    print('PASS: user profiles, paths, fallback index, metadata, explicit settings, simulated Store install')


if __name__=='__main__':
    with tempfile.TemporaryDirectory() as folder:
        run(Path(folder))
