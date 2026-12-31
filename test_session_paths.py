"""Offline tests, only synthetic logs and comments."""
from pathlib import Path
import uuid,json,tempfile
from unittest.mock import patch
import automatic as a
import bridge as b
def run(base):
    tid=str(uuid.uuid4())
    other=str(uuid.uuid4())
    home=base/'home'
    folder=home/'sessions'/'2026'
    folder.mkdir(parents=True)
    b.HOME=home;b.ROOT=base/'review'
    log=folder/('rollout-'+tid+'.jsonl')
    def emit(identity=tid,event='task_complete'):
        lines=[dict(type='session_meta',payload=dict(id=identity)),dict(type='event_msg',payload=dict(type=event))]
        log.write_text(''.join(json.dumps(x)+'\n' for x in lines),encoding='utf8')
    prefix='\\\\?\\'
    t=dict(id=tid,log=prefix+str(log))
    def reject(error,**kw):
        try:a.state(dict(t,**kw))
        except error as ex:print('OK',str(ex));return
        raise AssertionError(kw)
    emit()
    assert a.state(t)==a.state(dict(t,log=str(log)))==tid
    b.HOME=Path(prefix+str(home))
    assert a.state(dict(t,log=str(log)))==tid
    assert b.comparable(prefix+r'UNC\server\share\file')==Path(chr(92)*2+r'server\share\file')
    print('OK normal, extended, UNC comparison')
    reject(ValueError,id=other)
    reject(ValueError,log=None)
    reject(ValueError,log=str(folder/'missing.jsonl'))
    outside=base/log.name
    outside.write_bytes(log.read_bytes())
    reject(ValueError,log=prefix+str(outside))
    data={tid:dict(id=tid)}
    b.recover_records(data)
    assert a.state(data[tid])==tid
    emit(other);reject(ValueError)
    data={tid:dict(id=tid)}
    b.recover_records(data)
    assert 'log' not in data[tid]
    print('OK local index recovery validates session metadata')
    emit(event='task_started');reject(a.Deferred)
    emit()
    item=dict(kind='批注',key='one',resolved=False,note='test')
    job=dict(path=str(base/'demo.docx'),items=[item])
    prev=dict(thread=tid,batch='testbatch',chosen=['one'])
    with patch.object(b,'jobs',return_value=[(base,prev)]):
        assert a.candidate(job,t)==['one']
        with log.open('ab') as f:f.write(b'{"role":"user","content":"testbatch"}\n')
        assert a.candidate(job,t)==[]
    print('OK copy only / already submitted')
    with log.open('ab') as f:
        f.write(json.dumps(dict(payload=dict(role='assistant',phase='final_answer',content=[dict(text=job['path'])]))).encode()+b'\n')
    assert b.final_link(t['log'],job['path'],tid)
    assert not b.final_link(t['log'],job['path'],other)
    print('OK final answer link')
if __name__=='__main__':
    with tempfile.TemporaryDirectory() as tmp:run(Path(tmp))
