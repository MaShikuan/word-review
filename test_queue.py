import io,json
import desktop_queue as dq
from unittest.mock import patch
import automatic as a
import bridge as b
from pathlib import Path
import tempfile
j=dict(batch='demo',thread='exam',path='demo.docx',items=[dict(kind='批注',key='abc',resolved=False,note='test',index=1)],chosen=['abc'])
answer=dict(batch='demo',edits=[],complete=[],review='ok')
def line(kind,**x):
 return (json.dumps(dict(type=kind,payload=x))+'\n').encode()
start=line('event_msg',type='task_started')
user=line('response_item',type='message',role='user',content=[dict(text='【接续审阅 · 打开的文档】{"batch":"demo"}')])
end=line('event_msg',type='task_complete',last_agent_message=json.dumps(answer))
assert dq.read_result(io.BytesIO(start+end),j,{}) is None
assert dq.read_result(io.BytesIO(start+user+start+end),j,{}) is None
assert dq.read_result(io.BytesIO(start+user+end[:-1]),j,{}) is None
assert dq.read_result(io.BytesIO(start+user+end),j,{})==answer
try:dq.read_result(io.BytesIO(start+user+end.replace(b'demo',b'other')),j,{})
except ValueError:pass
else:raise AssertionError('batch mismatch')
with tempfile.TemporaryDirectory() as td:
 f=Path(td)
 b.save(f/dq.CHECKPOINT,dict(batch='demo'))
 with patch.object(b,'jobs',return_value=[(f,j)]):
  assert not a.candidate(j,dict(id='exam'))
print('queue reply validation and duplicate prevention OK')
