from unittest.mock import patch,MagicMock
import tempfile,uuid
from pathlib import Path
import automatic as a
import bridge as b
from types import SimpleNamespace as NS
def run():
    tid=str(uuid.uuid4())
    path=str(b.ROOT/'book.docx')
    b.bind(path,tid)
    j=dict(path=path,items=[dict(kind='批注',key='k',note='old',scope='abc',start=0,end=3,index=1,p=1,last=1,resolved=False)],signature='good',rows=[dict(text='abc',p=1,start=0,end=4)])
    update=dict(j,items=[dict(j['items'][0],note='new',key='other')])
    for states in ([j,update],[j,j,update]):
        w=a.Watch('WPS',0,path,dict(id=tid))
        w.doc=lambda:NS(Comments=NS(Count=1))
        w.cancel.wait=lambda sec:False
        with patch.object(b,'snapshot',side_effect=states),patch.object(a,'state'),patch.object(a,'idle',return_value=True),patch.object(a,'send',return_value={}) as sent,patch.object(a,'can_write',return_value=True),patch.object(a,'commit') as wr:
            m=w.cycle()
            assert '15 秒' in m and not w.cancel.is_set() and not wr.called and sent.call_count==len(states)-2,m
    x=dict(p=1,ids=['C1'])
    item=dict(kind='修订',key='i',note='插入',start=0,end=3,scope='abc')
    req=dict(j,chosen=['k'],batch='new',thread=tid,items=j['items']+[item])
    f=b.ROOT/'批次'/'prior'
    b.save(f/'snapshot.json',dict(j,batch='prior',thread=tid))
    assert not b.earlier_insertion(req,x,item,0,3,req['items'])
    b.save(f/'应用记录.json',dict(saved=True,path=path,done=[dict(p=1,new='abc')]))
    assert b.earlier_insertion(req,x,item,0,3,req['items'])
    for wrong in [dict(item,scope='other'),dict(item,note='删除'),dict(item,key='alien')]:
        assert not b.earlier_insertion(req,x,wrong,0,3,req['items'])
    assert not b.earlier_insertion(req,x,item,1,3,req['items'])
    print('stale opinion and revision protection OK')
if __name__=='__main__':
    with tempfile.TemporaryDirectory() as td:
        b.ROOT=Path(td);run()
