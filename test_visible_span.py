import bridge as b
from types import SimpleNamespace
class Editor:
    def __init__(self,t):
        self.units=t.encode('utf-16-le')
        self.row=dict(start=10,end=10+len(self.units)//2,text=t.replace('|','').strip('\r'))
    def Range(self,a,z):
        assert 10<=a<=z<=self.row['end']
        text=self.units[(a-10)*2:(z-10)*2].decode('utf-16-le','surrogatepass').replace('|','')
        return SimpleNamespace(Text=text or None)

def verify(t,old,want):
    d=Editor(t+'\r')
    loc=b.visible_span(d,d.row,old)
    assert loc==tuple(10+x for x in want),(t,old,loc)
    assert d.Range(*loc).Text==old
verify('甲乙丙','甲乙',(0,2))
verify('甲乙|丙','甲乙丙',(0,4))
verify('甲乙|丙','丙',(3,4))
verify('甲|乙|丙','乙',(2,3))
verify('|甲乙||丙|','甲乙丙',(1,6))
verify('甲||乙|||丙','乙丙',(3,8))
verify('甲😀|丙','😀',(1,3))
verify('甲😀|丙','丙',(4,5))
verify('甲😀|丙','甲😀丙',(0,5))
verify('甲'*47+'|'+'乙'*25+'续','甲'*47+'乙'*25,(0,73))
for t,old in [('甲甲甲','甲甲'),('甲乙','不存在'),('甲乙','')]:
    d=Editor(t+'\r')
    try:b.visible_span(d,d.row,old)
    except ValueError:pass
    else:raise AssertionError('invalid text accepted')
print('visible offsets OK')
