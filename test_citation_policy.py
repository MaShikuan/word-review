import json,uuid,tempfile
from pathlib import Path
import bridge as b
import automatic as a
import citation_fields as cf
import citation_audit as ca

def run():
    original=b.ROOT
    root=Path(tempfile.gettempdir())/('citation-policy-'+uuid.uuid4().hex[:10])
    b.ROOT=root
    try:
        one=str(uuid.uuid4());two=str(uuid.uuid4())
        path=str(root/'citation-test.docx')
        assert not b.citation_enabled(path,one)
        b.set_citation_enabled(path,one,True)
        assert b.citation_enabled(path,one)
        assert not b.citation_enabled(path,two)
        b.clear_citation_enabled()
        assert not b.citation_enabled(path,one)
        job=dict(batch='test',path=path,thread=one,items=[],chosen=[],rows=[])
        prompt=a.instructions(dict(job,citation_policy=True))
        assert '每次文稿修改保存后' in prompt
        assert '转换为指向文末编号书签的 REF 字段' in prompt
        assert '当前回写接口不能安全创建或重建原生交叉引用域' not in prompt
        assert '必须同时在正文适当位置建立对应引用' in prompt
        assert '[1–3, 5]' in prompt
        assert '引用联动' not in a.instructions(job)
        assert cf.canonical_citation_text('[1,2,3,5]') == '[1–3, 5]'
        assert cf.canonical_citation_text('[1–3, 5]') == '[1–3, 5]'
        assert cf.canonical_citation_text('[1,2,4]') == '[1, 2, 4]'
        issues=cf.citation_format_issues([{'p':1,'text':'See [1,2,3,5].'},
                                          {'p':2,'text':'[1] Sample reference entry.'}],{2})
        assert issues and issues[0]['new']=='[1–3, 5]'
        assert ca.SCHEMA['properties']['references']['type']=='array'
        assert ca.SCHEMA['properties']['citations']['type']=='array'
        snap={'rows':[{'p':1,'text':'This cites [1] and again [1].'},
                      {'p':2,'text':'[1] Sample reference entry with enough anchor.'}],
              'path':path}
        plan={'references':[{'id':'1','p':2,'label':'[1]','anchor':'[1] Sample reference'}],
              'citations':[{'p':1,'number':'1','ref_id':'1','left':' [','right':']'}],
              'unresolved':[]}
        # this intentionally fails uniqueness because context also appears again
        try:cf.validate_plan(snap,plan)
        except ValueError:pass
        else:raise AssertionError('duplicate paragraph context must be rejected')
        plan['citations']=[
            {'p':1,'number':'1','ref_id':'1','left':'cites [','right':'] and again'},
            {'p':1,'number':'1','ref_id':'1','left':'and again [','right':']'}]
        cf.validate_plan(snap,plan)
        # First-use order must match the physical bibliography order and start
        # at citation number one before SEQ/REF fields can be written.
        reverse_snap={'rows':[{'p':1,'text':'First cite [2], then [1].'},
                              {'p':2,'text':'[1] Source A with sufficient anchor.'},
                              {'p':3,'text':'[2] Source B with sufficient anchor.'}], 'path':path}
        reverse_plan={'references':[
            {'id':'1','p':2,'label':'[1]','anchor':'[1] Source A with'},
            {'id':'2','p':3,'label':'[2]','anchor':'[2] Source B with'}],
            'citations':[
                {'p':1,'number':'2','ref_id':'2','left':'First cite [','right':'], then'},
                {'p':1,'number':'1','ref_id':'1','left':'then [','right':'].'}],
            'unresolved':[]}
        cf.validate_plan(reverse_snap,reverse_plan)
        refs,groups,expected=cf.order_layout(reverse_snap['rows'],{2:'1',3:'2'})
        assert refs==['2','1'] and expected[0]=='First cite [1], then [2].'
        assert expected[1].startswith('[1] Source B') and expected[2].startswith('[2] Source A')
        assert 'batch' not in ca.SCHEMA['properties'] or ca.SCHEMA['properties']['batch']['type']=='string'
        print('citation opt-in reset, per-thread isolation, post-edit field requirement, strict mapping schema and duplicate-anchor rejection OK')
    finally:b.ROOT=original

if __name__=='__main__':run()
