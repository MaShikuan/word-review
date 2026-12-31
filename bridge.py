"""Word and WPS local review bridge for Windows. All offsets are editor offsets."""
import ctypes as ct, os, sys, json, time, uuid, subprocess, shutil, re, hashlib, bisect
from pathlib import Path
from urllib.parse import unquote
from datetime import datetime
import win32gui as gui, win32process, win32api, pythoncom
from win32com.client import dynamic

import runtime_config as runtime
from runtime_config import codex_cli
ROOT = runtime.data_dir()
HOME = runtime.codex_home()

def codex_env():
    return runtime.child_env(HOME)

def change_home(path):
    global HOME
    chosen = runtime.selected_home(path) if path else runtime.codex_home(automatic=True)
    runtime.update_setting('codex_home', chosen if path else None)
    HOME = chosen

def norm(s): return os.path.normcase(os.path.abspath(s))
def load(f): return json.loads(Path(f).read_text(encoding='utf-8-sig'))
def save(f,obj):
    f=Path(f); f.parent.mkdir(parents=True, exist_ok=True)
    t=f.with_suffix('.'+uuid.uuid4().hex+'.part')
    t.write_text(json.dumps(obj,ensure_ascii=False,indent=2),encoding='utf8')
    os.replace(t,f)
def val(o,p,default=None):
    try:return getattr(o,p)
    except Exception:return default
def program(hwnd):
    try:
        p=win32api.OpenProcess(0x410,False,win32process.GetWindowThreadProcessId(hwnd)[1])
        return os.path.basename(win32process.GetModuleFileNameEx(p,0)).lower()
    except Exception:return ''

EDITOR_PROGRAMS={'winword.exe':'Word','wps.exe':'WPS'}
EDITOR_CLASSES={'OpusApp','KMainWindow','KOpusApp','kwps','Qt5QWindowIcon','Qt5152QWindowIcon'}
def editor_windows():
    """Return visible Word/WPS top-level windows without assuming one WPS class name."""
    result=[]
    foreground=gui.GetForegroundWindow()
    def collect(hwnd,_):
        if not gui.IsWindowVisible(hwnd):return
        exe=program(hwnd)
        name=EDITOR_PROGRAMS.get(exe)
        if not name:return
        result.append((0 if hwnd==foreground else 1,hwnd,name,gui.GetClassName(hwnd)))
    gui.EnumWindows(collect,None)
    result.sort(key=lambda item:(item[0],item[1]))
    return result
def is_editor_window(hwnd):
    return any(h==hwnd for _,h,_,_ in editor_windows())
def native(h):
    iid=(ct.c_ubyte*16).from_buffer_copy(bytes(pythoncom.IID_IDispatch))
    ptr=ct.c_void_p()
    if ct.windll.oleacc.AccessibleObjectFromWindow(h,-16,ct.byref(iid),ct.byref(ptr)):return
    try:return dynamic.Dispatch(pythoncom.ObjectFromAddress(ptr.value,pythoncom.IID_IDispatch))
    finally:ct.WINFUNCTYPE(ct.c_ulong,ct.c_void_p)(ct.cast(ptr,ct.POINTER(ct.POINTER(ct.c_void_p)))[0][2])(ptr)
def active(name,hwnd=0):
    if name=='WPS':
        # WPS can keep several COM application instances alive. The global
        # KWPS.Application object may point at a hidden document instead of
        # the visible WPS window selected by the user. Prefer the document
        # object exposed by that window's _WwG view and keep the COM fallback
        # for WPS builds that do not expose the native view.
        if hwnd:
            children=[]
            gui.EnumChildWindows(hwnd,lambda x,_:children.append(x)
                                 if gui.GetClassName(x)=='_WwG' and gui.IsWindowVisible(x) else None,None)
            for child in children:
                win=native(child)
                try:
                    doc=win.Document if win is not None else None
                    if doc is not None:
                        return doc
                except Exception:
                    pass
        app=dynamic.Dispatch(pythoncom.GetActiveObject('KWPS.Application').QueryInterface(pythoncom.IID_IDispatch))
        doc=app.ActiveDocument
        if hwnd and not is_editor_window(hwnd):raise ValueError('请先打开 WPS 文字文档。')
        return doc
    if name!='Word':raise ValueError('请先点一下 Word 或 WPS 正文。')
    handles=[]
    if hwnd:handles=[hwnd]
    else:handles=[h for _,h,kind,_ in editor_windows() if kind=='Word']
    for h in handles:
        if not gui.IsWindow(h) or program(h)!='winword.exe':continue
        children=[]
        gui.EnumChildWindows(h,lambda x,_:children.append(x) if gui.GetClassName(x)=='_WwG' and gui.IsWindowVisible(x) else None,None)
        for w in children:
            win=native(w)
            if win is not None:return win.Document
    raise ValueError('请先打开 Word 文档并退出受保护视图。')
def identity(d):
    path=str(d.FullName)
    if not d.Path or not re.match(r'^[a-zA-Z]:[\\/]',path) or not Path(path).is_file():
        raise ValueError('请先把文件保存到本地磁盘。')
    if Path(path).suffix.lower() not in ('.docx','.doc','.wps','.docm'):
        raise ValueError('请使用本地 Word 或 WPS 文字文档。')
    return path
def confirm(d,path):
    if norm(identity(d))!=norm(path):raise ValueError('文档已切换，请返回原文件。')
def watched_document(name,hwnd,path):
    """Read a uniquely matched open WPS file without switching the user's tab."""
    if name!='WPS':
        doc=active(name,hwnd)
        confirm(doc,path)
        return doc
    if hwnd:
        children=[]
        gui.EnumChildWindows(hwnd,lambda x,_:children.append(x)
                             if gui.GetClassName(x)=='_WwG' and gui.IsWindowVisible(x) else None,None)
        for child in children:
            win=native(child)
            try:
                doc=win.Document if win is not None else None
                if doc is not None and norm(str(doc.FullName))==norm(path):
                    confirm(doc,path)
                    return doc
            except Exception:
                pass
    app=dynamic.Dispatch(pythoncom.GetActiveObject('KWPS.Application').QueryInterface(pythoncom.IID_IDispatch))
    matches=[doc for doc in app.Documents if norm(str(doc.FullName))==norm(path)]
    if len(matches)!=1:raise ValueError('未找到唯一的已绑定文档，请检查原文件是否仍在 WPS 中打开。')
    confirm(matches[0],path)
    return matches[0]
def digest(s):return hashlib.sha256(s.encode('utf-8','surrogatepass')).hexdigest()
def locate(d):
    rows=[]
    for i,p in enumerate(d.Paragraphs,1):
        r=p.Range
        rows.append(dict(p=i,start=r.Start,end=r.End,text=(r.Text or '').rstrip('\r\x07')))
    return rows
def notes(d,rows):
    starts=[p['start'] for p in rows]
    def which(x): return max(1,bisect.bisect_right(starts,x))
    out=[]
    for kind,coll in [('批注',d.Comments),('修订',d.Revisions)]:
        for idx,item in enumerate(coll,1):
            r=item.Scope if kind=='批注' else item.Range
            if r.StoryType!=1:continue
            if kind=='批注':
                resolved=bool(val(item,'Done',False))
                text=(item.Range.Text or '').strip()
                replies=val(item,'Replies')
                if replies is not None:
                    for k in range(1,replies.Count+1):
                        reply=replies.Item(k)
                        if (reply.Range.Text or '').strip()==text:continue
                        text+='\n回复：'+(reply.Range.Text or '').strip()
            else:
                text={1:'插入',2:'删除',3:'格式',9:'替换',14:'移出',15:'移入'}.get(item.Type,'修订 '+str(item.Type))
            a,b=r.Start,r.End
            scope=r.Text or ''
            if a==b:scope=''
            key=digest(json.dumps([kind,text,scope,which(a),a-starts[which(a)-1]],ensure_ascii=False))
            out.append(dict(resolved=resolved if kind=='批注' else False,index=idx,kind=kind,p=which(a),last=which(max(a,b-1)),start=a,end=b,scope=scope,note=text,key=key))
    return sorted(out,key=lambda x:(x['start'],x['kind']))
def snapshot(d):
    path=identity(d)
    count=d.Comments.Count
    before=d.Content.Text or ''
    rows=locate(d); items=notes(d,rows)
    if d.Comments.Count!=count or (d.Content.Text or '')!=before:raise ValueError('正文正在变化，请稍后重新读取。')
    return dict(path=path,comments_count=count,rows=rows,items=items,signature=digest(before))
def utf16(s):return len(s.encode('utf-16-le'))//2
def collision(a,b,c,e):return a<e and c<b if c!=e else a<=c<=b
def issue(x):return ('C' if x['kind']=='批注' else 'R')+str(x['index'])
def block(x):
    return '\n' in x['old'] or '\n' in x['new']
def last_para(x):
    return x['p']+x['old'].count('\n')
def edit_label(x):
    a=x['p'];z=last_para(x)
    source=f'第{a}–{z}段' if z>a else f'第{a}段'
    if block(x):source+=' → %d 段'%(x['new'].count('\n')+1)
    return source
def linked(job,x):
    limits={issue(n):(n['p'],n['last']) for n in job['items'] if n['key'] in job['chosen']}
    return block(x) or any(not limits[k][0]<=x['p']<=limits[k][1] for k in x['ids'])
def expand_block(job,x):
    # The model names a consecutive range. Always show the exact snapshot text.
    match=re.fullmatch(r'【段落([0-9]{1,6})-([0-9]{1,6})】',x['old'])
    if match and job.get('scope_version')==2:
        a,z=map(int,match.groups())
        if a!=x['p'] or not a<=z<=len(job['rows']):raise ValueError('整合段号不符。')
        x['old']='\n'.join(row['text'] for row in job['rows'][a-1:z])
    if re.search(r'[\x00-\x09\x0b-\x1f]',x['old']+x['new']):raise ValueError('改文中含不可用的控制字符。')
    if not x['old'] or x['old']==x['new']:raise ValueError('请提供有效替换。')
    if block(x):
        a=x['p'];z=last_para(x)
        if job.get('scope_version')!=2 or z>len(job['rows']):raise ValueError('段落范围超出正文。')
        if any(not t.strip() for t in (x['old']+'\n'+x['new']).split('\n')):raise ValueError('整合范围不能包含空段。')
        if x['old']!='\n'.join(row['text'] for row in job['rows'][a-1:z]):raise ValueError('整合原文与段落快照不一致。')
    elif job['rows'][x['p']-1]['text'].count(x['old'])!=1:raise ValueError('第 %s 段的原文需唯一且完全相同。'%x['p'])

def validate(job,reply):
    if not isinstance(reply,dict) or reply.get('batch')!=job['batch']:raise ValueError('批次编号不一致。')
    if not isinstance(reply.get('review'),str) or not reply['review'].strip():raise ValueError('缺少全文核对说明。')
    edits=reply.get('edits')
    if type(edits)!=list or len(edits)>300:raise ValueError('建议格式有误或超过 300 条。')
    allowed={issue(x) for x in job['items'] if x['key'] in job['chosen']}
    if type(reply.get('complete'))!=list or any(i not in allowed or not i.startswith('C') for i in reply['complete']):raise ValueError('完成编号不正确。')
    for x in edits:
        if not isinstance(x,dict) or not isinstance(x.get('ids'),list) or not x['ids'] or any(i not in allowed for i in x['ids']):raise ValueError('缺少对应的意见编号。')
        if not isinstance(x,dict) or type(x.get('p'))!=int or not (1<=x['p']<=len(job['rows'])):raise ValueError('段落编号有误。')
        if not all(type(x.get(k))==str for k in ['old','new','why']):raise ValueError('建议缺少原文、改文或理由。')
        expand_block(job,x)
    for i,x in enumerate(edits):
        for y in edits[:i]:
            if (block(x) or block(y)) and x['p']<=last_para(y) and y['p']<=last_para(x):
                raise ValueError('联动建议的段落范围重叠。')
    return edits
def visible_span(d,row,old):
    """Translate visible paragraph text to editor positions, excluding boundary markers."""
    text=row['text'];start=row['start'];end=row['end']
    pos=text.find(old)
    if not old or pos<0 or text.find(old,pos+1)!=-1:raise ValueError('原句不唯一，无法定位')
    left=text[:pos];right=left+old
    cache={start:''}
    def prefix(i):
        if i not in cache:cache[i]=d.Range(start,i).Text or ''
        return cache[i]
    # Hidden comment references and tracked deletions produce equal adjacent prefixes.
    # Use the right edge for a start, the left edge for an end.
    def boundary(target,is_start):
        size=utf16(target)
        guess=min(start+size,end)
        neighbor=guess+(1 if is_start else -1)
        if prefix(guess)==target and (neighbor<start or neighbor>end or prefix(neighbor)!=target):
            return guess
        lo=start;hi=end
        while lo<hi:
            mid=(lo+hi+int(is_start))//2
            length=utf16(prefix(mid))
            if is_start:
                if length<=size:lo=mid
                else:hi=mid-1
            elif length>=size:hi=mid
            else:lo=mid+1
        if prefix(lo)!=target:raise ValueError('无法逐字核对段内位置，原文未改')
        return lo
    a=boundary(left,True);b=boundary(right,False)
    if not start<=a<b<=end or d.Range(a,b).Text!=old:
        raise ValueError('编辑器返回的文字与原句不符，原文未改')
    return a,b

def earlier_insertion(job,x,item,a,b,items):
    # Only an intact, previously saved insertion by this tool, explicitly covered
    # by the current comment, can be revised again. Never accept/reject revisions.
    if item['note']!='插入' or not item['scope'] or not a<=item['start']<item['end']<=b:return False
    if not job.get('thread') or not job.get('path') or not job.get('batch'):return False
    if not any(i['key']==item['key'] for i in job['items']):return False
    requested={i['key'] for i in job['items'] if i['kind']=='批注' and i['key'] in job['chosen'] and issue(i) in x['ids']}
    if not any(i['key'] in requested and not i['resolved'] and i['start']<=item['start'] and item['end']<=i['end'] for i in items):return False
    for f,prev in jobs(job['path']):
        if prev.get('thread')!=job['thread'] or prev['batch']==job['batch']:continue
        if not (f/'应用记录.json').is_file():continue
        rec=load(f/'应用记录.json')
        if not rec.get('saved') or norm(rec.get('path',''))!=norm(job['path']):continue
        if any(e['p']==x['p'] and e['new']==item['scope'] for e in rec['done']):return True
    return False

def revision_id(rev):
    return digest(str(rev.Author)+'|'+str(rev.Date))

def saved_ranges(job,p,text):
    for folder,old in jobs(job['path']):
        if old['thread']!=job['thread'] or old['batch']==job['batch']:continue
        if not (folder/'应用记录.json').exists():continue
        rec=load(folder/'应用记录.json')
        if not rec.get('saved') or norm(rec.get('path',''))!=norm(job['path']):continue
        if not any(e['p']==p for e in rec['done']):continue
        data=rec.get('insertions',{}).get(str(p),{})
        if data.get('text')==digest(text):return data['ranges']
        break
    return []

def owned_parts(d,job,x,row,a,b,items,r):
    """Match visible intervals and revision metadata, including WPS split runs."""
    p=x['p'];text=row['text']
    chosen={i['key'] for i in job['items'] if i['kind']=='批注' and i['key'] in job['chosen'] and issue(i) in x['ids']}
    allowed=[n for n in items if n['key'] in chosen and not n['resolved']]
    known=saved_ranges(job,p,text)
    hits=[i for i in items if i['kind']=='修订' and collision(a,b,i['start'],i['end'])]
    if any(i['note']!='插入' for i in hits):return False
    if not hits or not r.Revisions.Count:return False
    seen=set()
    for rev in r.Revisions:
        rr=rev.Range
        if rev.Type!=1:return False
        aa=max(rr.Start,a);bb=min(rr.End,b)
        if aa>=bb or not any(n['start']<=aa and bb<=n['end'] for n in allowed):return False
        matches=[n for n in hits if n['start']<=aa and bb<=n['end']]
        if len(matches)!=1:return False
        n=matches[0];seen.add(n['key'])
        if not any(i['key']==n['key'] for i in job['items']):return False
        if known:
            left=len(d.Range(row['start'],aa).Text or '')
            right=len(d.Range(row['start'],bb).Text or '')
            if not left<right or text[left:right]!=d.Range(aa,bb).Text:return False
            covered=left
            stamp=revision_id(rev)
            for lo,hi,rev_id in sorted(known):
                if lo<=covered<hi and rev_id==stamp:covered=hi
            if covered<right:return False
        elif not earlier_insertion(job,x,n,a,b,items):return False
    return seen=={i['key'] for i in hits}

def saved_insertions(d,job,done):
    # Save only the portions we can attribute to this tool. Future requests
    # require the same document, task, resulting paragraph and revision stamp.
    result={}
    if any(block(x) for x in done):return result
    for p in {x['p'] for x in done}:
        text=job['rows'][p-1]['text']
        ranges=[(lo,hi,stamp) for lo,hi,stamp in saved_ranges(job,p,text)]
        for x in sorted((e for e in done if e['p']==p),key=lambda e:text.index(e['old']),reverse=True):
            a=text.index(x['old']);b=a+len(x['old']);shift=len(x['new'])-(b-a)
            updated=[(a,b+shift,None)]
            for lo,hi,stamp in ranges:
                if lo<a:updated.append((lo,min(hi,a),stamp))
                if hi>b:updated.append((max(lo,b)+shift,hi+shift,stamp))
            ranges=updated
            text=text[:a]+x['new']+text[b:]
        para=d.Paragraphs.Item(p).Range
        if (para.Text or '').rstrip('\r\x07')!=text:continue
        actual=[]
        for rev in para.Revisions:
            if rev.Type!=1:continue
            rr=rev.Range;stamp=revision_id(rev)
            st=len(d.Range(para.Start,rr.Start).Text or '')
            en=len(d.Range(para.Start,rr.End).Text or '')
            if text[st:en]!=rr.Text:continue
            # WPS can combine adjacent pieces of an insertion into this
            # round's new run and assign its timestamp to the whole run.
            merged=any(tag is None and lo<en and st<hi for lo,hi,tag in ranges)
            for lo,hi,expected in ranges:
                if expected not in (None,stamp) and not merged:continue
                left=max(st,lo);right=min(en,hi)
                if left<right:actual.append([left,right,stamp])
        result[str(p)]=dict(text=digest(text),ranges=actual)
    return result

def block_span(d,job,rows,items,x):
    start=x['p'];end=last_para(x)
    group=rows[start-1:end]
    if '\n'.join(row['text'] for row in group)!=x['old']:raise ValueError('整合段落已变化。')
    a=group[0]['start'];b=group[-1]['end']-1
    r=d.Range(a,b)
    if r.Text!=x['old'].replace('\n','\r'):raise ValueError('段落分隔符或隐藏文字需人工核对。')
    if r.Tables.Count or r.Sections.Count!=1 or r.ListFormat.ListType!=0:raise ValueError('包含表格、分节或编号。')
    styles=set()
    for row in group:
        q=d.Paragraphs.Item(row['p']).Range
        if q.ParagraphFormat.OutlineLevel!=10 or q.ListFormat.ListType!=0:raise ValueError('标题或编号需要单独保留。')
        styles.add((q.Style.NameLocal,q.ParagraphFormat.Alignment,q.ParagraphFormat.FirstLineIndent,q.ParagraphFormat.LeftIndent))
    if len(styles)!=1:raise ValueError('跨段格式不一致。')
    if r.Revisions.Count or any(n['kind']=='修订' and collision(a,b,n['start'],n['end']) for n in items):
        raise ValueError('合并范围内有未接受的修订。')
    return a,b

def expected_body(d,valid):
    body=d.Content.Text or ''
    for a,b,x in sorted(valid,key=lambda v:v[0],reverse=True):
        left=len(d.Range(d.Content.Start,a).Text or '') if a>d.Content.Start else 0
        old=x['old'].replace('\n','\r')
        if body[left:left+len(old)]!=old:raise ValueError('无法核对整合位置，未写入。')
        body=body[:left]+x['new'].replace('\n','\r')+body[left+len(old):]
    return body

REFERENCE=re.compile(r'\[\d+(?:\s*[,，–-]\s*\d+)*\]')
FORMULA=re.compile(r'(?<![A-Za-z0-9])(?:[A-Z][a-z]?\d*)+(?![A-Za-z0-9])')
MIXED=9999999

def script_tokens(text):
    for m in REFERENCE.finditer(text):
        yield m.start(),m.end(),'ref'
    for m in FORMULA.finditer(text):
        for digit in re.finditer(r'\d+',m.group()):
            yield m.start()+digit.start(),m.start()+digit.end(),(m.group(),digit.start())

def font_signature(r):
    ft=r.Font
    style=tuple(getattr(ft,k) for k in ('Size','Superscript','Subscript','Bold','Italic',
        'Underline','Color','StrikeThrough','Hidden','Spacing','NameAscii','NameFarEast'))
    if MIXED in style or not all(style[-2:]):
        raise ValueError('局部样式不一致，已保留原文')
    return style

def script_plan(d,row,a,b,x):
    """Map only proven reference and formula styles. Never flatten arbitrary formatting."""
    old,new=x['old'],x['new']
    ft=d.Range(a,b).Font
    mixed=MIXED in (ft.Size,ft.Bold,ft.Italic,ft.Superscript,ft.Subscript)
    if block(x):
        if mixed:raise ValueError('段落合并涉及不同字符格式，已保留原文')
        return []
    if not mixed and not REFERENCE.search(new):return []
    if utf16(old)!=b-a:
        if mixed:raise ValueError('混排文字含隐藏标记，无法核对位置')
        return []
    styles={};base=None;last=0
    def register(key,style):
        if styles.setdefault(key,style)!=style:raise ValueError('同类标记样式不同，已保留原文')
    for lo,hi,key in sorted(script_tokens(old))+[(len(old),len(old),None)]:
        for start,end,tag in ((last,lo,None),(lo,hi,key)):
            if start==end:continue
            r=d.Range(a+utf16(old[:start]),a+utf16(old[:end]))
            if r.Text!=old[start:end]:raise ValueError('标记位置发生变化')
            style=font_signature(r)
            if tag=='ref' and style[1] or isinstance(tag,tuple) and style[2]:
                register(tag,style)
            else:
                if style[1] or style[2] or (base and base!=style):
                    raise ValueError('存在无法对应的局部格式，已保留原文')
                base=style
        last=hi
    if not base or (mixed and not styles):raise ValueError('无法确认正文样式，已保留原文')
    if 'ref' not in styles and REFERENCE.search(new) and not REFERENCE.search(old):
        # New citations can inherit an existing superscript from this same paragraph.
        for m in REFERENCE.finditer(row['text']):
            left=row['start']+utf16(row['text'][:m.start()])
            sample=d.Range(left,left+utf16(m.group()))
            if sample.Text==m.group() and not sample.Fields.Count:
                ref=font_signature(sample)
                if ref[1]:register('ref',ref)
    if not styles:return []
    if any(st[3:]!=base[3:] for st in styles.values()):
        raise ValueError('有额外的字体或强调样式，已保留原文')
    plan=[];last=0
    for lo,hi,key in sorted(script_tokens(new)):
        if key not in styles:continue
        if last<lo:plan.append((last,lo,base))
        plan.append((lo,hi,styles[key]));last=hi
    if last<len(new):plan.append((last,len(new),base))
    return plan

def format_inserted(d,r,text,plan):
    if not plan:return
    if r.Text!=text or r.End-r.Start!=utf16(text):raise ValueError('无法核对新文字范围')
    origin=r.Start
    for start,end,style in plan:
        part=d.Range(origin+utf16(text[:start]),origin+utf16(text[:end]))
        if part.Text!=text[start:end]:raise ValueError('新文字位置已变化')
        font=part.Font
        size,sup,sub=style[:3]
        if font.Superscript!=sup:font.Superscript=bool(sup)
        if font.Subscript!=sub:font.Subscript=bool(sub)
        if font.Size!=size:font.Size=size
        if font_signature(part)!=style:raise ValueError('上标、下标或正文格式未通过核对')

def span(d,job,rows,items,x,plans=None):
    p=x['p']; row=rows[p-1]; old=x['old']; txt=row['text']
    if block(x):a,b=block_span(d,job,rows,items,x)
    else:
        if txt!=job['rows'][p-1]['text'] or txt.count(old)!=1:raise ValueError('原段落已变化')
        a,b=visible_span(d,row,old)
    r=d.Range(a,b)
    if r.Fields.Count or r.InlineShapes.Count or r.OMaths.Count or r.Hyperlinks.Count or r.ContentControls.Count or r.Footnotes.Count or r.Endnotes.Count:raise ValueError('含域、公式、链接或嵌入对象')
    hits=[n for n in items if collision(a,b,n['start'],n['end'])]
    if any(n['kind']=='批注' and n['key'] in job['chosen'] and not any(i['key']==n['key'] and issue(i) in x['ids'] for i in job['items']) for n in hits):
        raise ValueError('与同批另一条批注重叠')
    if any(n['kind']=='批注' and n['key'] not in job['chosen'] and not (n['resolved'] and n['start']==n['end'] and not n['scope'] and r.Revisions.Count) for n in hits):raise ValueError('与其他批注重叠')
    if r.Revisions.Count or any(n['kind']=='修订' for n in hits):
        if not owned_parts(d,job,x,row,a,b,items,r):raise ValueError('与未核实的修订重叠，已保留原文')
    plan=script_plan(d,row,a,b,x)
    if plans is not None:plans[a]=plan
    return a,b
def apply(d,job,reply,indices,folder,automatic=False,cancel=None):
    all_edits=validate(job,reply)
    edits=[all_edits[i] for i in sorted(set(indices))]
    if (folder/'应用记录.json').exists():raise ValueError('本批次已经应用，请重新读取。')
    confirm(d,job['path'])
    if d.ProtectionType!=-1:raise ValueError('受保护的文档无法回写。请在编辑器中解除保护后重试。')
    if not automatic and not d.Saved:
        d.Save()
        confirm(d,job['path'])
        if not d.Saved:raise ValueError('当前文件尚未保存，未开始应用。')
    current=snapshot(d); rows=current['rows']; items=current['items']
    if current['signature']!=job['signature'] or len(rows)!=len(job['rows']):
        raise ValueError('正文发生变化，需重新生成建议。新增普通批注不影响正文。')
    if not set(job['chosen']).issubset({x['key'] for x in items if not x['resolved']}):
        raise ValueError('已选批注或修订发生变化，请重新读取。')
    if any(sum(i['key']==k for i in items)!=1 for k in job['chosen']):raise ValueError('发现重复批注，无法区分，请先核对。')
    targets={}
    for orig in job['items']:
        cid=issue(orig)
        if cid not in reply['complete'] or orig['key'] not in job['chosen']:continue
        live=[it for it in items if it['key']==orig['key'] and not it['resolved']]
        if len(live)==1:
            cm=d.Comments.Item(live[0]['index'])
            targets[cid]=(cm,cm.Range.Text)
    valid=[]; skipped=[];plans={}
    for x in edits:
        try:
            a,b=span(d,job,rows,items,x,plans)
            if any(collision(a,b,m,n) for m,n,_ in valid):raise ValueError('建议互相重叠')
            valid.append((a,b,x))
        except Exception as e:skipped.append('第%d段 · %s'%(x['p'],str(e)[:120]))
    structural=any(block(x) for x in edits)
    if not valid or ((automatic or structural) and skipped):return [],skipped,None
    expected=expected_body(d,valid) if structural else None
    if automatic:
        if cancel.is_set():raise ValueError('已停止。')
        if d.Comments.Count!=current['comments_count'] or digest(d.Content.Text or '')!=job['signature']:
            raise ValueError('正在编辑，请重新核对文档。')
        if not d.Saved:
            confirm(d,job['path'])
            d.Save()
            confirm(d,job['path'])
            if not d.Saved or d.Comments.Count!=current['comments_count']:raise ValueError('文档有另一次编辑，无法安全保存。')
        if cancel.is_set():raise ValueError('已停止。')
    folder.mkdir(exist_ok=True,parents=True)
    src=Path(job['path']); dst=folder/('回写前-'+uuid.uuid4().hex[:8]+src.suffix)
    shutil.copy2(src,dst)
    if not d.Saved or digest(d.Content.Text or '')!=job['signature']:raise ValueError('文档正在变动，已暂停。')
    if automatic:
        if cancel.is_set() or current['comments_count']!=d.Comments.Count or not d.Saved:raise ValueError('文件正在变化或已停止。')
        if notes(d,rows)!=items:raise ValueError('批注或修订已有变化，需确认。')
    prev=d.TrackRevisions; done=[]; count=d.Comments.Count
    try:
        d.TrackRevisions=True
        if not d.TrackRevisions:raise ValueError('无法开启修订。')
        for a,b,x in sorted(valid,key=lambda t:t[0],reverse=True):
            confirm(d,job['path'])
            r=d.Range(a,b)
            if r.Text!=x['old'].replace('\n','\r') or d.Comments.Count!=count:
                skipped.append('文档已变化，余下操作已暂停。');break
            r.Text=x['new'].replace('\n','\r')
            try:format_inserted(d,r,x['new'],plans[a])
            except Exception as ex:
                save(folder/'应用记录.json',dict(done=done,resolved=[],skipped=[str(ex)],backup=str(dst),saved=False))
                raise ValueError('格式核对失败，未保存，请核对修改和备份。'+str(ex)) from ex
            done.append(x)
            if d.Comments.Count!=count:
                skipped.append('批注数量变化，请立即核对或撤销。');break
    except Exception as e:
        if (folder/'应用记录.json').exists():raise
        skipped.append('已暂停，请核对文档。'+str(e)[:140])
    finally:
        try:d.TrackRevisions=prev
        except Exception:skipped.append('请手动检查修订开关。')
    if (automatic or structural) and done:
        try:
            if structural and (d.Content.Text or '')!=expected:raise ValueError('整合后全文或段落分隔符不一致。')
            for para in ([] if structural else {x['p'] for x in done}):
                want=rows[para-1]['text']
                for aa,bb,x in sorted(valid,key=lambda t:t[0],reverse=True):
                    if x in done and x['p']==para:
                        pos=rows[para-1]['text'].index(x['old'])
                        want=want[:pos]+x['new']+want[pos+len(x['old']):]
                if (d.Paragraphs.Item(para).Range.Text or '').rstrip('\r\x07')!=want:raise ValueError('回写文字核对未通过。')
            if d.Comments.Count!=count or len(done)!=len(edits):raise ValueError('批注或改动数量不符。')
        except Exception as e:
            save(folder/'应用记录.json',dict(done=done,resolved=[],skipped=[str(e)],backup=str(dst),saved=False))
            raise ValueError('未自动保存，请立即核对修改与备份。'+str(e))
    resolved=[]
    if done and d.Comments.Count==count:
        for cid,(cm,ctext) in targets.items():
            needed=[x for x in all_edits if cid in x['ids']]
            if not needed or not all(x in done for x in needed):continue
            try:
                if structural and (d.Content.Text or '')!=expected:raise ValueError('整合正文需核对')
                for para in ([] if structural else set(x['p'] for x in needed)):
                    want=rows[para-1]['text']
                    for aa,bb,x in sorted(valid,key=lambda t:t[0],reverse=True):
                        if x in done and x['p']==para:want=want.replace(x['old'],x['new'],1)
                    if (d.Paragraphs.Item(para).Range.Text or '').rstrip('\r\x07')!=want:raise ValueError('改后文字需核对')
                if cm.Range.Text!=ctext:raise ValueError('批注变化')
                cm.Done=True
                if not cm.Done:raise ValueError('编辑器未确认')
                resolved.append(cid)
            except Exception as e:
                mode=val(d,'CompatibilityMode',None)
                hint='Word 旧兼容模式无法自动解决，请手动核对。' if mode is not None and mode<15 else str(e)[:80]
                skipped.append(cid+' 未自动解决。'+hint)
    indices={issue(orig):it['index'] for orig in job['items'] if orig['key'] in job['chosen']
             for it in items if it['kind']=='批注' and it['key']==orig['key']}
    save(folder/'应用记录.json',dict(done=done,resolved=resolved,skipped=skipped,backup=str(dst),comment_indices=indices))
    return done,skipped,dst


def catalog():
    if not (HOME/'sessions').is_dir():
        return {}
    data={}
    try:
        proc=subprocess.Popen([codex_cli(),'app-server','--stdio','--disable','apps','-c','mcp_servers={}'],env=codex_env(),creationflags=0x08000000,stdin=subprocess.PIPE,stdout=subprocess.PIPE,stderr=subprocess.DEVNULL)
        import threading
        timer=threading.Timer(18,proc.kill);timer.start()
        def rpc(i,m,args):
            proc.stdin.write((json.dumps(dict(id=i,method=m,params=args))+'\n').encode());proc.stdin.flush()
            while True:
                r=json.loads(proc.stdout.readline())
                if r.get('id')==i:return r['result']
        try:
            rpc(1,'initialize',dict(clientInfo=dict(name='document_review',version='1.0')))
            page=None
            for i in range(2,12):
                r=rpc(i,'thread/list',dict(limit=100,sortKey="updated_at",cursor=page,useStateDbOnly=True))
                for t in r['data']:
                    name=(t.get('name') or t.get('preview') or '未命名对话').strip().replace('\n',' ')[:75]
                    data[t['id']]=dict(id=t['id'],name=name,cwd=t.get('cwd'),log=t.get('path'),date=datetime.fromtimestamp(t['updatedAt']).strftime('%m/%d'))
                page=r.get('nextCursor')
                if not page:break
        finally:
            timer.cancel();proc.terminate();proc.wait(timeout=4)
    except Exception:pass
    if not data and (HOME/'session_index.jsonl').is_file():
        for line in reversed((HOME/'session_index.jsonl').read_text(encoding='utf-8-sig',errors='replace').splitlines()):
            try:
                t=json.loads(line)
                tid=str(uuid.UUID(t['id']))
                data.setdefault(tid,dict(id=tid,name=str(t.get('thread_name') or '未命名对话')[:75],
                            date=str(t.get('updated_at',''))[5:10]))
            except (ValueError,TypeError,KeyError,AttributeError):
                continue
    # A stale absolute path may refer to a previous PC. Verify the metadata
    # in this home or look up the same ID under its sessions tree.
    for tid, entry in data.items():
        if entry.get('log'):
            try:entry['log']=str(session_file(entry['log'],tid))
            except (OSError,ValueError):entry.pop('log',None)
    if not data or any(not t.get('log') for t in data.values()):
        recover_records(data,discover=not data)
    return {tid:t for tid,t in data.items() if t.get('log')}

def recover_records(data,discover=False):
    # The local title index can omit record paths. Require a single matching
    # file under sessions and verify its own metadata before using it.
    missing={key:[] for key,t in data.items() if not t.get('log')}
    for f in (HOME/'sessions').rglob('*.jsonl'):
        key=f.stem[-36:]
        if discover:missing.setdefault(key,[])
        if key in missing and f.stem.endswith('-'+key):missing[key].append(f)
    for key,paths in missing.items():
        if len(paths)!=1:continue
        try:
            if str(uuid.UUID(key))!=key:continue
            record=session_file(paths[0],key)
            if discover:
                date=datetime.fromtimestamp(record.stat().st_mtime)
                data[key]=dict(id=key,date=date.strftime('%m/%d'),name='本地对话 '+date.strftime('%Y-%m-%d %H:%M'))
            data[key]['log']=str(record)
        except (OSError,ValueError):continue

def bound():
    try:return load(ROOT/'关联.json')
    except FileNotFoundError:return {}
def bind(path,tid):
    b=bound();b[norm(path)]=str(uuid.UUID(tid));save(ROOT/'关联.json',b)

def citation_rules():
    try:return load(ROOT/'引用联动.json')
    except FileNotFoundError:return {}

def citation_enabled(path,tid):
    key=digest(norm(path)+'\0'+str(uuid.UUID(tid)))
    return bool(citation_rules().get(key,False))

def set_citation_enabled(path,tid,enabled=True):
    rules=citation_rules();key=digest(norm(path)+'\0'+str(uuid.UUID(tid)))
    if enabled:rules[key]=True
    else:rules.pop(key,None)
    save(ROOT/'引用联动.json',rules)

def clear_citation_enabled():
    """Citation linking is opt-in for each application launch."""
    save(ROOT/'引用联动.json',{})
def comparable(path):
    # Compare resolved names only. Keep the native long path for file access.
    text=str(path)
    if text[:8].casefold()=='\\\\?\\unc\\':
        return Path('\\\\'+text[8:])
    if re.match(r'^\\\\\?\\[a-zA-Z]:\\',text):
        return Path(text[4:])
    return Path(text)

def session_file(log,tid):
    if not log:raise ValueError('此对话缺少本地记录，请刷新任务。')
    try:
        root=(HOME/'sessions').resolve(strict=True)
        f=Path(log).resolve(strict=True)
    except FileNotFoundError:
        raise ValueError('找不到原对话记录，请刷新任务并确认对话未归档。') from None
    except OSError:
        raise ValueError('无法访问本地对话记录，请检查目录权限。') from None
    if not comparable(f).is_relative_to(comparable(root)) or not f.is_file():
        raise ValueError('任务记录不在当前 Codex 会话目录内，已停止。')
    if not f.name.casefold().endswith(tid+'.jsonl'):
        raise ValueError('记录文件名与原对话编号不符，已停止。')
    try:
        with f.open('rb') as stream:
            meta=json.loads(stream.readline(4*1024*1024))
    except (OSError,ValueError):
        raise ValueError('原对话记录暂时无法读取，请稍后刷新任务。') from None
    if (not isinstance(meta,dict) or meta.get('type')!='session_meta'
            or not isinstance(meta.get('payload'),dict) or meta['payload'].get('id')!=tid):
        raise ValueError('记录内的对话编号与所选任务不符，已停止。')
    return f

def final_link(log,path,tid):
    if not log:return False
    try:
        f=session_file(log,tid)
        with f.open('rb') as stream:
            stream.seek(max(0,f.stat().st_size-4*1024*1024))
            for line in stream:
                if b'"assistant"' not in line or b'final_answer' not in line: continue
                try:msg=json.loads(line)['payload']
                except Exception:continue
                if msg.get('role')!='assistant' or msg.get('phase')!='final_answer':continue
                for part in msg.get('content',[]):
                    s=unquote(part.get('text','')).replace('\\','/').casefold()
                    if re.search(re.escape(norm(path).replace('\\','/').casefold())+r'(?=$|[\s)\]#"\x60，。])',s):return True
    except (OSError,ValueError):pass
    return False
def match(path,threads):
    fixed=bound().get(norm(path))
    if fixed:
        if fixed not in threads:return '','原对话不可用，请核对任务'
        try:session_file(threads[fixed].get('log'),fixed)
        except ValueError as ex:return fixed,str(ex)
        return fixed,'已核对原任务编号'
    candidates=set()
    for key,t in list(threads.items())[:100]:
        cwd=t.get('cwd')
        if cwd and norm(path).startswith(norm(comparable(cwd)/'outputs')+'\\'):candidates.add(key)
        if final_link(t.get('log'),path,key):candidates.add(key)
        if len(candidates)>1:return '','多个对话匹配，请选择'
    return (candidates.pop(),'按文档路径匹配') if candidates else ('','请首次关联原对话')
def make(job,chosen,tid):
    if not chosen:raise ValueError('请至少选择一处批注或修订。')
    batch=datetime.now().strftime('%Y%m%d-%H%M%S-')+uuid.uuid4().hex[:8]
    folder=ROOT/'批次'/batch
    j=dict(job,batch=batch,thread=str(uuid.UUID(tid)),chosen=chosen,scope_version=2)
    save(folder/'snapshot.json',j)
    selected=[{k:v for k,v in x.items() if k!='key'} for x in j['items'] if x['key'] in chosen]
    for n in selected:n['id']=('C' if n['kind']=='批注' else 'R')+str(n['index'])
    save(folder/'selected.json',selected)
    (folder/'body.jsonl').write_text(''.join(json.dumps(dict(p=x['p'],text=x['text']),ensure_ascii=False)+'\n' for x in j['rows']),encoding='utf8')
    bind(j['path'],j['thread'])
    return folder
def jobs(path):
    for f in sorted((ROOT/'批次').glob('*/snapshot.json'),reverse=True):
        try:
            j=load(f)
            if norm(path)==norm(j['path']): yield f.parent,j
        except Exception:continue

