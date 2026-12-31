import tkinter as tk
from tkinter import ttk,messagebox,filedialog
try:
    import bridge
    from bridge import *
except (OSError,ValueError) as ex:
    if __name__!='__main__':raise
    messagebox.showerror('Word 审阅 · 路径配置',str(ex))
    raise SystemExit(1)
import threading,queue,sys,re
import tkinter.font as tkfont
import automatic as au
from automatic import Watch,PERIOD,active_entries,accept_review,skip_review,safe_ranges,check_document,ensure_saved
import citation_audit,citation_fields
BG='#f4f7fa'; INK='#162e46'; SOFT='#526b80'; TEAL='#006e64'; LIGHT='#ddf3ee'
FONT='KaiTi'
LATIN_FONT='Times New Roman'

def compact_text(value,limit):
    """Keep single-line labels readable while the full value remains available."""
    value=str(value or '').replace('\r',' ').replace('\n',' ')
    if len(value)<=limit:return value
    if limit<=1:return '…'
    return value[:limit-1]+'…'

def mixed_insert(widget,text,index='end'):
    cursor='end-1c' if index=='end' else index
    for part in re.split(r'([\x00-\x7f]+)',str(text)):
        if part:
            tk.Text.insert(widget,cursor,part,('latin',) if all(ord(c)<128 for c in part) else ())
            cursor=widget.index(f'{cursor}+{len(part)}c')
    return cursor

class MixedLabel(tk.Text):
    def __init__(self,master,text='',bg='white',fg='#000000',font=FONT,size=10,bold=False,
                 anchor='w',justify='left',wraplength=None,**kw):
        self._family=font
        self._size=size+1
        self._weight='bold' if bold else 'normal'
        self._auto_width=True
        wrap_mode=kw.pop('wrap','word')
        super().__init__(master,bg=bg,fg=fg,font=(font,self._size,self._weight),height=1,width=1,
                         wrap=wrap_mode,relief='flat',borderwidth=0,highlightthickness=0,
                         padx=0,pady=0,cursor='arrow',takefocus=0,**kw)
        self._base_font=tkfont.Font(root=self,family=font,size=self._size,weight=self._weight)
        self._latin_font=tkfont.Font(root=self,family=LATIN_FONT,size=self._size,weight=self._weight)
        self.tag_configure('latin',font=self._latin_font)
        self.tag_configure('align',justify=justify)
        if wraplength:self.configure(wraplength=wraplength)
        self.set_text(text)
        self.configure(state='disabled')
    def set_text(self,value):
        self.configure(state='normal')
        self.delete('1.0','end')
        mixed_insert(self,value)
        if self._auto_width:
            width=self._base_font.measure('0') or self._size
            pixels=sum((self._latin_font if all(ord(c)<128 for c in part) else self._base_font).measure(part)
                       for part in re.split(r'([\x00-\x7f]+)',str(value)) if part)
            super().configure(width=max(1,round(pixels/width)+1))
        self.configure(state='disabled')
    def configure(self,cnf=None,**kw):
        if isinstance(cnf,dict):kw={**cnf,**kw};cnf=None
        value=kw.pop('text',None)
        wrap=kw.pop('wraplength',None)
        kw.pop('anchor',None)
        justify=kw.pop('justify',None)
        if 'width' in kw:self._auto_width=False
        if wrap is not None and wrap>0:
            self._auto_width=False
            kw['width']=max(1,round(wrap/max(1,self._base_font.measure('0'))))
        if justify is not None:self.tag_configure('align',justify=justify)
        result=super().configure(cnf,**kw)
        if value is not None:self.set_text(value)
        return result
    config=configure

class MixedList(tk.Text):
    def __init__(self,master,**kw):
        super().__init__(master,wrap='none',relief='flat',borderwidth=0,highlightthickness=0,
                         padx=0,pady=2,spacing1=2,cursor='arrow',takefocus=0,**kw)
        self._selection=None
        self._latin=tkfont.Font(root=self,family=LATIN_FONT,size=11)
        self.tag_configure('latin',font=self._latin)
        self.tag_configure('selected',background=LIGHT,foreground=TEAL)
    def insert(self,index,chars,*tags):
        start='1.0' if index in (0,'0') else 'end-1c'
        cursor=mixed_insert(self,chars,start)
        tk.Text.insert(self,cursor,'\n')
    def delete(self,first,last=None):
        if isinstance(first,int):
            first=f'{first+1}.0'
            if last=='end':last='end'
            elif isinstance(last,int):last=f'{last+1}.0'
        tk.Text.delete(self,first,last) if last is not None else tk.Text.delete(self,first)
        self._selection=None
    def line_at(self,event):
        try:return int(self.index(f'@{event.x},{event.y}').split('.')[0])-1
        except Exception:return None
    def curselection(self):return (self._selection,) if self._selection is not None else ()
    def selection_set(self,index):
        self.tag_remove('selected','1.0','end')
        self._selection=int(index)
        self.tag_add('selected',f'{index+1}.0',f'{index+1}.end')

class MixedCombo(tk.Frame):
    def __init__(self,master,state='readonly',width=24,**kw):
        super().__init__(master,bg='white',bd=0,highlightthickness=0)
        self._combo=ttk.Combobox(self,state=state,width=width,font=(FONT,11),**kw)
        self._combo.pack(fill='both',expand=True)
        self._display=MixedLabel(self,text='',bg='white',fg=INK,font=FONT,size=10,wrap='none')
        self._display.place(x=4,y=3,relwidth=.82,relheight=.8)
        self._display.bind('<Button-1>',self._open)
        self._combo.bind('<Button-1>',self._open)
        self._combo.bind('<<ComboboxSelected>>',self._changed)
        self._callbacks=[]
    def _open(self,event=None):
        if self._combo.cget('state')=='disabled':return 'break'
        values=list(self._combo.cget('values'))
        if not values:return 'break'
        popup=tk.Toplevel(self)
        popup.overrideredirect(True);popup.attributes('-topmost',True)
        x=self.winfo_rootx(); y=self.winfo_rooty()+self.winfo_height()
        height=min(8,len(values))*27+4; width=max(240,self.winfo_width())
        if y+height>self.winfo_screenheight():y=max(0,self.winfo_rooty()-height)
        popup.geometry(f'{width}x{height}+{x}+{y}')
        shell=tk.Frame(popup,bg='white',bd=1,relief='solid');shell.pack(fill='both',expand=True)
        rows=MixedList(shell,bg='white',fg=INK,font=(FONT,11),height=min(8,len(values)))
        scroll=ttk.Scrollbar(shell,command=rows.yview);scroll.pack(side='right',fill='y')
        rows.configure(yscrollcommand=scroll.set);rows.pack(side='left',fill='both',expand=True)
        for value in values:rows.insert('end',value)
        idx=self._combo.current()
        if idx>=0:rows.selection_set(idx)
        def choose(e):
            n=rows.line_at(e)
            if n is not None and 0<=n<len(values):
                self.current(n);self.event_generate('<<ComboboxSelected>>')
                popup.destroy();self._combo.focus_set()
        rows.bind('<ButtonRelease-1>',choose)
        popup.bind('<Escape>',lambda e:popup.destroy())
        popup.bind('<FocusOut>',lambda e:popup.destroy())
        rows.focus_set()
        return 'break'
    def _changed(self,event=None):
        self._display.set_text(self._combo.get())
        self.event_generate('<<ComboboxSelected>>')
    def bind(self,sequence=None,func=None,add=None):
        return super().bind(sequence,func,add)
    def configure(self,cnf=None,**kw):
        if isinstance(cnf,dict):kw={**cnf,**kw};cnf=None
        if 'values' in kw:
            vals=kw.pop('values');self._combo.configure(values=vals)
            if self._combo.get() not in vals:self._display.set_text(self._combo.get())
        if 'state' in kw:self._combo.configure(state=kw.pop('state'))
        if 'width' in kw:self._combo.configure(width=kw.pop('width'))
        if kw:return self._combo.configure(cnf,**kw)
        return None
    config=configure
    def set(self,value):
        self._combo.set(value);self._display.set_text(value)
    def current(self,index=None):
        if index is None:return self._combo.current()
        result=self._combo.current(index);self._display.set_text(self._combo.get());return result

def flat(s):return ' '.join(s.split())
class Review:
    def __init__(self,w):
        clear_citation_enabled()
        self.loading=self.installing=self.setup_shown=False
        self.setup_panel=self.render_setup=None
        self.environment=('','正在检测…')
        self.w=w; w.title('Word 审阅 v1.6.0   ·   Word / WPS')
        icon=Path(getattr(sys,'_MEIPASS',Path(__file__).resolve().parent))/'Word 审阅.ico'
        if icon.is_file():w.iconbitmap(default=str(icon))
        w.tk.call('tk','scaling',min(1.55,w.winfo_fpixels('1i')/72))
        width=510 if w.winfo_fpixels('1i')<104 else 565
        height=min(w.winfo_screenheight()-90,833)
        w.geometry(f'{width}x{height}+{max(0,w.winfo_screenwidth()-width-22)}+24');w.minsize(480,min(650,height))
        w.configure(bg=BG);w.attributes('-topmost',True)
        w.option_add('*Font',(FONT,11));w.option_add('*TCombobox*Listbox.font',(FONT,11))
        ttk.Style(w).configure('TCombobox',font=(FONT,11))
        self.pipe=queue.Queue();self.busy=False;self.handle=0;self.app='';self.path='';self.threads={};self.tids=[];self.snap=None;self.folders=[];self.stage='';self.check=[];self.entries=[];self.desc=[];self.labels=[];self.closing=False
        self.watch=None;self.seen=set();self.follow=True;self.version=0;self.reply=None;self.count_busy=False;self.count_last=0;self.link_checks={};self.citation_pending=None;self.citation_retry_at=0
        head=self.row(INK,0)
        self.label(head,'Word 审阅   /   自动处理  v1.6.0',15,'white',True).pack(side='left',padx=16,pady=10)
        self.pin=tk.BooleanVar(value=True)
        tk.Checkbutton(head,text='置顶',variable=self.pin,command=lambda:w.attributes('-topmost',self.pin.get()),bg=INK,fg='white',activebackground=INK,activeforeground='white',selectcolor=INK).pack(side='right',padx=12)
        bar=self.row()
        self.doc=self.label(bar,'请点一下正在编辑的文档',11,INK,True);self.doc.configure(width=25);self.doc.pack(side='left',fill='x',expand=True)
        self.button(bar,'识别',self.identify).pack(side='right')
        self.location=self.label(self.row(),'等待 Word 或 WPS 文字窗口',9);self.location.pack(fill='x')
        r=self.row()
        self.task=self.label(r,'原对话  ·  正在读取任务',9,TEAL,True);self.task.config(width=15);self.task.pack(side='left',fill='x',expand=True)
        self.button(r,'刷新任务',self.refresh).pack(side='right')
        self.button(r,'环境设置',self.settings).pack(side='right',padx=5)
        self.combo=MixedCombo(self.row(),state='readonly',width=35);self.combo.pack(fill='x',ipady=3)
        self.combo.bind('<<ComboboxSelected>>',self.pick)
        r=self.row(LIGHT)
        self.auto_button=self.button(r,'开启自动审阅',self.auto_switch,True)
        self.auto_button.pack(side='left',padx=5,pady=5)
        self.once=self.button(r,'立即检查',self.check_now)
        self.once.pack(side='right',padx=5)
        self.auto_info=self.label(r,'每 5 分钟  ·  原位保存',9,TEAL,True)
        self.auto_info.pack(side='left',padx=4)
        r=self.row()
        self.auto_line=self.label(r,'点击开启后立即运行，无需再次确认。仅处理绑定文档的未解决批注',9,SOFT)
        self.auto_line.configure(justify='left',wraplength=315,anchor='w')
        self.auto_line.pack(side='left',fill='x',expand=True)
        self.citation_var=tk.BooleanVar(value=False)
        self.citation_check=tk.Checkbutton(
            r,text='启动引用联动',variable=self.citation_var,
            command=self.toggle_citation_policy,bg=LIGHT,fg=TEAL,
            activebackground=LIGHT,activeforeground=TEAL,selectcolor='white',
            disabledforeground=TEAL,
            relief='flat',bd=0,cursor='hand2',font=(FONT,9))
        self.citation_check.pack(side='right',padx=(4,0))
        self._setting_citation=False
        stats_row=self.row(LIGHT)
        self.citation_stats=self.label(stats_row,'参考文献：未识别  ·  已完成交叉引用：未统计',9,TEAL,True)
        self.citation_stats.pack(side='left',padx=5,fill='x',expand=True)

        r=self.row()
        self.read_btn=self.button(r,'可选 · 逐条预览',self.collect);self.read_btn.pack(side='left')
        self.history=MixedCombo(r,state='readonly',width=21);self.history.pack(side='right',fill='x',expand=True,padx=(8,0),ipady=3)
        self.pending=[]
        self.pending_box=MixedCombo(r,state='readonly',width=18)
        self.pending_box.bind('<<ComboboxSelected>>',self.preview_pending)
        self.accept_btn=self.button(r,'接受',self.accept_pending,True)
        self.accept_btn.config(padx=13)
        self.skip_btn=self.button(r,'跳过',self.skip_pending)
        self.history.bind('<<ComboboxSelected>>',self.openjob)
        r=self.row()
        self.title=self.label(r,'本次意见',10,INK,True);self.title.pack(side='left')
        self.clear_btn=self.button(r,'清空选择',lambda:self.toggle_all(False))
        self.all_btn=self.button(r,'全选',lambda:self.toggle_all(True))
        box=self.row('white',16,True)
        self.list=MixedList(box,bg='white',fg=INK,font=(FONT,11),height=3)
        sc=ttk.Scrollbar(box,command=self.list.yview);sc.pack(side='right',fill='y')
        self.list.config(yscrollcommand=sc.set);self.list.pack(fill='both',expand=True,padx=4,pady=5)
        self.list.bind('<ButtonRelease-1>',self.click);self.list.bind('<space>',self.click)
        
        self.view=tk.Text(self.row(),height=5,width=38,bg='white',fg=INK,relief='flat',wrap='char',padx=10,pady=7,font=(FONT,11),spacing2=2)
        vs=ttk.Scrollbar(self.view.master,command=self.view.yview);vs.pack(side='right',fill='y')
        self.view.config(yscrollcommand=vs.set);self.view.pack(fill='both',expand=True)
        self.show('在 Word 或 WPS 中打开本地文档，再确认要接续的原对话。')
        self.status=self.label(self.row(),'请先确认原文件和对话，自动模式默认关闭。',9,TEAL);self.status.configure(wraplength=440,height=2,justify='left');self.status.pack(fill='x')
        r=self.row()
        self.main=self.button(r,'发送选中意见并预览',self.action,True)
        self.secondary=self.button(r,'核对说明',lambda:self.action(False))
        self.button(r,'记录',self.records).pack(side='right')
        self.footer=self.label(r,'直接保存原文件  ·  保留修订和恢复备份',9)
        self.mode('')
        self.refresh();self.tick();self.w.after(700,self.autodetect)
        w.protocol('WM_DELETE_WINDOW',self.close)
    def lock_auto(self,on):
        self.auto_button.config(text='停止自动审阅' if on else '开启自动审阅',bg='#91432f' if on else TEAL)
        self.combo.config(state='disabled' if on else 'readonly')
        self.history.config(state='disabled' if on else 'readonly')
        for btn in [self.read_btn,self.main,self.secondary]:
            btn.config(state='disabled' if on else 'normal')
        if not on:self.auto_info.config(text='每 5 分钟  ·  原位保存')
        if on and not self.watch.once:
            self.read_btn.pack_forget();self.history.pack_forget()
            self.accept_btn.pack(side='right',padx=(8,0))
            self.skip_btn.pack(side='right',padx=(5,0))
            self.pending_box.pack(side='left',fill='x',expand=True,ipady=4)
        else:
            self.pending=[];self.pending_box.pack_forget();self.accept_btn.pack_forget();self.skip_btn.pack_forget()
            self.read_btn.pack(side='left')
            self.history.pack(side='right',fill='x',expand=True,padx=(8,0),ipady=3)
        self.update_citation_button()
    def active_pending(self):
        n=self.pending_box.current()
        return self.pending[n] if 0<=n<len(self.pending) else None
    def refresh_citation_counts(self, force=False):
        if not self.path or self.busy or self.count_busy:
            return
        now=time.monotonic()
        if not force and now-self.count_last < 3:
            return
        self.count_last=now;self.count_busy=True
        path=self.path;app=self.app;handle=self.handle
        def work():
            d=watched_document(app,handle,path)
            check_document(d,path)
            counts=citation_fields.status_counts(d)
            signature=digest(d.Content.Text or '') if d.Saved else None
            return counts,signature
        def finish(result):
            self.count_busy=False
            if self.path!=path:return
            (total,done,slots),signature=result
            if total is None:
                self.citation_stats.set_text('参考文献：未识别  ·  已完成交叉引用：0')
            else:
                self.citation_stats.set_text(
                    f'参考文献：{total} 条  ·  已完成交叉引用：{done}/{slots}' + ('  ·  有未对应引文' if done < slots else ''))
            tid=(self.watch.thread['id'] if self.watch else
                 self.tids[self.combo.current()] if self.combo.current()>=0 else '')
            if (signature and tid in self.threads and not self.busy and
                    not (self.watch and self.watch.running) and citation_enabled(path,tid)):
                cache=citation_audit.cache_path(path,self.threads[tid])
                if cache.exists() and signature!=load(cache)['signature']:
                    key=(path,tid)
                    if self.link_checks.get(key)!=signature:
                        self.link_checks[key]=signature
                        self.run_citation_audit(tid)
                else:self.link_checks.pop((path,tid),None)
        def failed(_ex):
            self.count_busy=False
            if self.path==path:
                self.citation_stats.set_text('参考文献：待核对  ·  已完成交叉引用：待统计')
        self.run(work,finish,failed)

    def update_citation_button(self):
        tid=(self.watch.thread['id'] if self.watch else
             self.tids[self.combo.current()] if self.combo.current()>=0 else '')
        enabled=bool(self.path and tid and citation_enabled(self.path,tid))
        self._setting_citation=True
        try:self.citation_var.set(enabled)
        finally:self._setting_citation=False
        ready=bool(self.path and tid and not self.busy and
                   not (self.watch and (self.watch.running or self.watch.writing)))
        self.citation_check.config(state='normal' if ready else 'disabled')
        self.citation_check.config(fg=TEAL if enabled else INK)
        self.refresh_citation_counts()
    def toggle_citation_policy(self):
        if self._setting_citation:return
        tid=(self.watch.thread['id'] if self.watch else
             self.tids[self.combo.current()] if self.combo.current()>=0 else '')
        if not self.path or not tid or tid not in self.threads:
            self.update_citation_button();self.msg('请先识别文档并选择对应的原对话。');return
        enabled=citation_enabled(self.path,tid)
        if enabled and not self.citation_var.get():
            set_citation_enabled(self.path,tid,False)
            if self.watch:self.watch.citation_policy=False
            self.auto_line.config(text='引用联动已关闭；后续修改不再自动核对引文与文末条目。')
            self.msg('已关闭本次运行的引用联动。')
            self.update_citation_button();return
        if not enabled and self.citation_var.get():
            self.citation_pending=(self.path,tid)
            self.run_citation_audit(tid)
    def run_citation_audit(self,tid):
        if self.busy or self.loading:return
        if not self.path:
            self.msg('请先识别文档并选择对应的原对话。');self.citation_var.set(False);return
        if self.watch and (self.watch.running or self.watch.writing):
            self.msg('当前审阅正在处理，请等本轮结束后再启动引用联动。');self.citation_var.set(False);return
        if not tid or tid not in self.threads:
            self.msg('请先选择或刷新与当前文档绑定的原对话。');self.citation_var.set(False);return
        thread=self.threads[tid];path=self.path;task=self.watch
        self.busy=True;self.update_citation_button();self.citation_var.set(True)
        self.auto_line.config(text='正在核对引用和文献，按正文首次出现顺序从 [1] 编号…')
        self.msg('正在执行引用核对，完成后会直接写入原生交叉引用字段。')
        def work():
            app=self.app;handle=self.handle
            d=watched_document(app,handle,path) if task else active(app,handle)
            confirm(d,path);ensure_saved(d,path)
            snap=snapshot(d)
            if citation_audit.unchanged(d,snap,thread):
                return None
            recovered=citation_audit.recover_plan(snap,thread)
            if recovered:
                folder,plan=recovered
                if plan.get('unresolved') or plan.get('corrections'):
                    raise ValueError('已恢复原对话回复，但其中有待核实内容，未重复提交。请先查看该批次。')
                correction_info=dict(corrections_applied=0,correction_backups=[])
            else:
                folder=ROOT/'引用批次'/(datetime.now().strftime('%Y%m%d-%H%M%S-')+uuid.uuid4().hex[:8])
                save(folder/'snapshot.json',dict(path=path,thread=tid,signature=snap['signature'],rows=snap['rows'],items=snap['items']))
                plan=None
            provider=lambda: (watched_document(app,handle,path) if task else active(app,handle))
            if plan is None:
                snap,plan,correction_info=citation_audit.audit_and_correct(
                    snap,thread,folder,provider,task.cancel if task else None)
            if task:task.check()
            current=provider()
            confirm(current,path)
            applied=citation_fields.apply_fields(current,snap,plan,folder,task.cancel if task else None)
            citation_audit.remember(current,thread)
            applied.update(correction_info)
            save(folder/'应用记录.json',dict(stage='citation-fields-saved',**applied,time=datetime.now().isoformat(timespec='seconds')))
            return plan,applied,folder
        def finish(result):
            self.busy=False
            if result is None:
                set_citation_enabled(path,tid,True)
                if task and task is self.watch:task.citation_policy=True
                self.update_citation_button()
                self.auto_line.config(text='已保存，引用与文献未变。')
                self.msg('引用基线未变化，已直接复用已完成结果，未重新提交全文。')
                return
            plan,applied,folder=result
            self.citation_pending=None
            self.citation_retry_at=0
            set_citation_enabled(path,tid,True)
            if task and task is self.watch:task.citation_policy=True
            self.update_citation_button()
            added=applied['fields_added'];updated=applied['fields_updated'];unresolved=applied.get('unresolved',[])
            summary=f'已创建 {added} 个交叉引用字段，更新 {updated} 个已有字段，添加 {applied["bookmarks_added"]} 个文末编号书签。'
            if applied.get('moved'):summary=f'已从 [1] 编号，重排 {applied["moved"]} 条文献。'+summary
            if applied.get('unused'):summary+=' 未引用条目保留在末尾，编号 '+str(applied['unused'])
            if applied.get('corrections_applied'):
                summary=f'已按原对话确定修正 {applied["corrections_applied"]} 处引用内容。'+summary
            if not added and not updated:summary='已完成全文检查，没有发现可安全转换的正文数字引文。'
            self.auto_line.config(text=summary+' 后续审阅将继续附带引用核对要求。')
            details='全文核对\n'+plan.get('review','')+'\n\n执行结果\n'+summary
            if unresolved:details+='\n\n待核实\n'+'\n'.join('• '+citation_fields.unresolved_text(x) for x in unresolved)
            details+='\n\n备份\n'+applied.get('backup','无字段变更，无需备份')
            self.show(details)
            self.refresh_citation_counts(True)
            self.msg(summary)
            self.activity('引用联动完成：'+summary)
        def failed(ex):
            self.busy=False;self.citation_var.set(False);set_citation_enabled(path,tid,False)
            if task:task.citation_policy=False
            if isinstance(ex,au.Deferred):
                self.citation_pending=(path,tid)
                self.citation_retry_at=time.monotonic()+12
                self.citation_var.set(True)
                self.citation_check.config(state='normal')
                detail=str(ex) or '原对话暂时忙'
                self.msg(detail[:140])
                self.auto_line.config(text='原对话暂时忙，引用联动已排队，将在空闲后自动重试。')
            else:
                self.citation_pending=None;self.citation_retry_at=0
                self.update_citation_button();self.error(ex)
                self.auto_line.config(text='引用联动未完成。'+(str(ex)[:90] if str(ex) else '请处理错误后重新勾选。'))
            self.refresh_citation_counts(True)
        self.run(work,finish,failed)
    def pending_controls(self):
        task=self.watch
        free=task and not task.running and not self.busy and not task.cancel.is_set()
        entry=self.active_pending()
        self.pending_box.config(state='readonly' if free and self.pending else 'disabled')
        self.skip_btn.config(state='normal' if free and entry else 'disabled')
        self.accept_btn.config(state='normal' if free and entry and safe_ranges(entry[1],entry[2]) else 'disabled')
    def refresh_pending(self):
        if not self.watch or self.watch.once:return
        before=self.active_pending()
        self.pending=active_entries(self.watch)
        self.pending.sort(key=lambda entry:not safe_ranges(entry[1],entry[2]))
        labels=[]
        for i,(f,j,r) in enumerate(self.pending,1):
            ps=sorted(set(e['p'] for e in r['edits']))
            if not ps:ps=sorted({n['p'] for n in j['items'] if n['key'] in j['chosen']})
            where='第'+'、'.join(map(str,ps[:3]))+'段'
            if any(block(e) for e in r['edits']):
                where=edit_label(next(e for e in r['edits'] if block(e)))
            count=f"{len(r['edits'])} 处" if r['edits'] else '仅说明'
            labels.append(f"待确认 {i}/{len(self.pending)}  ·  {where}  ·  {count}  ·  {f.name[9:11]}:{f.name[11:13]}:{f.name[13:15]}")
        self.pending_box.config(values=labels)
        if self.pending:
            self.pending_box.current(self.pending.index(before) if before in self.pending and not safe_ranges(*self.pending[0][1:]) else 0)
            self.preview_pending()
        else:
            self.pending_box.set('暂无待确认建议')
            self.pending_controls()
    def preview_pending(self,event=None):
        self.pending_controls()
        entry=self.active_pending()
        if not entry:return
        f,j,r=entry
        self.show(self.pending_text(j,r))
        self.msg('点「接受」核对并保存，或「跳过」保留批注。完成后重读下一条。' if safe_ranges(j,r)
                 else '本批没有可直接写入的改文，请查看全文核对说明。')
    def pending_text(self,j,r):
        text='全文核对\n'+r['review']
        if any(linked(j,e) for e in r['edits']):
            anchors='、'.join(str(i['p']) for i in j['items'] if i['key'] in j['chosen'])
            edits='，'.join(dict.fromkeys(edit_label(e) for e in r['edits']))
            text=f'跨段修改  ·  意见在第{anchors}段\n实际修改  {edits}\n\n'+text
        for i,e in enumerate(r['edits'],1):
            text+=f"\n\n{i}  ·  {edit_label(e)}\n原文\n{e['old']}\n\n改为\n{e['new']}\n\n理由\n{e['why']}"
        return text
    def skip_pending(self):
        task=self.watch;entry=self.active_pending()
        if self.busy or not task or task.running or not entry:return
        self.busy=True;self.pending_controls()
        try:
            if not self.confirm_run('跳过本条','此条不写入，原批注保持未解决。将重新读取全文，继续下一条。修改原批注可再次提交。'):return
            skip_review(task,entry)
            self.refresh_pending()
            if not self.pending:self.show('本条已跳过，保留原批注。')
            self.msg('已跳过，将重读全文。')
        except Exception as ex:self.error(ex)
        finally:self.busy=False;self.pending_controls()
    def accept_pending(self):
        task=self.watch
        entry=self.active_pending()
        if self.busy or not task or task.running or task.cancel.is_set() or not entry:return
        f,j,r=entry
        if not safe_ranges(j,r):return
        self.busy=True;self.pending_controls()
        waiting={issue(n) for n in j['items'] if n['kind']=='批注' and n['key'] in j['chosen']}-set(r['complete'])
        note=('仍有待确认事项，保留对应批注。' if waiting else '全部落实的批注将标记为已解决。')
        body=(f"文件  {j['path']}\n对话  {task.thread['name']}\n\n"
              f"将以修订方式写入本批 {len(r['edits'])} 处修改并保存原件，包括当前未保存的编辑。{note}"
              "不接受或拒绝文档中已有的修订。\n\n"+self.pending_text(j,r))
        try:
            ok=self.confirm_run('接受并保存',body)
        except Exception:
            self.busy=False;self.pending_controls();raise
        if not ok or self.watch is not task:
            self.busy=False;self.pending_controls();self.msg('已取消，未写入。');return
        task.writing=True
        self.msg('正在核对批注和原文，请稍候…')
        def work():
            try:return accept_review(task,entry),False
            except Exception as ex:
                return '接受未完成。'+str(ex)[:125],(f/'应用记录.json').exists() or any(f.glob('回写前-*'))
        def finish(result):
            report,uncertain=result
            task.writing=False;self.busy=False
            if self.watch is not task:return
            if uncertain:
                self.fail(ValueError(report+' 请检查原文与备份。'));return
            if (f/'应用记录.json').exists():
                task.live_keys=set();task.next=time.monotonic()+2
            elif '变化' in report:task.next=time.monotonic()+2
            self.history_list();self.refresh_pending()
            if not self.pending:self.show(report)
            self.activity(report);self.msg(report)
            self.auto_line.config(text=report[:72])
            self.refresh_citation_counts(True)
        self.run(work,finish)
    def check_now(self):
        if self.busy:return
        if self.watch:
            if not self.watch.running:self.watch.next=0
            else:self.msg('本轮正在处理，不会重复发送。')
        else:self.auto_switch(once=True)
    def confirm_run(self,title,body):
        panel=tk.Frame(self.w,bg=BG,takefocus=1)
        panel.place(x=0,y=0,relwidth=1,relheight=1)
        panel.lift()
        self.label(panel,title,15,INK,True).pack(fill='x',padx=22,pady=(26,14))
        row=tk.Frame(panel,bg=BG);row.pack(side='bottom',fill='x',padx=22,pady=24)
        result=tk.BooleanVar(value=False)
        def finish(ok):
            result.set(ok);panel.destroy()
        self.button(row,'取消',lambda:finish(False)).pack(side='right',padx=(10,0))
        self.button(row,'确认'+title,lambda:finish(True),True).pack(side='left',expand=True,fill='x')
        info=tk.Text(panel,bg='white',fg=INK,wrap='char',font=(FONT,12),relief='flat',spacing2=5,padx=15,pady=16,width=24,height=8)
        bar=ttk.Scrollbar(panel,command=info.yview);bar.pack(side='right',fill='y',padx=(0,20))
        info.config(yscrollcommand=bar.set);info.tag_configure('latin',font=tkfont.Font(root=info,family=LATIN_FONT,size=12));mixed_insert(info,body);info.config(state='disabled')
        info.pack(side='left',expand=True,fill='both',padx=(20,0))
        panel.bind('<Escape>',lambda _:finish(False))
        panel.focus_set()
        self.w.wait_window(panel)
        return result.get()
    def auto_switch(self,once=False,selection=None):
        if self.busy or self.loading:return
        task=self.watch
        if task:
            if task.writing:self.msg('正在核对并保存，请在写入结束后停止。');return
            task.cancel.set()
            self.auto_line.config(text='正在停止。已发送的请求可能仍会出现在原对话。')
            if not task.running:
                self.watch=None;self.lock_auto(False);self.auto_line.config(text='已停止自动审阅');self.task.config(text='原对话  ·  已记住此文档')
            return
        if self.busy or not self.path or self.combo.current()<0:
            self.msg('请先识别文档，并选择对应的原对话。');return
        tid=self.tids[self.combo.current()]
        thread=self.threads[tid]
        try:session_file(thread.get('log'),tid)
        except ValueError as ex:
            self.auto_line.config(text=str(ex));return
        if selection and len(selection)!=1:self.msg('请每次只选择一条意见，避免后续改文过期。');return
        op='逐条预览' if selection else ('单次自动审阅' if once else '每 5 分钟自动审阅')
        before=(self.path,self.version,tid)
        if self.combo.current()<0 or before!=(self.path,self.version,self.tids[self.combo.current()]):
            self.msg('绑定已变，请重新识别文档并选择原对话。');return
        task=Watch(self.app,self.handle,self.path,thread)
        task.doc()
        if selection:
            task.selection=selection;task.signature=self.snap['signature']
        bind(self.path,tid)
        self.version+=1
        task.once=once;self.watch=task;self.lock_auto(True)
        self.task.config(text='原对话  ·  已锁定此任务')
        self.mode('');self.populate([],[],[])
        self.auto_line.config(text='正在准备原对话，请继续在文档里批注。')
        self.activity('已开启'+op+'，可以继续批注。')
        self.show('只生成建议，等待你选中后再应用。' if selection else '无需切回对话。可以继续在其他位置批注。收到回复后，会在空闲时重新核对并保存原件。')
        self.msg('已开启'+op+'。请保持目标文档打开。')
        self.refresh_pending()
        self.auto_tick()
    def auto_tick(self):
        task=self.watch
        if not task or self.busy:return
        if task.due_now():
            task.launch();self.pending_controls()
            self.auto_line.config(text='正在检查批注…');self.activity('正在读取当前文档')
            task.last_note=''
            def finish(report):
                task.running=False
                if self.watch is not task:return
                self.history_list()
                self.seen={str(f) for f in self.folders if (f/'reply.json').exists()}
                self.auto_line.config(text=time.strftime('%H:%M')+'  '+report[:72])
                if task.folder and (task.folder/'reply.json').exists():
                    self.show(report+'\n\n全文核对\n'+load(task.folder/'reply.json')['review'])
                if task.submitted:self.activity('原对话已回复 %d 条意见'%task.submitted)
                self.activity(report);self.msg(report[:82])
                if not task.once and not task.cancel.is_set():self.refresh_pending()
                if task.once or task.cancel.is_set():
                    self.watch=None;self.lock_auto(False)
                    self.task.config(text='原对话  ·  已核对原任务编号')
                    if task.selection and task.folder in self.folders and (task.folder/'reply.json').exists():
                        self.history.current(self.folders.index(task.folder));self.openjob()
            self.run(task.cycle,finish)
        if task.running:
            self.auto_info.config(text='单次检查中' if task.once else '自动审阅中')
            self.auto_line.config(text=task.note if not task.cancel.is_set() else '正在停止…')
            if task.note!=task.last_note:
                task.last_note=task.note;self.activity(task.note)
        else:
            left=max(0,int(task.next-time.monotonic()+0.99))
            self.auto_info.config(text='下次检查  %02d:%02d'%divmod(left,60))
    def autodetect(self):
        if not self.path and not self.busy:self.identify()
    def close(self):
        if self.busy:self.msg('请先完成当前操作。');return
        if self.watch:
            if self.watch.writing:self.msg('正在写回原文件，请稍后关闭。');return
            if self.watch.running:
                self.watch.cancel.set();self.msg('正在停止自动任务，结束后将关闭。');self.w.after(800,self.close);return
            self.watch.cancel.set()
        self.w.destroy()
    def row(self,color=BG,pad=16,expand=False):
        r=tk.Frame(self.w,bg=color);r.pack(fill='both' if expand else 'x',expand=expand,padx=pad,pady=(4 if pad else 0,0));return r
    def label(self,r,s,size=10,color=SOFT,b=False):
        return MixedLabel(r,text=s,anchor='w',bg=r['bg'],fg=color,font=FONT,size=size,bold=b)
    def button(self,r,s,cmd,main=False):
        return tk.Button(r,text=s,command=cmd,bg=TEAL if main else '#e4ebf1',fg='white' if main else INK,relief='flat',cursor='hand2',activebackground='#c3e6df',bd=0,padx=9,pady=5,font=(FONT,11 if main else 10,'bold' if main else 'normal'))
    def show(self,s):
        self.view.config(state='normal');self.view.delete('1.0','end');mixed_insert(self.view,s);self.view.config(state='disabled')
    def msg(self,s):self.status.config(text=s)
    def error(self,e):self.msg(str(e)[:110] if isinstance(e,ValueError) else '操作未完成，请检查编辑器和文档。'+str(e)[:75])
    def run(self,work,finish,failed=None):
        def worker():
            pythoncom.CoInitialize()
            try:self.pipe.put((finish,work()))
            except Exception as ex:self.pipe.put((failed or self.fail,ex))
            finally:pythoncom.CoUninitialize()
        threading.Thread(target=worker,daemon=True).start()
    def fail(self,e):
        if self.watch:
            self.watch.cancel.set();self.watch=None;self.lock_auto(False)
            self.auto_line.config(text='任务已暂停，请检查错误提示。')
        self.busy=False;self.error(e);self.update_citation_button()
    def tick(self):
        self.w.after(850,self.tick)
        while not self.pipe.empty():
            f,result=self.pipe.get()
            try:f(result)
            except Exception as ex:self.fail(ex)
        if self.watch:
            self.auto_tick()
            if self.watch and self.watch.running:return
        if self.busy:return
        if self.citation_pending and time.monotonic()>=self.citation_retry_at and self.path==self.citation_pending[0]:
            tid=self.citation_pending[1]
            if tid in self.threads:
                self.run_citation_audit(tid)
                return
        self.refresh_citation_counts()
        if self.watch:return
        h=gui.GetForegroundWindow()
        candidates=[(priority,hwnd,kind,cls) for priority,hwnd,kind,cls in editor_windows()
                    if hwnd==h or (not self.path and kind in ('Word','WPS'))]
        if candidates and not self.path:
            _,hwnd,kind,_=candidates[0]
            try:
                p=identity(active(kind,hwnd));self.app=kind;self.handle=hwnd
                if p!=self.path:self.changed(p)
            except Exception:
                pass
        if self.path:
            ready={str(f) for f in self.folders if (f/'reply.json').is_file()}
            if ready-self.seen:
                self.history_list()
                self.msg('收到新的审阅建议。请在批次列表中选择「可预览」，不会打断当前编辑。')
            self.seen=ready
    def identify(self):
        if self.watch:self.msg('已锁定文档，如需切换请先停止自动审阅。');return
        if self.busy:return
        try:
            for _,hwnd,name,cls in editor_windows():
                try:
                    p=identity(active(name,hwnd));self.app=name;self.handle=hwnd;self.changed(p);return
                except Exception:pass
            if self.app and self.handle:
                p=identity(active(self.app,self.handle));self.changed(p);return
            raise ValueError('未找到可连接的 Word/WPS 文档，请保持文档窗口打开后再点“识别”。')
        except Exception as e:self.error(e)
    def changed(self,p):
        self.title.config(text='本次意见');self.path=p;self.stage='';self.snap=None;self.version+=1;self.seen=set()
        self.doc.config(text=self.app+'   ·   '+(compact_text(Path(p).name,25) if p else '请先保存到本地'))
        self.location.config(text=p if len(p)<53 else p[:16]+' … '+p[-33:])
        self.combo.set('');self.history.config(values=());self.history.set('');self.folders=[];self.populate([],[],[]);self.mode('');self.update_citation_button()
        self.auto_line.config(text='确认文档与原对话后，点「开启自动审阅」即可。')
        self.citation_stats.set_text('参考文献：正在统计  ·  已完成交叉引用：正在统计')
        if p:
            self.rematch();self.history_list()
            self.seen={str(f) for f in self.folders if (f/'reply.json').is_file()}
            self.msg('尚未开启自动审阅。运行期间请保持此文档和浮窗打开。')
            self.activity('已识别当前文档，等待开启')
            if self.folders and (self.folders[0]/'应用记录.json').exists():
                rec=load(self.folders[0]/'应用记录.json')
                if rec.get('saved'):self.activity('上次已原位保存 %d 处修改，解决 %d 条批注'%(len(rec['done']),len(rec['resolved'])))
            self.show('开启后立即处理，此后每 5 分钟自动检查。\n\n在文档里发布批注，原对话会结合全文提出修改。核对通过后自动保存原件，并解决已完成的批注。')
    def activity(self,text):
        if self.stage:return
        self.list.insert(0,'  '+time.strftime('%H:%M')+'    '+flat(text)[:45])
        self.list.delete(60,'end')
        self.list.yview_moveto(0)
    def settings(self):
        if self.watch or self.busy:
            self.msg('请在审阅结束后调整环境。')
            return
        if self.setup_panel is not None and self.setup_panel.winfo_exists():
            self.setup_panel.lift()
            return
        win=self.setup_panel=tk.Toplevel(self.w)
        win.title('Word 审阅  ·  环境设置')
        win.transient(self.w)
        win.configure(bg=BG)
        win.resizable(False,False)
        win.attributes('-topmost',True)
        def line(parent,text,fg=INK,bg=BG,size=10,weight='normal'):
            lbl=tk.Label(parent,text=text,bg=bg,fg=fg,anchor='w',justify='left',
                         font=('Microsoft YaHei UI',size,weight),wraplength=462)
            lbl.pack(fill='x',padx=18,pady=3)
            return lbl
        def actions():
            frame=tk.Frame(win,bg=BG)
            frame.pack(fill='x',padx=18,pady=7)
            return frame
        def act(frame,name,fn,main=False):
            btn=self.button(frame,name,fn,main)
            btn.pack(side='left',padx=(0,7))
            return btn
        header=tk.Frame(win,bg=INK,pady=10)
        header.pack(fill='x')
        line(header,'环境设置','white',INK,14,'bold')
        line(header,'Python 运行环境已内置，使用本机的 Word 或 WPS。','white',INK)
        line(win,'Codex  ·  桌面端或命令行',TEAL,BG,11,'bold')
        cli=line(win,'正在检测…')
        account=line(win,'',SOFT)
        top=actions()
        def install():
            if self.installing:return
            self.installing=True
            primary.config(state='disabled')
            account.config(text='正在通过 Microsoft Store 安装，请稍候。')
            def done(note):
                self.installing=False
                if win.winfo_exists():
                    account.config(text=note)
                    primary.config(state='normal')
                self.refresh()
            self.run(runtime.install,done,lambda ex:done('安装未完成，请检查 Microsoft Store。'))
        def launch():
            try:
                runtime.open_codex(bridge.HOME)
                account.config(text='登录并打开原对话后，点「重新检测」。')
            except Exception as ex:account.config(text=str(ex)[:120])
        primary=act(top,'检测中',launch,True)
        primary.config(state='disabled')
        act(top,'重新检测',self.refresh)
        line(win,'本地对话目录',TEAL,BG,11,'bold')
        sessions=line(win,'')
        count=line(win,'',SOFT)
        def choose(reset=False):
            if self.busy or self.watch or self.loading or self.installing:
                count.config(text='请等检测或审阅结束后再切换。')
                return
            target=None if reset else filedialog.askdirectory(parent=win,title='选择 Codex 主目录或 sessions 文件夹',mustexist=True)
            if not reset and not target:return
            try:
                bridge.change_home(target)
                clear_citation_enabled()
                self.version+=1
                self.citation_pending=None
                self.link_checks.clear()
                self.threads={};self.tids=[];self.combo.set('');self.combo.config(values=())
                self.update_citation_button()
                sessions.config(text=str(bridge.HOME/'sessions'))
                count.config(text='正在读取对话…')
                self.refresh()
            except Exception as ex:count.config(text=str(ex)[:150])
        row=actions()
        act(row,'选择对话目录',choose)
        act(row,'恢复自动识别',lambda:choose(True))
        line(win,'审阅记录与恢复备份',TEAL,BG,11,'bold')
        line(win,str(ROOT))
        row=actions()
        act(row,'打开记录目录',lambda:os.startfile(str(ROOT)))
        self.button(row,'完成',lambda:close_panel(),True).pack(side='right')
        def render():
            if not win.winfo_exists():return
            exe,login=self.environment
            cli.config(text=exe or '未检测到 Codex，可从 Microsoft Store 安装。')
            if not self.installing:
                account.config(text=login)
                primary.config(text='打开 Codex 登录' if exe else '安装 Codex',
                               command=launch if exe else install,
                               state='disabled' if self.loading else 'normal')
            sessions.config(text=str(bridge.HOME/'sessions'))
            count.config(text='检测中…' if self.loading else
                         (f'已核对 {len(self.threads)} 个本地对话' if self.threads else '没有可核验的本地对话，请打开原对话或选择已有目录。'))
        self.render_setup=render
        def close_panel():
            self.render_setup=None
            self.setup_panel=None
            win.destroy()
        win.protocol('WM_DELETE_WINDOW',close_panel)
        render()
        win.update_idletasks()
        width=max(510,win.winfo_reqwidth())
        x=max(0,min(win.winfo_screenwidth()-width-15,self.w.winfo_x()))
        y=max(0,min(win.winfo_screenheight()-win.winfo_reqheight()-65,self.w.winfo_y()+22))
        win.geometry(f'+{x}+{y}')
        win.grab_set()

    def refresh(self):
        if self.watch or self.busy or self.loading or self.installing:return
        self.loading=True
        if self.render_setup:self.render_setup()
        self.task.config(text='原对话  ·  正在检测环境')
        def work():
            try:exe=runtime.codex_cli(refresh=True)
            except ValueError:exe=''
            login=runtime.login_state(bridge.HOME) if exe else '请安装后登录自己的账号。'
            return exe,login,catalog()
        def finish(result):
            self.loading=False
            exe,login,data=result
            self.environment=(exe,login)
            self.loaded(data)
            if not exe or not data or login.startswith('未确认'):
                self.task.config(text='原对话  ·  请检查环境设置')
                if not self.setup_shown:
                    self.setup_shown=True
                    self.settings()
            if self.render_setup:self.render_setup()
        def failed(ex):
            self.loading=False
            self.msg('环境检测未完成。'+str(ex)[:100])
            self.settings()
            if self.render_setup:self.render_setup()
        self.run(work,finish,failed)
    def loaded(self,data):
        if self.watch:return
        self.threads=data;self.tids=list(data)
        self.combo.configure(values=[f"{t['date']}  {t['name']}  · {t['id'][-6:]}" for t in data.values()])
        self.task.config(text='原对话  ·  %d 个本地任务'%len(data))
        if self.path:self.rematch()
        self.update_citation_button()
    def rematch(self):
        ver=self.version;path=self.path;threads=self.threads
        if not threads:return
        self.task.config(text='原对话  ·  正在匹配');self.combo.set('')
        def finish(res):
            if self.version!=ver or threads is not self.threads:return
            tid,hint=res;self.task.config(text='原对话  ·  '+hint)
            if tid in self.tids:
                self.combo.current(self.tids.index(tid));self.activity(hint)
            self.update_citation_button()
        self.run(lambda:match(path,threads),finish)
    def pick(self,event):
        if not self.path:return
        self.version+=1
        self.task.config(text='原对话  ·  提交后记住选择')
        self.update_citation_button()
    def history_list(self):
        old=self.history.current()
        self.folders=[f for f,j in jobs(self.path)]
        def label(f):
            if (f/'应用记录.json').exists():return '已应用'
            if (f/'自动状态.json').exists() and load(f/'自动状态.json').get('stage')=='outdated':return '批注已更新'
            if (f/'自动状态.json').exists() and load(f/'自动状态.json').get('stage')=='skipped':return '已跳过'
            if (f/'reply.json').exists():return '可预览'
            if (f/'队列记录.json').exists():return '已排队 · 待核对'
            if (f/'自动状态.json').exists():return '未完成'
            return '无回复记录'
        values=[label(f)+'  '+f.name[4:8]+' '+f.name[9:11]+':'+f.name[11:13]+':'+f.name[13:15] for f in self.folders]
        self.history.config(values=values)
        self.history.set(('有新建议  ·  选择批次' if any(i.startswith('可预览') for i in values) else '审阅批次  ·  %d'%len(values)))
    def collect(self):
        if self.busy or self.watch:return
        if not self.path:self.identify()
        if not self.path:return
        self.busy=True;self.msg('正在读取正文、批注与修订。可继续在其他位置批注。')
        app,h,p=self.app,self.handle,self.path
        def work():
            d=active(app,h);confirm(d,p);ensure_saved(d,p);return snapshot(d)
        self.run(work,self.collected)
    def collected(self,j):
        self.busy=False;self.snap=j;self.mode('input');self.history_list()
        used={k for f,b in jobs(self.path) if (f/'reply.json').exists() and not (f/'应用记录.json').exists() for k in b['chosen']}
        self.entries=[x for x in j['items'] if not x['resolved']]
        labels=[];desc=[];check=[]
        for n in self.entries:
            tag='已有建议 · ' if n['key'] in used else ''
            labels.append(f"{issue(n)}  第{n['p']}段   {tag}"+flat(n['note']+'  '+n['scope'])[:45])
            desc.append(f"{n['kind']}  ·  {issue(n)}  ·  第{n['p']}段\n{n['note']}\n\n选中内容\n{n['scope'] or '插入点'}\n\n所在段落\n"+j['rows'][n['p']-1]['text'])
            check.append(False)
        self.populate(labels,desc,[False]*len(labels));self.title.config(text='本次意见  ·  %d'%len(labels))
        self.msg('每次勾选一条意见。希望直接修改时，点上方「开启自动审阅」。' if labels else '未读到正文中待解决的批注或修订。请先发布批注再重读。')
    def mode(self,m):
        self.stage=m
        self.title.config(text='本次意见' if m else '处理进度')
        for w in (self.main,self.secondary,self.clear_btn,self.all_btn,self.footer):w.pack_forget()
        if m in ('input','preview'):
            self.main.config(text='应用勾选的修订' if m=='preview' else '发送选中意见并预览')
            self.main.pack(side='left',fill='x',expand=True,pady=4)
            if m=='preview':self.secondary.pack(side='left',padx=6)
            self.clear_btn.pack(side='right')
            if m=='preview':self.all_btn.pack(side='right',padx=4)
        else:self.footer.pack(side='left',pady=8)
    def populate(self,labels,desc,check):
        self.labels=labels;self.desc=desc;self.check=check;self.draw()
        self.show(desc[0] if desc else '')
    def draw(self):
        pos=self.list.yview()[0];self.list.delete(0,'end')
        for s,v in zip(self.labels,self.check):self.list.insert('end',('☑  ' if v else '☐  ')+s)
        self.list.yview_moveto(pos)
    def toggle_all(self,v):self.check=[v]*len(self.check);self.draw()
    def click(self,event):
        row=self.list.line_at(event);idx=(row,) if row is not None and row>=0 else ()
        if not idx or not self.stage:return
        k=idx[0];v=not self.check[k]
        if self.stage=='input':self.check=[False]*len(self.check)
        self.check[k]=v;self.draw();self.list.selection_set(k);self.show(self.desc[k])
    def detail(self,event):
        row=self.list.line_at(event);idx=(row,) if row is not None and row>=0 else ()
        if idx and self.stage:self.show(self.desc[idx[0]])
    def records(self):
        if self.watch and self.watch.folder:os.startfile(str(self.watch.folder));return
        ROOT.mkdir(parents=True,exist_ok=True)
        os.startfile(str(self.folder if self.stage in ('preview','waiting') else ROOT))


    def openjob(self,evt=None):
        if self.watch:self.msg('请先停止自动审阅，再打开历史批次。');return
        if self.busy:return
        n=self.history.current()
        if n<0:return
        f=self.folders[n];self.folder=f;self.mode('')
        try:
            j=load(f/'snapshot.json')
            if norm(j['path'])!=norm(self.path):raise ValueError('批次与文档不一致。')
            self.snap=j
            if j['thread'] in self.tids:self.combo.current(self.tids.index(j['thread']))
            else:self.combo.set('')
            self.populate([],[],[])
            if (f/'应用记录.json').exists():
                rec=load(f/'应用记录.json')
                self.show(('已保存到原文件。' if rec.get('saved') else '')+'已写入 %d 处修订，已解决 %d 条批注。\n备份文件\n%s\n%s'%(len(rec['done']),len(rec['resolved']),rec['backup'],'\n'.join(rec['skipped'])))
                self.msg('已应用的批次不会重复写入。');return
            if not (f/'reply.json').exists() and (f/'队列记录.json').exists():
                if j['thread'] not in self.threads:raise ValueError('请刷新任务列表。')
                import desktop_queue as dq
                rec=load(f/dq.CHECKPOINT)
                if rec['thread']!=j['thread'] or rec['batch']!=j['batch']:raise ValueError('批次编号不匹配。')
                with session_file(self.threads[j['thread']]['log'],j['thread']).open('rb') as stream:
                    stream.seek(rec['offset'])
                    reply=dq.read_result(stream,j,{})
                if reply:save(f/'reply.json',reply)
                else:
                    self.show('本批有排队记录，尚未取得可核对的回复。请保持原对话打开，回复后再选此批次。')
                    self.msg('不会自动重发。停止后找回的回复仅供预览。');return
            if not (f/'reply.json').exists():
                self.show('此批次没有保存的回复。开启自动审阅后，将按当前文档的未解决批注检查，跳过可确认已发送的内容。')
                self.msg('历史记录已保留。请核对当前文档和任务。');return
            self.reply=load(f/'reply.json');edits=validate(j,self.reply);self.mode('preview')
            self.title.config(text='修改建议  ·  %d'%len(edits))
            affected={p for x in j['items'] if x['key'] in j['chosen'] for p in range(x['p'],x['last']+1)}
            labels=[];desc=[]
            for x in edits:
                tag='联动' if linked(j,x) else '原处'
                labels.append(f"{tag}  {edit_label(x)}  "+' '.join(x['ids'])+'  '+flat(x['new'])[:40])
                desc.append(f"{tag} · {edit_label(x)}  "+' '.join(x['ids'])+'\n原文\n'+x['old']+'\n\n建议\n'+x['new']+'\n\n理由\n'+x['why'])
            self.populate(labels,desc,[False]*len(edits));self.show(self.reply['review'])
            self.msg('先检查全文核对说明，点选要应用的建议。写入前程序会自动保存并复核原文件。')
        except Exception as ex:self.error(ex)
    def action(self,jump=True):
        if self.busy:return
        try:
            if self.stage=='preview':
                if not jump:self.show(self.reply['review']);return
                indices=[i for i,v in enumerate(self.check) if v]
                if not indices:raise ValueError('请先勾选需要应用的改动。')
                if not messagebox.askokcancel('确认回写',f'在 {Path(self.path).name} 中写入 {len(indices)} 处修订？\n\n将先备份文件，并把全部完成的批注标为已解决。请暂缓编辑到本次写入结束。',parent=self.w):return
                self.busy=True;self.msg('核对正文与新增批注，正在备份和回写。')
                app,h,j,r,f=self.app,self.handle,self.snap,self.reply,self.folder
                self.run(lambda:apply(active(app,h),j,r,indices,f),self.applied);return
            if self.stage!='input' or self.watch:return
            confirm(active(self.app,self.handle),self.snap['path'])
            keys=[n['key'] for n,v in zip(self.entries,self.check) if v]
            if not keys:raise ValueError('请先勾选一条意见。')
            self.auto_switch(once=True,selection=keys)
        except Exception as ex:self.error(ex)
    def applied(self,result):
        self.busy=False
        done,skipped,backup=result
        num=len(load(self.folder/'应用记录.json')['resolved']) if backup else 0
        summary=f'写入 {len(done)} 处修订，解决 {num} 条批注。'
        if backup:self.mode('');self.populate([],[],[]);self.history_list()
        self.msg(summary+'程序已原位保存，请回到文档复核。')
        self.refresh_citation_counts(True)
        self.show(summary+'\n'+'\n'.join(skipped)+('\n备份位置\n'+str(backup) if backup else ''))
if __name__=='__main__':
    ct.windll.user32.SetProcessDPIAware()
    mutex=ct.windll.kernel32.CreateMutexW(None,False,'Local\\WordReview_Desktop')
    if ct.windll.kernel32.GetLastError()==183:
        prior=gui.FindWindow(None,'Word 审阅 v1.6.0   ·   Word / WPS') or gui.FindWindow(None,'Word 审阅 v1.5   ·   Word / WPS')
        if prior:
            # A newly deployed build takes over the single desktop slot. Ask the
            # previous window to close normally so its current operation can
            # finish and its document state can remain protected.
            gui.ShowWindow(prior,9)
            ct.windll.user32.PostMessageW(prior,0x0010,0,0)  # WM_CLOSE
            deadline=time.monotonic()+8
            while gui.IsWindow(prior) and time.monotonic()<deadline:
                time.sleep(.2)
            if gui.IsWindow(prior):
                sys.exit()
        else:
            sys.exit()
    root=tk.Tk()
    try:review=Review(root)
    except (OSError,ValueError) as ex:
        root.withdraw()
        messagebox.showerror('Word 审阅 · 配置检查','请检查审阅记录目录的写入权限。\n'+str(ex),parent=root)
        sys.exit(1)
    root.report_callback_exception=lambda typ,ex,tb:review.fail(ex)
    root.mainloop()

