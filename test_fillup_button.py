# -*- coding: utf-8 -*-
"""test_fillup_button.py - 메인 화면의 [주유기록]·[일지작성] 단추 시험 (가짜 창. 각 창 자체는 test_fillup_ui.py / test_journal_ui.py)
사용:  python test_fillup_button.py   (프로그램 파일과 같은 폴더에서 실행)
"""
"""test_force_date_lock.py - 첫 화면의 실행구간 날짜 잠금·[날짜 이력] 동작 시험. 가짜 창 사용, 실제 데이터·설정은 건드리지 않음."""
import contextlib, copy, importlib, io, itertools, json, os, re, shutil, sys, tempfile, types
HERE=os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0,HERE)
for _k in ('DRIVINGLOG_NO_ICON','DRIVINGLOG_ORIGINAL_UI'): os.environ.pop(_k,None)
_ids=itertools.count(1); REG=[]; SCRIPT=[]; MSGS=[]; YESNO=[]
class FFont:
    def __init__(self,size=9,weight='normal',family=None): self.size,self.weight,self.family=size,weight,family
    def cget(self,k): return {'size':self.size,'weight':self.weight,'family':self.family}.get(k)
    def configure(self,**kw): self.size=kw.get('size',self.size); self.weight=kw.get('weight',self.weight)
    config=configure
    def copy(self): return FFont(self.size,self.weight,self.family)
NAMED={}
def nametofont(n): NAMED.setdefault(n,FFont(9)); return NAMED[n]
class FW:
    wclass='Frame'; HAS_STATE=('Button','Entry','Label','TCombobox','Checkbutton')
    def __init__(self,master=None,*a,**kw):
        self._id=next(_ids); self.master=master; self._cfg={k.lstrip('-'):v for k,v in kw.items()}; self.children=[]; self.destroyed=False
        self.pos=[100,50]; self.size=[500,870]; self.border=(8,31); self.mapped=False; self._alpha=1.; self.binds={}; self.afters=[]; self.title_text=''
        if isinstance(master,FW): master.children.append(self)
        REG.append(self)
    def winfo_toplevel(self):
        w=self
        while isinstance(w.master,FW): w=w.master
        return w
    def winfo_children(self): return [c for c in self.children if not c.destroyed]
    def winfo_class(self): return self.wclass
    def winfo_ismapped(self): return self.mapped
    def winfo_id(self): return 1000+self._id
    def winfo_screenwidth(self): return 1920
    def winfo_screenheight(self): return 1080
    def winfo_x(self): return self.pos[0]
    def winfo_y(self): return self.pos[1]
    def winfo_rootx(self): return self.pos[0]+self.border[0]
    def winfo_rooty(self): return self.pos[1]+self.border[1]
    def winfo_width(self): return self.size[0]
    def winfo_height(self): return self.size[1]
    def winfo_reqwidth(self): return 420+18*nametofont('TkDefaultFont').size
    def winfo_reqheight(self): return 800+30*nametofont('TkDefaultFont').size
    def cget(self,k):
        if k=='state' and self.wclass not in self.HAS_STATE: raise RuntimeError('unknown option -state')
        return self._cfg.get(k.lstrip('-'),'normal' if k=='state' else '#F0F0F0')
    def configure(self,*a,**kw): self._cfg.update({k.lstrip('-'):v for k,v in kw.items()})
    config=configure
    def __setitem__(self,k,v): self._cfg[k]=v
    def __getitem__(self,k): return self._cfg.get(k)
    def geometry(self,g=None):
        if g is None:return f'{self.size[0]}x{self.size[1]}+{self.pos[0]}+{self.pos[1]}'
        m=re.fullmatch(r'(?:(\d+)x(\d+))?\+(-?\d+)\+(-?\d+)',g)
        if m:
            if m.group(1): self.size=[int(m.group(1)),int(m.group(2))]
            self.pos=[int(m.group(3)),int(m.group(4))]
    def attributes(self,*a):
        if len(a)==1:return self._alpha if a[0]=='-alpha' else False
        if a[0]=='-alpha':self._alpha=a[1]
    def after(self,ms,fn=None,*a): self.afters.append((ms,fn)); return 'a'
    def after_cancel(self,t):pass
    def bind(self,q,fn=None,add=None):self.binds.setdefault(q,[]).append(fn)
    def unbind(self,q,*a):self.binds.pop(q,None)
    def register(self,f):return 'cb'
    def grid(self,**kw):return self
    def pack(self,**kw):return self
    def place(self,**kw):return self
    def destroy(self):
        self.destroyed=True
        for x in self.children:x.destroy()
    def title(self,t=None):
        if t is not None:self.title_text=t
        return self.title_text
    def wait_variable(self,var):
        while not var.get():
            if not SCRIPT:raise RuntimeError('시험 단계 부족')
            SCRIPT.pop(0)()
    def wait_window(self,w=None):
        if not SCRIPT:raise RuntimeError('시험 창 단계 부족')
        SCRIPT.pop(0)(w)
    @property
    def tk(self):return types.SimpleNamespace(call=lambda *a:1)
    def __getattr__(self,n):
        if n.startswith('_'):raise AttributeError(n)
        return lambda *a,**k:None
def mk(name):return type(name,(FW,),{'wclass':name})
class FVar(FW):
    wclass='Variable'
    def __init__(self,master=None,value=None,**kw):super().__init__(master);self._v=value;self._traces=[]
    def get(self):return self._v
    def set(self,v):
        self._v=v
        for f in list(self._traces):f()
    def trace_add(self,mode,fn):self._traces.append(lambda:fn('v','','w'))
class FBool(FVar):pass
class FStr(FVar):
    def __init__(self,master=None,value='',**kw):super().__init__(master,value=value)
class FCombo(FW):
    wclass='TCombobox'
    def __init__(self,master=None,*a,**kw):super().__init__(master,*a,**kw);self._t=''
    def _tv(self):return self._cfg.get('textvariable')
    def get(self):return self._tv().get() if self._tv() is not None else self._t
    def set(self,v):
        if self._tv() is not None:self._tv()._v=v    # 값 직접 대입: trace 알림이 오지 않는 까다로운 경우
        else:self._t=v
    def configure(self,*a,**kw):
        super().configure(*a,**kw)
        if 'textvariable' in kw and kw['textvariable'] is not None and kw['textvariable']._v is None:kw['textvariable']._v=''
    config=configure
FTK=types.ModuleType('tkinter')
for n in ('Frame','Label','Button','Checkbutton','Canvas','Scrollbar','Toplevel','Text','Entry'):setattr(FTK,n,mk(n))
FTK.Tk=mk('Tk');FTK.BooleanVar=FBool;FTK.StringVar=FStr;FTK.font=types.SimpleNamespace(nametofont=nametofont,Font=lambda root=None,family=None,size=9,weight='normal',**k:FFont(size,weight,family))
def msgfn(name):
    def f(*a,**k):
        MSGS.append((name,a[0] if a else '',a[1] if len(a)>1 else ''))
        return YESNO.pop(0) if name=='askyesno' and YESNO else True
    return f
FTK.messagebox=types.SimpleNamespace(**{n:msgfn(n) for n in ('showinfo','showwarning','showerror','askyesno')})
FTTK=types.ModuleType('tkinter.ttk');FTTK.Combobox=FCombo;FTTK.Notebook=mk('Notebook');FTK.ttk=FTTK;FTK.filedialog=types.SimpleNamespace()
for k,v in {'tkinter':FTK,'tkinter.font':FTK.font,'tkinter.ttk':FTTK,'tkinter.messagebox':FTK.messagebox,'tkinter.filedialog':FTK.filedialog}.items():sys.modules[k]=v
for name,body in {'engine':'def parse_mileage_data(p): return {}','ui_paths':'_PATH_SAVE_MSG=[]\ndef ask_paths(p): return None','ui_pin':"PIN_BACK='__BACK__'\nPIN_CANCEL='__CANCEL__'\ndef ask_pinned_values(*a,**k): return {}"}.items():
    try:importlib.import_module(name)
    except ImportError:m=types.ModuleType(name);exec(body,m.__dict__);sys.modules[name]=m
import settings,specs,storage,ui_main,widgets,winutil
winutil.USE_WINDOW_ICON=False
results=[]
def check(name,cond,extra=''):
    results.append(bool(cond));print(('통과' if cond else '실패'),'|',name,extra,file=sys.__stdout__)
def anc(w):
    r=[w]
    while isinstance(w.master,FW):w=w.master;r.append(w)
    return r
def alive(kind,top=None):
    r=[w for w in REG if not w.destroyed and w.wclass==kind]
    return [w for w in r if top is None or top in anc(w)]
def top():return [w for w in REG if w.wclass=='Tk' and not w.destroyed and w.master is None][-1]
def buttons(text,where=None):return [b for b in alive('Button',where or top()) if b._cfg.get('text')==text]
def click(text,where=None):buttons(text,where)[-1]._cfg['command']()
def dialogs():return alive('Toplevel')
_mchecks,_mcars=[],[]
_oc,_op=ui_main._CheckValue.__init__,ui_main._CarPicker.__init__
def _sc(self,tk,w,text='v 표시하면 사용'):_oc(self,tk,w,text);_mchecks.append(self)
def _sp(self,tk,w,cars):_op(self,tk,w,cars);_mcars.append(self)
ui_main._CheckValue.__init__,ui_main._CarPicker.__init__=_sc,_sp
def boxes_now():
    t=top(); idx=[n for n,_l,k in specs.SETTING_SPECS if k not in ('cars','check','footer_check')].index('FORCE_PERIOD_DATE')
    d=alive('TCombobox',t)[idx]; c=[x for x in _mchecks if x.frame.winfo_toplevel() is t][0]; car=[x for x in _mcars if x.frame.winfo_toplevel() is t][0]
    return d,c,c.frame.winfo_children()[0],car
def run(steps,cfg=None,hist=None,**kw):
    saved={n:copy.deepcopy(getattr(settings,n)) for n,_l,_k in specs.SETTING_SPECS+[("PATH_CONFIG_FILE","","")]}; files=dict(settings.FILES);tmp=tempfile.mkdtemp();settings.PATH_CONFIG_FILE=tmp+'/cfg.json';settings.FILES['log_file']=tmp+'/log.json'
    if cfg:json.dump(cfg,open(settings.PATH_CONFIG_FILE,'w',encoding='utf-8'))
    if hist:
        for ca,dd in hist.items():
            for d,w in dd.items():storage.remember_run_date(ca,d,w)
    for k,v in kw.items():setattr(settings,k,v)
    st=[winutil._LAST_WIN_POS,winutil._SETTINGS_UI,specs._SETTING_DEFAULTS];sv=[copy.deepcopy(x) for x in st]
    for x in st:x.clear()
    REG.clear();_mchecks.clear();_mcars.clear();MSGS.clear();YESNO.clear();SCRIPT[:]=steps;NAMED.clear()
    try:
        with contextlib.redirect_stdout(io.StringIO()):ret=ui_main.ask_runtime_settings(['1799','4474'],'',None)
        rd=lambda p:open(p,encoding='utf-8').read() if os.path.exists(p) else None
        return {'ret':ret,'cfg':rd(settings.PATH_CONFIG_FILE),'hist':json.loads(rd(storage._run_date_history_file()) or 'null'),'settings':{n:copy.deepcopy(getattr(settings,n)) for n,_l,_k in specs.SETTING_SPECS}}
    finally:
        for n,v in saved.items():setattr(settings,n,v)
        settings.FILES.clear();settings.FILES.update(files)
        for x,v in zip(st,sv):x.clear();x.update(v) if isinstance(v,dict) else x.extend(v)
        shutil.rmtree(tmp,ignore_errors=True)

def type_date(box,v):
    box.set(v)
    for fn in box.binds.get('<KeyRelease>',[]):fn(types.SimpleNamespace(widget=box))
def poll():
    f=[fn for _ms,fn in top().afters if getattr(fn,'__name__','')=='_poll_date_lock']; return f[-1]() if f else None
CALLS = {'fillup': [], 'journal': []}
_of, _oj = ui_main.ask_fillup, ui_main.ask_journal
ui_main.ask_fillup = lambda parent: CALLS['fillup'].append(parent)
ui_main.ask_journal = lambda parent: CALLS['journal'].append(parent)
try:
    def p1():
        t = top()
        bar = buttons('프로그램 종료')[0].master
        order = [b._cfg.get('text') for b in bar.children if b.wclass == 'Button']
        check('메인 화면 단추 순서: 기본값 복원·경로 입력·주유기록·일지작성·운행거리 고정·구간 조회로 입력·실행·프로그램 종료',
              order == ['기본값 복원', '경로 입력', '주유기록', '일지작성', '운행거리 고정', '구간 조회로 입력', '실행', '프로그램 종료'], str(order))
        click('주유기록')
        check('[주유기록]을 누르면 주유기록 창 호출(부모 = 메인 화면), 일지작성 창은 호출되지 않음', len(CALLS['fillup']) == 1 and CALLS['fillup'][0] is t and not CALLS['journal'])
        click('일지작성')
        check('[일지작성]을 누르면 일지작성 창 호출(부모 = 메인 화면)', len(CALLS['journal']) == 1 and CALLS['journal'][0] is t and len(CALLS['fillup']) == 1)
        check('두 창을 열어도 메인 화면은 그대로 남아 있음(종료·실행되지 않음)', not t.destroyed)
        check('안내 글에 [주유기록]·[일지작성] 설명이 있음', any('[주유기록]' in str(l._cfg.get('text', '')) and '[일지작성]' in str(l._cfg.get('text', '')) for l in alive('Label', t)))
        click('프로그램 종료')
    r = run([p1])
    check('두 단추는 실행 흐름에 영향 없음: 이후 [프로그램 종료]가 정상 처리됨', isinstance(r['ret'], tuple) and r['ret'][0] == 'cancel' or r['ret'] == 'cancel', str(r['ret']))
finally:
    ui_main.ask_fillup, ui_main.ask_journal = _of, _oj
    ui_main._CheckValue.__init__, ui_main._CarPicker.__init__ = _oc, _op
print('\n결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})', file=sys.__stdout__)
sys.exit(0 if all(results) else 1)
