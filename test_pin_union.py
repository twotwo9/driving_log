# -*- coding: utf-8 -*-
"""test_pin_union.py - 고정값 차량이 첫 화면 '처리 차량' 선택에 없어도 이번 실행에 포함되는지 시험 (가짜 창 사용, 실제 데이터·설정·엑셀은 건드리지 않음).
- 처리 차량을 A 만 골랐는데 B 의 고정값을 넣고 실행하면 이번 실행의 처리 차량이 A+B 가 됨 (설정 파일에는 저장되지 않음)
- 처리가 끝나 메인 화면으로 돌아오면 원래 선택(A)으로 복원 / '전체'이거나 같은 차량이면 아무것도 바꾸지 않음
사용:  python test_pin_union.py   (프로그램 파일과 같은 폴더에서 실행)
"""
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
import ui_pin
for _n,_v in (('_ask_period_pins',lambda *a,**k: None),('_PIN_DRAFT',[])):
    if not hasattr(ui_pin,_n): setattr(ui_pin,_n,_v)   # 구간 조회 창이 없는 옛 ui_pin 이어도 시험이 돌게 함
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
def run(steps,cfg=None,hist=None,loader=None,after=None,**kw):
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
        with contextlib.redirect_stdout(io.StringIO()):ret=ui_main.ask_runtime_settings(['1799','4474'],'',loader)
        if after: after()
        rd=lambda p:open(p,encoding='utf-8').read() if os.path.exists(p) else None
        return {'ret':ret,'cfg':rd(settings.PATH_CONFIG_FILE),'hist':json.loads(rd(storage._run_date_history_file()) or 'null'),'settings':{n:copy.deepcopy(getattr(settings,n)) for n,_l,_k in specs.SETTING_SPECS}}
    finally:
        for n,v in saved.items():setattr(settings,n,v)
        settings.FILES.clear();settings.FILES.update(files)
        for x,v in zip(st,sv):x.clear();x.update(v) if isinstance(v,dict) else x.extend(v)
        shutil.rmtree(tmp,ignore_errors=True)


MILEAGE = {'1799': {'records': [{'date': '2026-10-01', 'odo': 1000.0}, {'date': '2026-10-12', 'odo': 1100.0}]}, '4474': {'records': [{'date': '2026-10-01', 'odo': 500.0}, {'date': '2026-10-12', 'odo': 600.0}]}}
PIN = {'ret': {}}
ui_main.ask_pinned_values = lambda mileage, ask_first=True, parent=None: PIN['ret']
ui_pin._ask_period_pins = lambda *a, **k: [(c, d, v) for c, dd in PIN['ret'].items() for d, v in dd.items()]
def loader_ok(): return MILEAGE, ''
SAVED = []
_orig_save = ui_main._save_settings
ui_main._save_settings = lambda new: (SAVED.append(dict(new)), '저장함')[1]
def resume_then_quit():
    SCRIPT[:] = [lambda: click('프로그램 종료')]
    winutil._SETTINGS_UI['resume']()
try:
    # 1) A 만 선택 + B 고정값 -> 이번 실행은 A+B, 저장되는 설정은 A 그대로, 돌아오면 A 로 복원
    state = {}
    PIN['ret'] = {'4474': {'2026-10-05': 33}}
    def p1():
        d, c, b, car = boxes_now(); click('운행거리 고정')
    def after1():
        state['during'] = set(settings.ONLY_CARS) if settings.ONLY_CARS else settings.ONLY_CARS
        resume_then_quit(); state['after'] = settings.ONLY_CARS
    SAVED.clear()
    r = run([p1], loader=loader_ok, after=after1, ONLY_CARS={'1799'})
    check("A 만 고르고 B 의 고정값을 넣어 실행하면 이번 실행의 처리 차량이 A+B 가 됨", state['during'] == {'1799', '4474'} and r['ret'] == ('pin', {'4474': {'2026-10-05': 33}}), str((state['during'], r['ret'])))
    check("설정 파일에 저장되는 값은 처음 고른 A 그대로(B 가 저장되지 않음)", len(SAVED) == 1 and SAVED[0]['ONLY_CARS'] == {'1799'}, str(SAVED))
    check("처리가 끝나 메인 화면으로 돌아오면 처리 차량이 원래 선택(A)으로 복원됨", state['after'] == {'1799'}, str(state['after']))
    # 2) [구간 조회로 입력] 도 같음
    def p2(): click('구간 조회로 입력')
    def after2(): state['during2'] = set(settings.ONLY_CARS); resume_then_quit(); state['after2'] = settings.ONLY_CARS
    run([p2], loader=loader_ok, after=after2, ONLY_CARS={'1799'})
    check("[구간 조회로 입력]으로 들어가도 같은 규칙(A+B, 돌아오면 A)", state['during2'] == {'1799', '4474'} and state['after2'] == {'1799'}, str((state['during2'], state['after2'])))
    # 3) 처리 차량 '전체' / 같은 차량 / 빈 고정값 / 일반 실행 -> 그대로
    PIN['ret'] = {'4474': {'2026-10-05': 33}}
    def after3(): state['n'] = settings.ONLY_CARS
    run([lambda: click('운행거리 고정')], loader=loader_ok, after=after3, ONLY_CARS=None)
    check("처리 차량이 '전체'(None)이면 그대로 None", state['n'] is None)
    PIN['ret'] = {'1799': {'2026-10-05': 33}}
    run([lambda: click('운행거리 고정')], loader=loader_ok, after=after3, ONLY_CARS={'1799'})
    check("고정값 차량이 이미 처리 차량이면 그대로 {A}", state['n'] == {'1799'}, str(state['n']))
    PIN['ret'] = {'4474': {}}
    run([lambda: click('운행거리 고정')], loader=loader_ok, after=after3, ONLY_CARS={'1799'})
    check("고정값이 비어 있는 차량은 추가하지 않음", state['n'] == {'1799'}, str(state['n']))
    PIN['ret'] = {}
    run([lambda: click('실행')], loader=loader_ok, after=after3, ONLY_CARS={'1799'})
    check("일반 [실행]은 처리 차량을 바꾸지 않음", state['n'] == {'1799'}, str(state['n']))
    # 4) 처리 차량 두 대 선택 + 세 번째 차량 고정값, 그리고 여러 차량 고정값
    MILEAGE['9999'] = {'records': [{'date': '2026-10-01', 'odo': 1.0}, {'date': '2026-10-12', 'odo': 2.0}]}
    PIN['ret'] = {'4474': {'2026-10-05': 33}, '9999': {'2026-10-06': 20}, '1799': {'2026-10-07': 10}}
    def after4(): state['u'] = set(settings.ONLY_CARS); resume_then_quit(); state['u2'] = settings.ONLY_CARS
    run([lambda: click('운행거리 고정')], loader=loader_ok, after=after4, ONLY_CARS={'1799'})
    check("여러 차량의 고정값: 없는 차량(4474, 9999)이 모두 추가되고, 돌아오면 원래({1799})로 복원", state['u'] == {'1799', '4474', '9999'} and state['u2'] == {'1799'}, str((state['u'], state['u2'])))
    del MILEAGE['9999']
    # 5) 안내 글 (ui_main 이 출력하는 글을 가로채서 확인)
    PR = []
    ui_main.print = lambda *a, **k: PR.append(' '.join(str(x) for x in a))
    try:
        PIN['ret'] = {'4474': {'2026-10-05': 33}}
        run([lambda: click('운행거리 고정')], loader=loader_ok, after=lambda: None, ONLY_CARS={'1799'})
        msgs = [m for m in PR if '처리 차량에 추가' in m]
        check("처리 현황 글에 '4474 는 처리 차량에 없지만 이번 실행에만 추가(저장되지 않음)' 안내가 나옴", len(msgs) == 1 and '4474' in msgs[0] and '저장되지 않음' in msgs[0], str(msgs))
        PR.clear(); PIN['ret'] = {'4474': {'2026-10-05': 33}}
        run([lambda: click('운행거리 고정')], loader=loader_ok, after=lambda: None, ONLY_CARS={'1799'}, FORCE_PERIOD_DATE='2026-10-05')
        check("실행구간 날짜를 쓰는 중이면 '두 대 이상이 되어 이번 실행에서 쓰이지 않음' 안내도 나옴", any('실행구간 날짜' in m and '쓰이지 않습니다' in m for m in PR), str(PR[-3:]))
        PR.clear(); PIN['ret'] = {'4474': {'2026-10-05': 33}}
        run([lambda: click('운행거리 고정')], loader=loader_ok, after=lambda: None, ONLY_CARS=None)
        check("'전체'일 때는 이런 안내가 나오지 않음", not any('처리 차량에 추가' in m for m in PR))
    finally:
        del ui_main.print
finally:
    ui_main._save_settings = _orig_save
    ui_main._CheckValue.__init__,ui_main._CarPicker.__init__=_oc,_op
print('\n결과:','모두 통과' if all(results) else '확인 필요',f'({sum(results)}/{len(results)})',file=sys.__stdout__)
sys.exit(0 if all(results) else 1)
