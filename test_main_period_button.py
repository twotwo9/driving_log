# -*- coding: utf-8 -*-
"""test_main_period_button.py - 첫 화면 [구간 조회로 입력] 단추 시험 (가짜 창 사용, 실제 데이터·설정·엑셀은 건드리지 않음).
- 단추 위치: [운행거리 고정]과 [실행] 사이
- 누르면 고정값 입력 창을 거치지 않고 구간 조회 창이 먼저 열리고, 적용한 값이 입력 줄에 채워진 고정값 입력 창이 이어서 열림
- 구간 조회 창에서 취소하면 메인 화면 그대로, 기존 [운행거리 고정]은 예전처럼 입력 창으로 곧장 들어감
사용:  python test_main_period_button.py   (프로그램 파일과 같은 폴더에서 실행)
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
if not hasattr(ui_pin,'_ask_period_pins'): ui_pin._ask_period_pins=lambda *a,**k: None   # 구간 조회 창이 없는 옛 ui_pin 이어도 시험이 돌게 함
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
def run(steps,cfg=None,hist=None,loader=None,**kw):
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
        rd=lambda p:open(p,encoding='utf-8').read() if os.path.exists(p) else None
        return {'ret':ret,'cfg':rd(settings.PATH_CONFIG_FILE),'hist':json.loads(rd(storage._run_date_history_file()) or 'null'),'settings':{n:copy.deepcopy(getattr(settings,n)) for n,_l,_k in specs.SETTING_SPECS}}
    finally:
        for n,v in saved.items():setattr(settings,n,v)
        settings.FILES.clear();settings.FILES.update(files)
        for x,v in zip(st,sv):x.clear();x.update(v) if isinstance(v,dict) else x.extend(v)
        shutil.rmtree(tmp,ignore_errors=True)


MILEAGE = {'1799': {'records': [{'date': '2026-10-01', 'odo': 1000.0}, {'date': '2026-10-12', 'odo': 1100.0}]}, '4474': {'records': []}}
CALLS = []
PERIOD = {'ret': None}; PIN = {'ret': {'1799': {'2026-10-05': 33}}}
def fake_period(tk_, ttk_, mb_, parent, mileage, year_of, existing):
    CALLS.append(('period', parent is top(), mileage is MILEAGE, dict(year_of), dict(existing), [r for r in ui_pin._PIN_DRAFT], len(dialogs())))
    return PERIOD['ret']
def fake_pin(mileage, ask_first=True, parent=None):
    CALLS.append(('pin', ask_first, parent is top(), [r for r in ui_pin._PIN_DRAFT]))
    return PIN['ret']
ui_pin._ask_period_pins, ui_main.ask_pinned_values = fake_period, fake_pin
def loader_ok(): return MILEAGE, ''
def loader_err(): return None, '운행거리 파일을 읽지 못했습니다.'
def reset_state(draft=None):
    CALLS.clear(); ui_pin._PIN_DRAFT[:] = draft or []
try:
    # 1) 단추 위치와 안내문
    def p1():
        run_btn = buttons('실행')[-1]
        sibs = [c for c in run_btn.master.children if not c.destroyed and c.wclass == 'Button']
        texts = [c._cfg.get('text') for c in sibs]
        check('단추 순서: 기본값 복원 / 경로 입력 / 운행거리 고정 / 구간 조회로 입력 / 실행 / 프로그램 종료 ([운행거리 고정]과 [실행] 사이)', texts == ['기본값 복원', '경로 입력', '운행거리 고정', '구간 조회로 입력', '실행', '프로그램 종료'], str(texts))
        helps = [l for l in alive('Label', top()) if '[구간 조회로 입력]' in str(l._cfg.get('text'))]
        check('안내 글에 [구간 조회로 입력] 설명이 있음', len(helps) == 1 and '[운행거리 고정]' in helps[0]._cfg['text'] and '[실행]: 바로 실행' in helps[0]._cfg['text'])
        click('프로그램 종료')
    reset_state(); run([p1], loader=loader_ok)

    # 2) 구간 조회 창을 먼저 열고, 적용한 값이 입력 줄에 채워진 입력 창이 이어서 열림 -> 결과는 'pin'
    def p2(): click('구간 조회로 입력')
    reset_state(); PERIOD['ret'] = [('1799', '2026-10-05', 33), ('1799', '2026-10-06', 28)]; PIN['ret'] = {'1799': {'2026-10-05': 33, '2026-10-06': 28}}
    r = run([p2], loader=loader_ok)
    kinds = [c[0] for c in CALLS]
    check('[구간 조회로 입력]: 구간 조회 창이 먼저, 그다음 고정값 입력 창 (입력 창 질문 없이 바로)', kinds == ['period', 'pin'] and CALLS[1][1] is False and CALLS[1][2] is True, str(kinds))
    check('구간 조회 창은 메인 화면 위에서 열리고(부모=메인 화면) 운행거리 파일 내용과 차량별 연도를 받음', CALLS[0][1] and CALLS[0][2] and CALLS[0][3] == {'1799': '2026', '4474': str(__import__('datetime').datetime.now().year)}, str(CALLS[0][3]))
    check('적용한 값 2건이 고정값 입력 창의 입력 줄에 채워져 열림', CALLS[1][3] == [('1799', '2026-10-05', '33'), ('1799', '2026-10-06', '28')], str(CALLS[1][3]))
    check('입력 창 결과가 그대로 실행 결과로 전달됨(action=pin, 고정값)', r['ret'] == ('pin', {'1799': {'2026-10-05': 33, '2026-10-06': 28}}), str(r['ret']))

    # 3) 이미 입력해 둔 줄: 구간 조회 창에 미리 채우고, 같은 차량·날짜는 값만 바꾸고, 빈 줄은 지움
    def p3(): click('구간 조회로 입력')
    reset_state([('1799', '10-05', '30'), ('', '', ''), ('4474', '10-02', '15')]); PERIOD['ret'] = [('1799', '2026-10-05', 33), ('1799', '2026-10-06', 28)]
    run([p3], loader=loader_ok)
    check('이미 입력한 값이 구간 조회 창에 미리 전달됨(날짜는 정규화: 10-05 -> 2026-10-05, 연도는 차량별 마지막 기록 연도 또는 올해)', CALLS[0][4] == {('1799', '2026-10-05'): '30', ('4474', f"{__import__('datetime').datetime.now().year}-10-02"): '15'} and CALLS[0][5][0] == ('1799', '10-05', '30'), str(CALLS[0][4]))
    check('같은 차량·날짜는 값만 바뀌고(날짜는 정규화), 빈 줄은 사라지고, 새 값은 뒤에 추가됨', CALLS[1][3] == [('1799', '2026-10-05', '33'), ('4474', '10-02', '15'), ('1799', '2026-10-06', '28')], str(CALLS[1][3]))

    # 4) 구간 조회 창에서 취소 -> 입력 창 열지 않고 메인 화면 그대로 (다른 입력줄도 그대로)
    def p4():
        click('구간 조회로 입력')
        check('구간 조회 창에서 취소하면 고정값 입력 창이 열리지 않음', [c[0] for c in CALLS] == ['period'], str([c[0] for c in CALLS]))
        check('메인 화면은 그대로 살아 있고 단추도 다시 쓸 수 있음', top() is not None and len(buttons('실행')) == 1 and buttons('실행')[-1].cget('state') == 'normal')
        click('프로그램 종료')
    reset_state([('1799', '10-05', '30')]); PERIOD['ret'] = None
    r = run([p4], loader=loader_ok)
    check('취소 뒤 입력해 둔 줄(초안)은 그대로 보존됨, 실행 결과는 종료(cancel)', ui_pin._PIN_DRAFT == [('1799', '10-05', '30')] and r['ret'][0] == 'cancel', str((ui_pin._PIN_DRAFT, r['ret'])))
    reset_state(); PERIOD['ret'] = []
    run([lambda: (click('구간 조회로 입력'), click('프로그램 종료'))], loader=loader_ok)
    check('구간 조회 창에서 아무 값도 안 적용([])해도 취소와 같음', [c[0] for c in CALLS] == ['period'])

    # 5) 입력 창에서 [뒤로가기] / [프로그램 종료]
    def p5(): click('구간 조회로 입력'); check('입력 창에서 뒤로가기하면 메인 화면 그대로', [c[0] for c in CALLS] == ['period', 'pin'] and len(buttons('실행')) == 1); click('프로그램 종료')
    reset_state(); PERIOD['ret'] = [('1799', '2026-10-05', 33)]; PIN['ret'] = ui_main.PIN_BACK
    r = run([p5], loader=loader_ok)
    check('뒤로가기 뒤에는 메인 화면에서 종료할 수 있음', r['ret'][0] == 'cancel')
    reset_state(); PERIOD['ret'] = [('1799', '2026-10-05', 33)]; PIN['ret'] = ui_main.PIN_CANCEL
    r = run([lambda: click('구간 조회로 입력')], loader=loader_ok)
    check('입력 창의 [프로그램 종료]는 프로그램 종료(cancel)', r['ret'] == ('cancel', {}), str(r['ret']))

    # 6) 기존 [운행거리 고정]은 예전처럼 입력 창으로 곧장(구간 조회 창을 거치지 않음)
    reset_state(); PIN['ret'] = {'1799': {'2026-10-05': 33}}
    r = run([lambda: click('운행거리 고정')], loader=loader_ok)
    check('[운행거리 고정]은 구간 조회 창 없이 입력 창으로 곧장 들어감', [c[0] for c in CALLS] == ['pin'] and r['ret'] == ('pin', {'1799': {'2026-10-05': 33}}), str([c[0] for c in CALLS]))

    # 7) 운행거리 파일을 못 읽으면 구간 조회 창을 열지 않고 오류 안내
    def p7():
        click('구간 조회로 입력')
        check('운행거리 파일을 못 읽으면 오류 안내만 하고 창을 열지 않음', CALLS == [] and any(m[0] == 'showerror' for m in MSGS), str(MSGS[-1:]))
        click('프로그램 종료')
    reset_state(); run([p7], loader=loader_err)
finally:
    ui_main._CheckValue.__init__,ui_main._CarPicker.__init__=_oc,_op
print('\n결과:','모두 통과' if all(results) else '확인 필요',f'({sum(results)}/{len(results)})',file=sys.__stdout__)
sys.exit(0 if all(results) else 1)
