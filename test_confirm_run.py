# -*- coding: utf-8 -*-
"""test_confirm_run.py - [실행] 단추의 확인 질문과 경로 입력 창의 [저장] 단추 시험 (가짜 창 사용, 실제 데이터·설정·엑셀은 건드리지 않음).
- 첫 화면 [실행]: '실행할까요?' 하고 한 번 더 묻고, 아니오면 아무 일도 없이 메인 화면 그대로 / 예이면 실행
- [운행거리 고정]·[구간 조회로 입력]은 실행하지 않으므로 이 질문이 없음 (고정값 입력 창의 [실행]에는 원래 '최종 확인'이 있음)
- 경로 입력 창: 체크 제거, [확인]=이번 실행에만 / [저장]=적용+설정 파일 저장
사용:  python test_confirm_run.py   (프로그램 파일과 같은 폴더에서 실행)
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


MILEAGE = {'1799': {'records': [{'date': '2026-10-01', 'odo': 1000.0}, {'date': '2026-10-12', 'odo': 1100.0}]}}
CALLS = []
def fake_pin(mileage, ask_first=True, parent=None):
    CALLS.append('pin'); return {'1799': {'2026-10-05': 33}}
def fake_period(*a, **k):
    CALLS.append('period'); return [('1799', '2026-10-05', 33)]
ui_main.ask_pinned_values = fake_pin; ui_pin._ask_period_pins = fake_period
def loader_ok(): return MILEAGE, ''
def asks(): return [m for m in MSGS if m[0] == 'askyesno']
try:
    # 1) [실행] -> 예
    def p1(): click('실행')
    YES = [True]
    r = run([p1], loader=loader_ok)
    ask = [m for m in MSGS if m[0] == 'askyesno']
    check("[실행]을 누르면 '실행 확인' 질문을 한 번 하고, 예이면 그대로 실행(run)", len(ask) == 1 and ask[0][1] == '실행 확인' and '실행할까요?' in ask[0][2] and r['ret'] == ('run', {}), str((ask, r['ret'])))

    # 2) [실행] -> 아니오: 메인 화면 그대로, 설정 적용·저장 없음, 다시 눌러 예 -> 실행
    state = {}
    SAVE_CALLS = []
    _orig_save = ui_main._save_settings
    ui_main._save_settings = lambda new: (SAVE_CALLS.append(1), '저장함')[1]
    def p2():
        d, c, b, car = boxes_now()
        YESNO[:] = [False]
        click('실행')
        state['after_no'] = (len(asks()), len(buttons('실행')) == 1 and buttons('실행')[-1].cget('state') == 'normal', top().destroyed)
        state['saves_after_no'] = len(SAVE_CALLS)
        YESNO[:] = [True]
        click('실행')
        state['asks_total'] = len(asks())
    r = run([p2], loader=loader_ok, ONLY_CARS=None)
    ui_main._save_settings = _orig_save
    check("[실행] 확인에서 아니오: 메인 화면이 그대로(입력 가능)이고 실행되지 않음", state['after_no'] == (1, True, False), str(state['after_no']))
    check("아니오이면 설정 저장도 하지 않음(저장 체크가 켜져 있어도), 예이면 그때 저장", state['saves_after_no'] == 0 and len(SAVE_CALLS) == 1, str((state['saves_after_no'], len(SAVE_CALLS))))
    check("아니오 뒤 다시 [실행]을 눌러 예 하면 실행됨(질문은 총 2번)", r['ret'] == ('run', {}) and state['asks_total'] == 2, str((r['ret'], state['asks_total'])))

    # 3) 입력 오류가 있으면 질문 전에 오류만 안내
    def p3():
        d, c, b, car = boxes_now()
        d.set('잘못된 날짜')
        n0 = len(asks()); click('실행')
        state['bad'] = (len(asks()) - n0, any(m[0] == 'showerror' for m in MSGS))
        click('프로그램 종료')
    run([p3], loader=loader_ok)
    check("설정값에 오류가 있으면 실행 확인 질문 없이 오류 안내만 함(질문은 검사 통과 뒤에)", state['bad'] == (0, True), str(state['bad']))

    # 4) [운행거리 고정]·[구간 조회로 입력]은 실행이 아니므로 '실행 확인' 질문 없음
    CALLS.clear(); YESNO[:] = []
    r = run([lambda: click('운행거리 고정')], loader=loader_ok)
    check("[운행거리 고정]: '실행 확인' 질문 없이 입력 창으로 들어가고, 입력 창 결과로 진행", not any(m[1] == '실행 확인' for m in MSGS) and CALLS == ['pin'] and r['ret'][0] == 'pin', str((CALLS, r['ret'])))
    CALLS.clear()
    r = run([lambda: click('구간 조회로 입력')], loader=loader_ok)
    check("[구간 조회로 입력]: '실행 확인' 질문 없음(구간 조회 창 -> 입력 창 순서는 그대로)", not any(m[1] == '실행 확인' for m in MSGS) and CALLS == ['period', 'pin'] and r['ret'][0] == 'pin', str((CALLS, r['ret'])))

    # 5) 프로그램 종료·기본값 복원에는 질문 없음
    def p5(): click('기본값 복원'); click('프로그램 종료')
    r = run([p5], loader=loader_ok)
    check("[기본값 복원]·[프로그램 종료]에는 실행 확인 질문이 없음", not any(m[1] == '실행 확인' for m in MSGS) and r['ret'][0] == 'cancel')

    # ---------------- 경로 입력 창 ----------------
    import ui_paths, tempfile as _tf, shutil as _sh
    FTK.filedialog.askopenfilename = lambda **k: ''
    tmpd = _tf.mkdtemp()
    P = {'mileage_file': os.path.join(tmpd, 'a.xlsx'), 'distance_table': os.path.join(tmpd, 'b.xlsx'), 'log_file': os.path.join(tmpd, 'log.json'), 'TARGET_BASE_DIR': os.path.join(tmpd, 'logs')}
    for k in ('mileage_file', 'distance_table'): open(P[k], 'w').write('x')
    os.makedirs(P['TARGET_BASE_DIR'])
    SAVED = []
    ui_paths._get_path = lambda k: P[k]
    ui_paths._save_paths = lambda new: (SAVED.append(dict(new)), '경로를 저장했습니다.')[1]
    ui_paths._center_on_parent = lambda *a, **k: None
    def run_paths(script):
        REG.clear(); MSGS.clear(); SAVED.clear(); ui_paths._PATH_SAVE_MSG[:] = []
        parent = FTK.Tk(); SCRIPT[:] = [script]
        with contextlib.redirect_stdout(io.StringIO()):
            return ui_paths.ask_paths(parent)
    snap = {}
    def sp1(dlg):
        bar = [b for b in alive('Button', dlg) if b._cfg.get('text') == '확인'][0].master
        snap['btn'] = [(b._cfg.get('text'), b._cfg.get('width')) for b in bar.children if b.wclass == 'Button']
        snap['checks'] = [c._cfg.get('text') for c in alive('Checkbutton', dlg)]
        snap['labels'] = [l._cfg.get('text') for l in alive('Label', dlg)]
        [b for b in alive('Button', dlg) if b._cfg.get('text') == '취소'][0]._cfg['command']()
    run_paths(sp1)
    check("경로 입력 창 단추: [기본 경로 복원] [확인] [저장] ... [취소], 체크 '이 경로를 다음 실행에도 계속 사용'은 없음", [x[0] for x in snap['btn']] == ['기본 경로 복원', '확인', '저장', '취소'] and snap['checks'] == [] and not any('다음 실행에도 계속 사용 (체크' in str(t) for t in snap['labels']), str((snap['btn'], snap['checks'])))
    check("[확인]/[저장] 차이 설명 글과 저장 위치 안내가 있음", any('[확인]' in str(t) and '[저장]' in str(t) for t in snap['labels']) and any(str(t).startswith('저장 위치:') for t in snap['labels']))
    def spclick(name):
        def f(dlg): [b for b in alive('Button', dlg) if b._cfg.get('text') == name][0]._cfg['command']()
        return f
    r = run_paths(spclick('확인'))
    check("[확인]: 경로를 적용만 하고 저장하지 않음('이번 실행에만 적용됩니다.' 안내)", r == P and SAVED == [] and ui_paths._PATH_SAVE_MSG == ['이번 실행에만 적용됩니다.'], str((r, SAVED, ui_paths._PATH_SAVE_MSG)))
    r = run_paths(spclick('저장'))
    check("[저장]: 경로를 적용하고 설정 파일에도 저장(저장 1번, 4개 경로 전부)", r == P and SAVED == [P] and ui_paths._PATH_SAVE_MSG == ['경로를 저장했습니다.'], str((r, SAVED, ui_paths._PATH_SAVE_MSG)))
    def sp_bad(dlg):
        ent = [e for e in alive('Entry', dlg)][0]; ent._cfg['textvariable'].set(os.path.join(tmpd, '없는파일.xlsx'))
        spclick('저장')(dlg); snap['bad'] = (len(SAVED), [m[0] for m in MSGS]); spclick('취소')(dlg)
    r = run_paths(sp_bad)
    check("경로가 틀리면 [저장]해도 저장하지 않고 오류 안내만 함(창 유지, 취소하면 None)", r is None and snap['bad'] == (0, ['showerror']), str((r, snap['bad'])))
    def sp_edit(dlg):
        ent = [e for e in alive('Entry', dlg)][3]; ent._cfg['textvariable'].set('"' + P['TARGET_BASE_DIR'] + '"'); spclick('저장')(dlg)
    r = run_paths(sp_edit)
    check("따옴표가 붙은 경로도 정리해서 저장함", r == P and SAVED == [P], str(r))
    _sh.rmtree(tmpd, ignore_errors=True)
finally:
    ui_main._CheckValue.__init__,ui_main._CarPicker.__init__=_oc,_op
print('\n결과:','모두 통과' if all(results) else '확인 필요',f'({sum(results)}/{len(results)})',file=sys.__stdout__)
sys.exit(0 if all(results) else 1)
