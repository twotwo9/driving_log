# -*- coding: utf-8 -*-
"""test_stop_button.py - 처리 현황 창의 [중단] 단추 시험 (가짜 창과 가짜 엑셀 처리 함수 사용, 실제 엑셀·일지·로그는 건드리지 않음).
- [중단]을 누르면 지금 처리 중인 구간은 끝까지 마치고 그다음 구간부터 하지 않고 멈춤 / 창은 [닫기]를 누를 때까지 그대로 남음
- 눌렀지만 이미 마지막 구간이었던 경우, 새 실행 시작 때 이전 요청이 지워지는지, 한 번만 감싸지는지
사용:  python test_stop_button.py   (프로그램 파일과 같은 폴더에서 실행)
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
import settings, winutil, widgets, engine, stop_run, ui_log
def anc(w):
    r = [w]
    while isinstance(w.master, FW): w = w.master; r.append(w)
    return r
def alive(kind, top=None):
    r = [w for w in REG if not w.destroyed and w.wclass == kind]
    return [w for w in r if top is None or top in anc(w)]
winutil.USE_WINDOW_ICON = False
results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra, file=sys.__stdout__)

# ---------- 가짜 엑셀 처리 ----------
def rec(d, o): return {'date': d, 'odo': float(o), 'is_start_marker': False}
DATES = ['2026-09-01', '2026-09-15', '2026-10-01', '2026-10-15']
def car(n): return {'info': {'name': n, 'fuel_cap': 50.0}, 'records': [rec(d, 1000 + 100 * i) for i, d in enumerate(DATES)]}
LOGD = sorted(set(DATES + ['2026-09-02', '2026-09-20', '2026-10-05']))
CALLS, AFTER = [], {}
engine.find_car_folder = lambda c: '/x/' + c
engine.collect_log_files = lambda f, c, y: [{'date': d} for d in LOGD]
engine.save_log_atomic = lambda p, d: None
def fake_update(xl, c, s, e, so, eo, fuel, init, eff, pinned_dates=None, **k):
    CALLS.append((c, s, e))
    if AFTER.get('hook'): AFTER['hook'](len(CALLS))
    return AFTER.get('status', 'ok')
engine.update_existing_logs = fake_update
def do_run(only=None, reprocess=False, processed=None):
    CALLS.clear(); stop_run.clear()
    sv = (settings.ONLY_CARS, settings.REPROCESS_LAST_PERIOD, settings.FORCE_PERIOD_DATE, settings.DRY_RUN)
    settings.ONLY_CARS, settings.REPROCESS_LAST_PERIOD, settings.FORCE_PERIOD_DATE = only, reprocess, ''
    proc = processed if processed is not None else {}
    buf = io.StringIO()
    try:
        with contextlib.redirect_stdout(buf):
            ret = engine.run(None, {'1799': car('A차'), '4474': car('B차')}, proc, {})
    finally:
        settings.ONLY_CARS, settings.REPROCESS_LAST_PERIOD, settings.FORCE_PERIOD_DATE, settings.DRY_RUN = sv
    return buf.getvalue(), proc, ret

# 1) 설치: 한 번만 감싸짐
check("stop_run.install(): engine.update_existing_logs 를 한 번만 감쌈(여러 번 불러도 겹쳐 감기지 않음)", stop_run.install() and stop_run.install() and getattr(engine.update_existing_logs, '_stop_wrapped', False) and engine.update_existing_logs.__wrapped__ is fake_update)

# 2) 중단 요청 없이 -> 예전과 똑같이 전부 처리
out, proc, ret = do_run()
check("[중단]을 누르지 않으면 모든 구간을 예전처럼 처리(6구간)", len(CALLS) == 6 and ret == (6, 0) and not stop_run.triggered() and '사용자 중단' not in out, str(ret))

# 3) 첫 구간 처리 중에 [중단] -> 그 구간은 끝나고, 그다음부터는 처리하지 않음 (두 번째 차량도 시작하지 않음)
AFTER['hook'] = lambda n: stop_run.request() if n == 1 else None
out, proc, ret = do_run()
check("첫 구간 처리 중 [중단]: 그 구간은 끝까지 마치고(완료 1건) 그다음 구간부터는 처리하지 않음 (다른 차량 구간도 처리 안 함)", CALLS == [('1799', '2026-09-01', '2026-09-15')] and ret == (1, 0), str((CALLS, ret)))
check("끝난 구간만 처리 로그에 기록되고 중단된 구간은 기록되지 않음(다음 실행에서 이어서 처리)", proc.get('1799') == ['2026-09-01_to_2026-09-15'] and not proc.get('4474'), str(proc))
check("처리 현황 글: 중단 안내가 한 번만, 각 차량에 '[중단] ... 상태=사용자 중단 ... 다음 실행으로 넘깁니다' 줄이 나옴", out.count('중단 요청에 따라 여기서 멈춥니다') == 1 and out.count('상태=사용자 중단') == 2 and '다음 실행으로 넘깁니다' in out and stop_run.triggered(), out.count('상태=사용자 중단'))
AFTER['hook'] = None

# 4) 중간 구간에서 [중단]
AFTER['hook'] = lambda n: stop_run.request() if n == 2 else None
out, proc, ret = do_run()
check("둘째 구간 처리 중 [중단]: 둘째 구간까지 끝내고 멈춤(완료 2건)", len(CALLS) == 2 and CALLS[-1] == ('1799', '2026-09-15', '2026-10-01') and ret == (2, 0), str(CALLS))
AFTER['hook'] = None

# 5) 마지막 구간에서 눌렀다면 이미 모두 끝난 상태: 중단되지 않음
AFTER['hook'] = lambda n: stop_run.request() if n == 6 else None
out, proc, ret = do_run()
check("마지막 구간 처리 중 [중단]: 모두 처리되고 실제 중단은 일어나지 않음(triggered=False, requested=True)", len(CALLS) == 6 and not stop_run.triggered() and stop_run.requested() and ret == (6, 0))
AFTER['hook'] = None

# 6) 건너뛴(이미 처리된) 구간은 영향 없음 + 마지막 구간 갱신과 함께
allp = {c: [f"{DATES[i]}_to_{DATES[i + 1]}" for i in range(3)] for c in ('1799', '4474')}
AFTER['hook'] = lambda n: stop_run.request() if n == 1 else None
out, proc, ret = do_run(reprocess=True, processed=allp)
check("마지막 구간 갱신 중 [중단]: 첫 차량의 갱신 구간만 끝나고 나머지 차량은 처리하지 않음", CALLS == [('1799', '2026-10-01', '2026-10-15')] and ret[0] == 1, str((CALLS, ret)))
AFTER['hook'] = None

# 7) 미리보기(DRY_RUN) 상태값('dry')에서도 동작
AFTER['status'] = 'dry'; AFTER['hook'] = lambda n: stop_run.request() if n == 2 else None
out, proc, ret = do_run()
check("미리보기('dry') 처리에서도 [중단] 동작(둘째 구간까지)", len(CALLS) == 2 and stop_run.triggered())
AFTER.pop('status'); AFTER['hook'] = None

# ---------- 현황 창 ----------
class FDlg:
    pass
def make_win():
    REG.clear(); MSGS.clear(); YESNO.clear(); NAMED.clear()
    w = ui_log._LogWindow(FTK, FTTK, FTK.messagebox, FTK.filedialog, None, None)
    return w
def btns(w): return [b for b in alive('Button', w.root)]
def btn_text(w): return [b._cfg.get('text') for b in btns(w)]
w = make_win()
bar = [b for b in btns(w) if b._cfg.get('text') == '닫기'][0].master
order = [(b._cfg.get('text')) for b in bar.children if b.wclass == 'Button']
check("현황 창 단추: [로그 저장] [전체 복사] ... [중단] [닫기] (중단이 닫기 바로 왼쪽, 처리 중에는 중단 사용 가능·닫기 사용 불가)",
      order == ['로그 저장', '전체 복사', '닫기', '중단'] and [b for b in btns(w) if b._cfg.get('text') == '중단'][0]._cfg.get('state') in (None, 'normal') and [b for b in btns(w) if b._cfg.get('text') == '닫기'][0]._cfg.get('state') == 'disabled', str(order))
stop_b = [b for b in btns(w) if b._cfg.get('text') == '중단'][0]
stop_run.clear(); YESNO[:] = [False]
stop_b._cfg['command']()
check("확인 질문에서 아니오 -> 중단 요청이 되지 않음", not stop_run.requested() and len([m for m in MSGS if m[0] == 'askyesno']) == 1 and stop_b._cfg.get('state') != 'disabled')
YESNO[:] = [True]
stop_b._cfg['command']()
ask = [m for m in MSGS if m[0] == 'askyesno'][-1]
check("예 -> 중단 요청됨: 단추 글자 '중단 요청됨'+사용 불가, 상태 글과 로그에 안내, 질문에 '현재 구간이 끝나면' 설명", stop_run.requested() and stop_b._cfg.get('text') == '중단 요청됨' and stop_b._cfg.get('state') == 'disabled' and '중단 요청됨' in w.status.get() and any('중단을 요청했습니다' in l for l in w.lines) and '구간이 끝나면' in ask[2], str((w.status.get(), ask)))
w._add_line(" [ 50.0%] (2/4) [A차 - 1799] 구간: x")
check("중단을 요청한 뒤 진행 줄이 나와도 상태 글이 '중단 요청됨 - ...' 으로 유지됨", w.status.get().startswith('중단 요청됨') and '2/4' in w.status.get(), w.status.get())
YESNO[:] = [True]; n0 = len([m for m in MSGS if m[0] == 'askyesno']); stop_b._cfg['command']()
check("이미 요청했다면 [중단]을 다시 눌러도 다시 묻지 않음", len([m for m in MSGS if m[0] == 'askyesno']) == n0)
w._on_close()
check("처리 중 [닫기]/창 닫기를 누르면 '처리가 끝난 뒤에 닫을 수 있습니다. 중간에 멈추려면 [중단]을 누르세요.' 안내", any(m[0] == 'showinfo' and '[중단]' in str(m[2]) for m in MSGS), str(MSGS[-1:]))
# finish: 실제로 중단된 경우
stop_run._STATE['triggered'] = True
SCRIPT[:] = [lambda w_=None: None]          # finish() 가 [닫기] 입력을 기다리며 부르는 단계(여기서는 곧바로 반환)
w.finish(1, 0, None, None)
close_b = [b for b in btns(w) if b._cfg.get('text') == '닫기'][0]
check("실제로 중단됐을 때 상태: '■ 사용자가 중단했습니다 - 성공 1건 / 스킵 0건 ...', 진행 막대는 100% 로 채우지 않음", w.status.get().startswith('■ 사용자가 중단했습니다') and '성공 1건 / 스킵 0건' in w.status.get() and w.progress['value'] != 100, w.status.get())
check("중단 뒤에도 현황 창은 닫히지 않고 [닫기]를 누를 때까지 기다리며(대기 단계 소비), [닫기]는 사용 가능·[중단]은 사용 불가", close_b._cfg.get('state') == 'normal' and stop_b._cfg.get('state') == 'disabled' and not w.root.destroyed and SCRIPT == [], str((close_b._cfg.get('state'), SCRIPT)))
# finish: 눌렀지만 이미 마지막 구간
stop_run.clear(); stop_run.request()
w2 = make_win(); SCRIPT[:] = [lambda w_=None: None]
w2.finish(6, 0, None, None)
check("눌렀지만 이미 마지막 구간이었던 경우: '작업 완료'에 안내가 덧붙고 100%", w2.status.get().startswith('✔ 작업 완료 - 성공 6건') and '이미 마지막 구간이라 모두 처리' in w2.status.get() and w2.progress['value'] == 100, w2.status.get())
# finish: 중단 요청 없음 / 오류
stop_run.clear(); w3 = make_win(); SCRIPT[:] = [lambda w_=None: None]
w3.finish(6, 0, None, None)
check("중단 없이 끝나면 예전과 같은 '✔ 작업 완료 - 성공 6건 / 스킵 0건'", w3.status.get() == '✔ 작업 완료 - 성공 6건 / 스킵 0건', w3.status.get())
stop_run.clear(); stop_run._STATE['triggered'] = True; w4 = make_win(); SCRIPT[:] = [lambda w_=None: None]
w4.finish(0, 0, 'Traceback...', None)
check("오류로 끝나면 중단 표시보다 오류 문구가 우선", w4.status.get().startswith('✖ 오류로 중단되었습니다'), w4.status.get())

# ---------- _open_log_window ----------
stop_run.request(); stop_run._STATE['triggered'] = True
class Hub:
    def attach(self, sink): self.sink = sink
REG.clear(); hub = Hub()
win = ui_log._open_log_window(hub)
check("새 처리를 시작하며 현황 창을 열 때 이전 중단 요청이 지워지고 감싸기가 되어 있음", win is not None and not stop_run.requested() and not stop_run.triggered() and getattr(engine.update_existing_logs, '_stop_wrapped', False))
# engine 이 없으면 install 은 False 이고 오류 없음
import builtins
real_import = builtins.__import__
def no_engine(name, *a, **k):
    if name == 'engine': raise ImportError('x')
    return real_import(name, *a, **k)
builtins.__import__ = no_engine
try: r = stop_run.install()
finally: builtins.__import__ = real_import
check("engine 을 불러올 수 없어도 install() 은 오류 없이 False", r is False)

print('\n결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})', file=sys.__stdout__)
sys.exit(0 if all(results) else 1)
