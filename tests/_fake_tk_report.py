# -*- coding: utf-8 -*-
"""_fake_tk_report.py - 통합 출력 창 시험용 가짜 tkinter (화면 없이 창 코드를 실행해 보기 위한 것)

install() 을 부르면 sys.modules 의 tkinter, tkinter.ttk, tkinter.messagebox, tkinter.filedialog, tkinter.colorchooser, tkinter.font,
tkinter.scrolledtext 를 가짜로 바꾼다. 가짜 위젯은 어떤 메서드를 불러도 오류 없이 지나가고, StringVar/BooleanVar 는 실제로 값을 기억한다.
messagebox 호출 기록은 messagebox.log 에 남는다. bind 로 연결한 함수는 위젯의 binds 사전에 남는다. (실제 화면 동작은 확인하지 못한다: 눈으로 확인할 부분은 README 의 확인 목록)
"""
import sys
import types


class FakeVar:
    def __init__(self, master=None, value=None, **kw):
        self.v = value
        self.cbs = []

    def get(self):
        return self.v

    def set(self, v):
        self.v = v
        for cb in list(self.cbs):
            cb()

    def trace_add(self, mode, cb):
        self.cbs.append(lambda: cb())


class StringVar(FakeVar):
    def __init__(self, master=None, value="", **kw):
        super().__init__(master, value)


class BooleanVar(FakeVar):
    def __init__(self, master=None, value=False, **kw):
        super().__init__(master, bool(value))


class FakeWidget:
    INTS = {"winfo_width": 1200, "winfo_height": 900, "winfo_reqwidth": 1100, "winfo_reqheight": 800, "winfo_rootx": 100,
            "winfo_rooty": 100, "winfo_x": 100, "winfo_y": 100, "winfo_screenwidth": 1920, "winfo_screenheight": 1080, "winfo_id": 1}

    def __init__(self, *a, **kw):
        self.kw = dict(kw)
        self.children = []
        self.binds = {}
        self.destroyed = False
        self._alpha = 1.0
        m = a[0] if a and isinstance(a[0], FakeWidget) else kw.get("master")
        if isinstance(m, FakeWidget):
            m.children.append(self)
        self.tv = kw.get("textvariable")
        self.command = kw.get("command")

    def __getattr__(self, name):
        if name.startswith("__"):
            raise AttributeError(name)
        if name in FakeWidget.INTS:
            return lambda *a, **k: FakeWidget.INTS[name]
        if name in ("winfo_ismapped", "winfo_exists"):
            return lambda *a, **k: True
        if name == "winfo_children":
            return lambda: list(self.children)
        if name == "winfo_class":
            return lambda: self.__class__.__name__
        if name == "winfo_toplevel":
            return lambda: self
        if name == "cget":
            return lambda key: self.kw.get(key, "")
        if name == "geometry":
            return lambda *a, **k: "1x1+0+0"
        if name == "index":
            return lambda *a: 0
        return lambda *a, **k: None

    def attributes(self, *a):
        if len(a) == 2 and a[0] == "-alpha":
            self._alpha = a[1]
        if a and a[0] == "-alpha" and len(a) == 1:
            return self._alpha
        return 1.0

    def get(self, *a):
        return self.tv.get() if self.tv is not None else self.kw.get("_value", "")

    def set(self, v):
        if self.tv is not None:
            self.tv.set(v)
        else:
            self.kw["_value"] = v

    def insert(self, *a):
        self.kw["_value"] = a[-1]

    def delete(self, *a):
        self.kw["_value"] = ""

    def config(self, **k):
        self.kw.update(k)

    configure = config

    def after(self, ms, fn=None, *a):
        return "after#"

    def wait_window(self, w=None):
        return None

    def destroy(self):
        self.destroyed = True

    def bind(self, seq=None, fn=None, add=None):
        if seq is not None and fn is not None:
            self.binds[seq] = fn
        return None

    def __setitem__(self, k, v):
        self.kw[k] = v

    def __getitem__(self, k):
        return self.kw.get(k)

    def select(self, *a):
        return 0


class _FakeFont(FakeWidget):
    """글꼴 이름으로 찾은 글꼴: cget('size') 는 10 을 돌려준다 (크기를 정수로 읽는 코드를 위해)"""

    def cget(self, key):
        return 10 if key == "size" else ""


def walk(widget):
    """위젯과 그 아래 모든 위젯을 차례로 돌려준다 (시험에서 단추/체크 칸을 찾을 때 쓴다)"""
    yield widget
    for ch in list(widget.children):
        yield from walk(ch)


def install():
    """가짜 tkinter 를 끼워 넣고 (tkinter 모듈, messagebox 모듈)을 돌려준다."""
    tk = types.ModuleType("tkinter")
    ttk = types.ModuleType("tkinter.ttk")
    for n in ("Label", "Button", "Entry", "Frame", "Canvas", "Scrollbar", "Checkbutton", "Text", "Listbox", "Spinbox", "Scale",
              "Radiobutton", "LabelFrame", "PanedWindow", "Menu", "Toplevel", "Tk"):
        setattr(tk, n, type(n, (FakeWidget,), {}))
    tk.StringVar, tk.BooleanVar = StringVar, BooleanVar
    tk.END, tk.TclError = "end", type("TclError", (Exception,), {})
    for n in ("Frame", "Label", "Button", "Entry", "Combobox", "Checkbutton", "Notebook", "Progressbar", "Separator", "Scrollbar",
              "Treeview", "Spinbox", "LabelFrame", "Labelframe", "Radiobutton"):
        setattr(ttk, n, type(n, (FakeWidget,), {}))
    ttk.Style = type("Style", (FakeWidget,), {"configure": lambda self, *a, **k: None, "map": lambda self, *a, **k: None})   # ttk.Style.configure("이름", ...)
    mb = types.ModuleType("tkinter.messagebox")
    mb.log = []
    for n, ret in (("showinfo", "ok"), ("showwarning", "ok"), ("showerror", "ok"), ("askyesno", True), ("askokcancel", True)):
        setattr(mb, n, (lambda nm, rv: (lambda *a, **k: (mb.log.append((nm, a, k)), rv)[1]))(n, ret))
    fd = types.ModuleType("tkinter.filedialog")
    for n in ("askopenfilename", "asksaveasfilename", "askdirectory"):
        setattr(fd, n, lambda *a, **k: "")
    cc = types.ModuleType("tkinter.colorchooser")
    cc.askcolor = lambda *a, **k: (None, None)
    font = types.ModuleType("tkinter.font")
    font.Font = type("Font", (FakeWidget,), {})
    font.nametofont = lambda n: _FakeFont()
    font.families = lambda *a: ["Malgun Gothic"]
    st = types.ModuleType("tkinter.scrolledtext")
    st.ScrolledText = type("ScrolledText", (FakeWidget,), {})
    tk.ttk, tk.messagebox, tk.filedialog, tk.colorchooser, tk.font, tk.scrolledtext = ttk, mb, fd, cc, font, st
    for name, mod in (("tkinter", tk), ("tkinter.ttk", ttk), ("tkinter.messagebox", mb), ("tkinter.filedialog", fd),
                      ("tkinter.colorchooser", cc), ("tkinter.font", font), ("tkinter.scrolledtext", st)):
        sys.modules[name] = mod
    return tk, mb
