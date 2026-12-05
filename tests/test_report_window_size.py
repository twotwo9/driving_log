import ast
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock
ROOT=Path(__file__).resolve().parents[1]
def method(file,name,env):
    t=ast.parse((ROOT/'ui'/file).read_text(encoding='utf-8'))
    n=next(n for n in ast.walk(t) if isinstance(n,ast.FunctionDef) and n.name==name)
    exec(compile(ast.Module(body=[n],type_ignores=[]),'test','exec'),env)
    return env[name]
class Tests(unittest.TestCase):
    def test_cancel_reset(self):
        obj=SimpleNamespace(running=True,_busy_states={},btn_run=Mock(),btn_cancel=Mock(),pb=Mock(),lbl_progress=Mock(),lbl_status=Mock(),log=Mock(),_close_when_done=False)
        box=Mock();fn=method('ui_report.py','_on_done',{'tk':SimpleNamespace(END='end'),'messagebox':box})
        fn(obj,None,'old.xlsx',True)
        obj.pb.config.assert_called_once_with(value=0,maximum=100)
        obj.lbl_progress.config.assert_called_once_with(text='0 / 0개 · 0.0%')
        box.showinfo.assert_not_called()
        self.assertIn('취소',obj.lbl_status.config.call_args.kwargs['text'])
    def test_apply_size(self):
        place=Mock();fn=method('ui_report.py','apply_window_size',{'_place_dialog':place})
        obj=SimpleNamespace(root='root',parent='parent',title_style={'window_width':1200,'window_height':800})
        fn(obj);place.assert_called_once_with('root','parent',1200,800)
    def test_default_size(self):
        place=Mock();fn=method('ui_report.py','apply_window_size',{'_place_dialog':place})
        fn(SimpleNamespace(root='r',parent='p',title_style={}))
        place.assert_called_once_with('r','p',1140,920)
    def test_tab_position_and_validation(self):
        s=(ROOT/'ui/ui_report_settings.py').read_text(encoding='utf-8')
        self.assertLess(s.index('box_window ='),s.index('self._tab_header(tab2'))
        self.assertIn('900 <= int(ww) <= 10000',s)
        self.assertIn('600 <= int(hh) <= 10000',s)
        self.assertIn('"window_width": int(ww)',s)
        self.assertIn('self.apply_window_size()',s)
    def test_persistence_and_syntax(self):
        u=(ROOT/'ui/ui_report.py').read_text(encoding='utf-8')
        self.assertIn('("window_width", 900)',u)
        self.assertIn('self.title_style[key] = value',u)
        self.assertIn('"title_style": dict(self.title_style)',u)
        for p in (ROOT/'ui').glob('*.py'):ast.parse(p.read_text(encoding='utf-8'))
if __name__=='__main__':unittest.main(verbosity=2)
