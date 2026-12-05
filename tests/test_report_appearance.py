import ast
import unittest
from pathlib import Path
from unittest.mock import Mock
ROOT=Path(__file__).resolve().parents[1]
class Tests(unittest.TestCase):
    def test_hidden_before_layout(self):
        s=(ROOT/'ui/ui_report_settings.py').read_text(encoding='utf-8')
        self.assertLess(s.index('win.withdraw()'),s.index('win.update_idletasks()'))
        self.assertLess(s.index('win.geometry('),s.index('schedule_titlebar(win)'))
    def test_single_reveal(self):
        s=(ROOT/'ui/report_titlebar.py').read_text(encoding='utf-8')
        tree=ast.parse(s); fn=next(n for n in tree.body if isinstance(n,ast.FunctionDef))
        env={'_style_titlebar':Mock()};exec(compile(ast.Module(body=[fn],type_ignores=[]),'helper','exec'),env)
        w=Mock();env['schedule_titlebar'](w)
        w.after.assert_not_called();w.bind.assert_not_called()
        w.after_idle.assert_called_once()
        w.after_idle.call_args.args[0]()
        env['_style_titlebar'].assert_called_once_with(w)
        self.assertEqual(w.attributes.call_args.args,('-alpha',1.0))
    def test_color_and_position(self):
        tree=ast.parse((ROOT/'ui/ui_report.py').read_text(encoding='utf-8'))
        n=next(n for n in ast.walk(tree) if isinstance(n,ast.Assign) and any(ast.unparse(t)=='self.btn_cancel' for t in n.targets))
        kw={k.arg:ast.unparse(k.value) for k in n.value.keywords}
        self.assertEqual(kw['bg'],repr('#E6E6E6'));self.assertEqual(kw['fg'],repr('#202020'))
        self.assertEqual(ast.unparse(n.value.args[0]),'progress_actions')
        self.assertEqual(kw['command'],'self.on_cancel')
    def test_syntax(self):
        for p in (ROOT/'ui').glob('*.py'):ast.parse(p.read_text(encoding='utf-8'))
if __name__=='__main__':unittest.main(verbosity=2)
