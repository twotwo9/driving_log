import ast
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock
ROOT=Path(__file__).resolve().parents[1]

class Tests(unittest.TestCase):
    def test_syntax(self):
        for p in (ROOT/'ui').glob('*.py'):
            ast.parse(p.read_text(encoding='utf-8'))
    def test_dedicated_cancel_row(self):
        tree=ast.parse((ROOT/'ui/ui_report.py').read_text(encoding='utf-8'))
        assignment=next(n for n in ast.walk(tree) if isinstance(n,ast.Assign) and any(ast.unparse(t)=='self.btn_cancel' for t in n.targets))
        self.assertEqual(ast.unparse(assignment.value.func),'tk.Button')
        self.assertEqual(ast.unparse(assignment.value.args[0]),'progress_actions')
        args={k.arg:ast.unparse(k.value) for k in assignment.value.keywords}
        self.assertEqual(args['command'],'self.on_cancel')
        self.assertEqual(args['text'],repr('작업 취소'))
    def test_cancel_handler_preserved(self):
        tree=ast.parse((ROOT/'ui/ui_report.py').read_text(encoding='utf-8'))
        fn=next(n for n in ast.walk(tree) if isinstance(n,ast.FunctionDef) and n.name=='on_cancel')
        env={};exec(compile(ast.Module(body=[fn],type_ignores=[]),'handler','exec'),env)
        obj=SimpleNamespace(running=True,control=Mock(),btn_cancel=Mock(),lbl_status=Mock())
        env['on_cancel'](obj)
        obj.control.request_cancel.assert_called_once()
        obj.btn_cancel.config.assert_called_once_with(state='disabled')
    def test_schedule(self):
        tree=ast.parse((ROOT/'ui/report_titlebar.py').read_text(encoding='utf-8'))
        fn=next(n for n in tree.body if isinstance(n,ast.FunctionDef) and n.name=='schedule_titlebar')
        style=Mock();env={'apply_titlebar':style}
        exec(compile(ast.Module(body=[fn],type_ignores=[]),'schedule','exec'),env)
        w=Mock();env['schedule_titlebar'](w)
        self.assertEqual(w.after.call_count,2)
        w.after_idle.call_args.args[0]()
        style.assert_called_once_with(w)
        self.assertEqual(w.bind.call_args.kwargs['add'],'+')
    def test_settings_calls_scheduler(self):
        text=(ROOT/'ui/ui_report_settings.py').read_text(encoding='utf-8')
        self.assertIn('schedule_titlebar(win)',text)
        self.assertIn('from report_titlebar import schedule_titlebar',text)

if __name__=='__main__':unittest.main(verbosity=2)
