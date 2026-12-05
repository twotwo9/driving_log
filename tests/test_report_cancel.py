# -*- coding: utf-8 -*-
"""독립 검사: python tests/test_report_cancel.py (실제 Excel/Tk 불필요)."""
import ast
import os
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'core'))
from report_control import ReportControl, ReportCancelled, execute, checkpoint, commit

def function(path,name,env):
    tree=ast.parse((ROOT/path).read_text(encoding='utf-8'))
    node=next(n for n in ast.walk(tree) if isinstance(n,ast.FunctionDef) and n.name==name)
    exec(compile(ast.Module(body=[node],type_ignores=[]),str(path),'exec'),env)
    return env[name]

class Tests(unittest.TestCase):
    def test_cancel_before_run(self):
        c=ReportControl(); c.request_cancel(); fn=Mock()
        with self.assertRaises(ReportCancelled): execute(fn,c)
        fn.assert_not_called()
    def test_cancel_is_not_file_error(self):
        self.assertFalse(issubclass(ReportCancelled,Exception))
    def test_scope_reset(self):
        c=ReportControl(); c.request_cancel()
        with self.assertRaises(ReportCancelled): execute(lambda:None,c)
        checkpoint()
    def test_commit_finishes(self):
        c=ReportControl(); calls=[]
        def save():
            calls.append(c.request_cancel())
        execute(lambda:commit(save),c)
        self.assertEqual(calls,[False]); self.assertTrue(c.saved)
        self.assertFalse(c.request_cancel())
    def test_cancel_blocks_commit(self):
        c=ReportControl(); fn=Mock()
        def run():
            c.request_cancel(); commit(fn)
        with self.assertRaises(ReportCancelled): execute(run,c)
        fn.assert_not_called()
    def save_fn(self):
        import report_control as rc
        return function('core/logsheet_out.py','save_atomic',{'os':os,'stage':rc.stage,'checkpoint':rc.checkpoint,'commit':rc.commit})
    def test_cancel_after_temp_save(self):
        c=ReportControl(); fn=self.save_fn()
        with tempfile.TemporaryDirectory() as tmp:
            p=os.path.join(tmp,'out.xlsx'); Path(p).write_bytes(b'old')
            def save(path):
                Path(path).write_bytes(b'new'); c.request_cancel()
            with self.assertRaises(ReportCancelled): execute(lambda:fn(SimpleNamespace(save=save),p),c)
            self.assertEqual(Path(p).read_bytes(),b'old'); self.assertFalse(os.path.exists(p+'.tmp'))
    def test_normal_save(self):
        c=ReportControl(); fn=self.save_fn()
        with tempfile.TemporaryDirectory() as tmp:
            p=os.path.join(tmp,'out.xlsx')
            wb=SimpleNamespace(save=lambda f:Path(f).write_bytes(b'new'))
            execute(lambda:fn(wb,p),c)
            self.assertEqual(Path(p).read_bytes(),b'new'); self.assertTrue(c.saved)
    def test_failed_save_cleans_temp(self):
        fn=self.save_fn()
        with tempfile.TemporaryDirectory() as tmp:
            p=os.path.join(tmp,'out.xlsx'); Path(p).write_bytes(b'old')
            def save(path):
                Path(path).write_bytes(b'partial'); raise OSError('fail')
            with self.assertRaises(OSError): fn(SimpleNamespace(save=save),p)
            self.assertEqual(Path(p).read_bytes(),b'old'); self.assertFalse(os.path.exists(p+'.tmp'))
    def test_loop_checkpoints(self):
        for name in ('logsheet_run.py','logsheet_read.py','logsheet_out.py'):
            tree=ast.parse((ROOT/'core'/name).read_text(encoding='utf-8'))
            for n in ast.walk(tree):
                if isinstance(n,(ast.For,ast.While)):
                    self.assertEqual(ast.unparse(n.body[0]),'checkpoint()')
    def test_settings_titlebar(self):
        text=(ROOT/'ui/ui_report_settings.py').read_text(encoding='utf-8')
        self.assertIn('_style_titlebar(win)',text)
        self.assertIn('from winutil import _style_titlebar',text)
    def test_cancel_not_success(self):
        obj=SimpleNamespace(running=True,btn_run=Mock(),btn_cancel=Mock(),_busy_states={},_close_when_done=False,lbl_status=Mock(),log=Mock())
        mb=Mock()
        fn=function('ui/ui_report.py','_on_done',{'tk':SimpleNamespace(END='end'),'messagebox':mb})
        fn(obj,None,'old_existing.xlsx',True)
        mb.showinfo.assert_not_called(); self.assertFalse(obj.running)
        self.assertIn('취소',obj.lbl_status.config.call_args.kwargs['text'])
    def test_cancel_button_request(self):
        c=ReportControl(); obj=SimpleNamespace(running=True,control=c,btn_cancel=Mock(),lbl_status=Mock())
        fn=function('ui/ui_report.py','on_cancel',{})
        fn(obj); self.assertTrue(c.event.is_set())
    def test_percentage(self):
        import queue
        q=queue.Queue(); q.put(('progress',125,997,'test.xlsx'))
        obj=SimpleNamespace(q=q,pb=Mock(),lbl_progress=Mock(),lbl_status=Mock(),control=ReportControl(),root=Mock(),_poll=Mock())
        fn=function('ui/ui_report.py','_poll',{'queue':queue})
        fn(obj)
        self.assertIn('12.5%',obj.lbl_progress.config.call_args.kwargs['text'])
        self.assertIn('125 / 997',obj.lbl_progress.config.call_args.kwargs['text'])
    def test_preserve_tab_order(self):
        tree=ast.parse((ROOT/'ui/ui_report_settings.py').read_text(encoding='utf-8'))
        texts=[]
        for n in ast.walk(tree):
            if isinstance(n,ast.Call) and isinstance(n.func,ast.Attribute) and n.func.attr=='add' and isinstance(n.func.value,ast.Name) and n.func.value.id=='nb':
                texts.append((n.lineno,next(k.value.value for k in n.keywords if k.arg=='text')))
        texts=[s for _,s in sorted(texts)]
        self.assertIn('열 너비',texts[0]);self.assertIn('엑셀 결과 항목',texts[1]);self.assertIn('구역 제목',texts[2])

if __name__=='__main__': unittest.main(verbosity=2)
