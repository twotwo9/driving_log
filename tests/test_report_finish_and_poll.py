import ast
import queue
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock
ROOT=Path(__file__).resolve().parents[1]
SRC=(ROOT/'ui/ui_report.py').read_text(encoding='utf-8')
def method(name,env):
    node=next(n for n in ast.walk(ast.parse(SRC)) if isinstance(n,ast.FunctionDef) and n.name==name)
    exec(compile(ast.Module(body=[node],type_ignores=[]),'method','exec'),env)
    return env[name]
class Tests(unittest.TestCase):
    def obj(self):
        return SimpleNamespace(root=Mock(),running=True,_busy_states={},btn_run=Mock(),btn_cancel=Mock(),pb=Mock(),lbl_progress=Mock(),lbl_status=Mock(),log=Mock(),_close_when_done=False)
    def test_normal_reset(self):
        obj=self.obj();mb=Mock()
        f=method('_on_done',{'tk':SimpleNamespace(END='end'),'messagebox':mb,'C':SimpleNamespace(LOCKED_OUTPUT=False),'os':SimpleNamespace(path=SimpleNamespace(exists=lambda p:True))})
        f(obj,None,'out.xlsx')
        obj.pb.config.assert_called_once_with(value=0,maximum=100)
        obj.lbl_progress.config.assert_called_once_with(text='0 / 0개 · 0.0%')
        mb.showinfo.assert_called_once(); self.assertEqual(obj.last_output,'out.xlsx')
    def test_cancel_reset(self):
        obj=self.obj();mb=Mock()
        f=method('_on_done',{'tk':SimpleNamespace(END='end'),'messagebox':mb})
        f(obj,None,None,True)
        obj.pb.config.assert_called_once_with(value=0,maximum=100)
        mb.showinfo.assert_not_called()
    def test_poll_bounded_and_batched(self):
        q=queue.Queue()
        for i in range(251):q.put(('log','x'))
        obj=SimpleNamespace(q=q,log=Mock(),control=None,root=Mock(),_poll=Mock(),lbl_status=Mock(),_phase_since=0,_phase_text='파일A')
        f=method('_poll',{'queue':queue,'time':SimpleNamespace(monotonic=lambda:30.0),'tk':SimpleNamespace(END='end')})
        f(obj)
        self.assertEqual(q.qsize(),151)
        obj.log.insert.assert_called_once_with('end','x'*100)
        self.assertIn('30초',obj.lbl_status.config.call_args.kwargs['text'])
        self.assertEqual(obj.root.after.call_args.args[0],30)
    def test_progress_percentage(self):
        q=queue.Queue();q.put(('progress',125,997,'A.xlsx'))
        obj=SimpleNamespace(q=q,log=Mock(),control=None,root=Mock(),_poll=Mock(),lbl_status=Mock(),pb=Mock(),lbl_progress=Mock())
        f=method('_poll',{'queue':queue,'time':SimpleNamespace(monotonic=lambda:0.0),'tk':SimpleNamespace(END='end')})
        f(obj);self.assertIn('12.5%',obj.lbl_progress.config.call_args.kwargs['text'])
    def test_existing_features_retained(self):
        for text in ['window_width','window_height','progress_actions','bg="#E6E6E6"','self.control.request_cancel()','[파일 시간]']:
            self.assertIn(text,SRC)
        ast.parse(SRC)
if __name__=='__main__':unittest.main(verbosity=2)
