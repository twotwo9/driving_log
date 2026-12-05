# -*- coding: utf-8 -*-
"""배치 변경 검사. 실행: python tests/test_report_layout.py"""
import ast
from pathlib import Path
import unittest
ROOT = Path(__file__).resolve().parents[1]

class LayoutTests(unittest.TestCase):
    def test_button_order(self):
        tree = ast.parse((ROOT/'ui/ui_report.py').read_text(encoding='utf-8'))
        found=[]
        for n in ast.walk(tree):
            if not isinstance(n,ast.Call) or not isinstance(n.func,ast.Attribute) or n.func.attr!='pack':
                continue
            ctor=n.func.value
            if not isinstance(ctor,ast.Call): continue
            text=next((k.value.value for k in ctor.keywords if k.arg=='text' and isinstance(k.value,ast.Constant)),None)
            side=next((k.value.value for k in n.keywords if k.arg=='side' and isinstance(k.value,ast.Constant)),None)
            if text in ('닫기','설정','💾 설정 저장'): found.append((n.lineno,text,side))
        found.sort()
        right=[text for _,text,side in found if side=='right']
        self.assertEqual(right,['닫기','💾 설정 저장','설정'])
        self.assertEqual(list(reversed(right)),['설정','💾 설정 저장','닫기'])
        self.assertEqual(len(found),3)

    def test_tab_order(self):
        tree=ast.parse((ROOT/'ui/ui_report_settings.py').read_text(encoding='utf-8'))
        tabs=[]
        for n in ast.walk(tree):
            if isinstance(n,ast.Call) and isinstance(n.func,ast.Attribute) and n.func.attr=='add' and isinstance(n.func.value,ast.Name) and n.func.value.id=='nb':
                text=next(k.value.value for k in n.keywords if k.arg=='text')
                tabs.append((n.lineno,text.strip()))
        tabs.sort()
        self.assertEqual([x[1] for x in tabs],['📊 열 너비 · 엑셀 결과','📑 엑셀 결과 항목','🎨 구역 제목 스타일 · 화면'])

    def test_restore_dispatch(self):
        tree=ast.parse((ROOT/'ui/ui_report_settings.py').read_text(encoding='utf-8'))
        restore=next(n for n in ast.walk(tree) if isinstance(n,ast.FunctionDef) and n.name=='restore')
        src=ast.unparse(restore)
        self.assertIn('elif idx == 1:',src)
        self.assertIn('excel_vars.values()',src)
        self.assertIn('yfrom_var.set',src)
        mapping=next(n.value for n in ast.walk(tree) if isinstance(n,ast.Assign) and any(isinstance(t,ast.Name) and t.id=='tab_names' for t in n.targets))
        self.assertEqual(ast.literal_eval(mapping),{0:'열 너비',1:'엑셀 결과 항목',2:'구역 제목 스타일'})

    def test_syntax(self):
        for f in ('ui_report.py','ui_report_settings.py'):
            ast.parse((ROOT/'ui'/f).read_text(encoding='utf-8'))

if __name__=='__main__': unittest.main(verbosity=2)
