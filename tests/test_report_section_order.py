import ast
import unittest
from pathlib import Path
P=Path(__file__).resolve().parents[1]/'ui/ui_report_settings.py'
class Tests(unittest.TestCase):
    def test_syntax(self):ast.parse(P.read_text(encoding='utf-8'))
    def test_section_order(self):
        s=P.read_text(encoding='utf-8')
        positions=[s.index(x) for x in ['box_window =','box_years =','box_color =','box_font =','box_prev =']]
        self.assertEqual(positions,sorted(positions))
        self.assertGreater(s.index('box_window ='),s.index('self._tab_header(tab2'))
    def test_settings_preserved(self):
        s=P.read_text(encoding='utf-8')
        for text in ['self.apply_window_size()','self.apply_year_range(ya, yb)','self.on_save(silent=True)','schedule_titlebar(win)']:
            self.assertIn(text,s)
if __name__=='__main__':unittest.main(verbosity=2)
