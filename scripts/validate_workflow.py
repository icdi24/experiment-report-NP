"""Run isolated regression fixtures for template routing and failure handling."""
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from PIL import Image
from build_report import build


class WorkflowTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.src, self.content, self.out = [self.root / p for p in ('input.docx', 'content.json', 'result.docx')]

    def run_build(self, doc, data):
        doc.save(self.src)
        self.content.write_text(json.dumps(data, ensure_ascii=False), encoding='utf-8')
        build(str(self.src), str(self.content), str(self.out))
        return Document(self.out)

    def test_plain_template_and_idempotence(self):
        d = Document()
        d.add_paragraph('实验：测量数据')
        d.add_paragraph('在这里填写分析')
        result = self.run_build(d, {'body': {'kind': 'document'}, 'answers': {'analysis': {'anchor': {'after': '在这里填写分析'}, 'text': ['分析结果']}}})
        self.assertEqual([p.text for p in result.paragraphs], ['实验：测量数据', '在这里填写分析', '分析结果'])
        with self.assertRaises(ValueError):
            build(str(self.out), str(self.content), str(self.root/'duplicated.docx'))

    def test_parts_and_multiline_prompts(self):
        d = Document()
        cell = d.add_table(rows=1, cols=1).cell(0, 0)
        for text in ['Part 1', '(1) 问题A', '输入示例', '输出示例', '(2) 问题B', 'Part 4', '(1) 接口题', '（iv）最后子项', '其他（例如感想、建议等等）']:
            cell.add_paragraph(text)
        result = self.run_build(d, {'answers': {q: {'text': [a]} for q,a in [('1.1','答案A'),('1.2','答案B'),('4.1','答案C')]}})
        text = [p.text for p in result.tables[0].cell(0,0).paragraphs]
        self.assertEqual(text[text.index('输出示例')+1], '答案A')
        self.assertEqual(text[text.index('（iv）最后子项')+1], '答案C')

    def test_nested_table_scope_and_image(self):
        d = Document()
        d.add_table(rows=2,cols=2).cell(0,0).text='测量表'
        cell=d.add_table(rows=1,cols=1).cell(0,0)
        cell.text='实验分析'
        cell.add_table(rows=2,cols=2).cell(0,0).text='测量表'
        pic=self.root/'plot.png'; Image.new('RGB',(120,80),'white').save(pic)
        result=self.run_build(d, {'body':{'table_index':1}, 'answers':{'data':{'anchor':{'after':'实验分析'},'text':['分析'],'images':[{'path':str(pic),'caption':'图1'}]}}, 'tables':[{'locate':'测量表','matrix':[['3.2']]}]})
        self.assertEqual(result.tables[0].cell(1,1).text,'')
        self.assertEqual(result.tables[1].cell(0,0).tables[0].cell(1,1).text,'3.2')
        self.assertEqual(len(result.inline_shapes),1)

    def test_missing_answer_rejected(self):
        d=Document(); d.add_paragraph('(1.1) A'); d.add_paragraph('(1.2) B')
        with self.assertRaises(ValueError):
            self.run_build(d, {'body':{'kind':'document'},'answers':{'1.1':{'text':['A']}}})
        self.assertFalse(self.out.exists())

    def test_missing_image_rejected(self):
        d=Document(); d.add_paragraph('(1.1) A')
        with self.assertRaises(FileNotFoundError):
            self.run_build(d, {'body':{'kind':'document'},'answers':{'1.1':{'images':[{'path':str(self.root/'absent.png')}]}}})
        self.assertFalse(self.out.exists())

    def test_explanations_follow_figures_and_extra(self):
        d=Document(); d.add_paragraph('(1.1) A'); d.add_paragraph('总结位置')
        pic=self.root/'plot.png'; Image.new('RGB',(120,80),'white').save(pic)
        result=self.run_build(d, {'body':{'kind':'document'},'require_image_explanations':True,
            'answers':{'1.1':{'anchor':{'after':'(1.1) A'},'images':[{'path':str(pic),'caption':'图1','explanation':['图1分析','图1结论']},
                                      {'path':str(pic),'caption':'图2','explanation':'图2分析'}]}},
            'extra':{'anchor':{'after':'总结位置'},'images':[{'path':str(pic),'caption':'图3','explanation':'图3分析'}]}})
        text=[p.text for p in result.paragraphs]
        self.assertTrue(text[1].endswith('图1\n图1分析\n图1结论'))
        self.assertTrue(text[2].endswith('图2\n图2分析'))
        self.assertTrue(text[-1].endswith('图3\n图3分析'))
        self.assertEqual(len(result.inline_shapes),3)
        self.assertTrue(result.paragraphs[1].paragraph_format.keep_together)

    def test_strict_explanation_gate(self):
        pic=self.root/'plot.png'; Image.new('RGB',(120,80),'white').save(pic)
        for value in [None,[], '', [' '],123]:
            with self.subTest(value=value):
                d=Document(); d.add_paragraph('(1.1) A')
                image={'path':str(pic),'caption':'图1'}
                if value is not None:image['explanation']=value
                with self.assertRaisesRegex(ValueError,'说明|explanation'):
                    self.run_build(d, {'body':{'kind':'document'},'require_image_explanations':True,
                        'answers':{'1.1':{'images':[image]}}})
                self.assertFalse(self.out.exists())

    def test_ambiguous_anchor_rejected(self):
        d=Document(); d.add_paragraph('填写'); d.add_paragraph('填写')
        with self.assertRaises(ValueError):
            self.run_build(d, {'body':{'kind':'document'},'answers':{'x':{'anchor':{'after':'填写'},'text':['答案']}}})

    def test_table_out_of_bounds_rejected(self):
        d=Document(); d.add_paragraph('填写'); d.add_table(rows=1,cols=1).cell(0,0).text='数据'
        with self.assertRaises(ValueError):
            self.run_build(d, {'body':{'kind':'document'},'answers':{'x':{'anchor':{'after':'填写'},'text':['答案']}},'tables':[{'locate':'数据','matrix':[['1']]}]})
        self.assertFalse(self.out.exists())

    def test_runner_stdin_and_failure_status(self):
        runner=Path(__file__).with_name('runner.py')
        src=self.root/'main.py'; src.write_text('print(input().upper())',encoding='utf-8')
        stdin=self.root/'stdin.txt'; stdin.write_text('hello\n',encoding='utf-8')
        out=self.root/'runs/output.txt'
        args=[sys.executable,str(runner),'--lang','python','--src',str(src),'--out',str(out),'--stdin',str(stdin)]
        self.assertEqual(subprocess.run(args,capture_output=True).returncode,0)
        self.assertEqual(out.read_text(encoding='utf-8').strip(),'HELLO')
        src.write_text('raise RuntimeError("failure")',encoding='utf-8')
        self.assertNotEqual(subprocess.run(args,capture_output=True).returncode,0)
        self.assertIn('failure',out.read_text(encoding='utf-8'))


if __name__ == '__main__':
    unittest.main(verbosity=2)
