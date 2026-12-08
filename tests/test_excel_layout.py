"""Regression checks for saved paper-outline workbooks; all artifacts are temporary."""
import copy
import importlib.util
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile, ZIP_DEFLATED
import xml.etree.ElementTree as ET

ROOT=Path(__file__).resolve().parents[1]
SCRIPTS=ROOT/'skills/scu-academic-ppt/scripts'
SPEC=importlib.util.spec_from_file_location('excel_contract',SCRIPTS/'excel_layout.py')
CONTRACT=importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(CONTRACT)
M=CONTRACT.M


class ExcelLayoutTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.modules=os.environ.get('PAPER_EXCEL_NODE_MODULES')
        cls.node=os.environ.get('PAPER_EXCEL_NODE') or shutil.which('node')
        if not cls.modules or not cls.node:
            raise unittest.SkipTest('Set PAPER_EXCEL_NODE_MODULES (and optionally PAPER_EXCEL_NODE) for Artifact Tool integration tests')
        cls.temp=tempfile.TemporaryDirectory(prefix='paper-excel-tests-')
        cls.addClassCleanup(cls.temp.cleanup)
        cls.work=Path(cls.temp.name)
        cls.data={
            'source':{'title':'格式回归验证输入（非科研结果）','url':'https://example.org/paper'},
            'goal':'三个研究点共同支撑的一个总体目标；仅用于格式验证。',
            'points':[
                {'id':f'P{i}','name':f'研究点{i}',
                 **{field:f'研究点{i}的{field}：用于检查归属，非论文结论。' for field in ('problem','prior','content','route','experiment','innovation')},
                 'refs':f'验证来源第{i}节'} for i in range(1,4)],
            'modules':[{'name':name,'claim':f'{name}的核心判断（格式验证）','detail':'这里的展开须归属于本部分；不表示已完成科学验证。'} for name in CONTRACT.LAYOUT['story']['modules']],
        }
        cls.source=cls.work/'content.json'
        cls.source.write_text(json.dumps(cls.data,ensure_ascii=False))
        cls.baseline=cls.work/'baseline.xlsx'
        result=subprocess.run([cls.node,str(SCRIPTS/'make_excel.mjs'),str(cls.source),str(cls.baseline),'--node-modules',cls.modules],capture_output=True,text=True,timeout=120)
        if result.returncode: raise RuntimeError(result.stdout+'\n'+result.stderr)
        with ZipFile(cls.baseline) as z: cls.parts={name:z.read(name) for name in z.namelist()}

    def setUp(self):
        self.destination=self.work/(self._testMethodName+'.xlsx')
        self.parts=dict(self.__class__.parts)

    def write(self):
        with ZipFile(self.destination,'w',ZIP_DEFLATED) as z:
            for name,data in self.parts.items():z.writestr(name,data)
        return self.destination

    def edit_sheet(self,number,edit):
        key=f'xl/worksheets/sheet{number}.xml'
        root=ET.fromstring(self.parts[key]); edit(root)
        self.parts[key]=ET.tostring(root)

    def errors(self):
        return CONTRACT.validate(self.write(),self.data)

    def test_saved_workbook_satisfies_contract(self):
        self.assertEqual(self.errors(),[])

    def test_renamed_original_column_is_rejected(self):
        def change(root):
            cell=CONTRACT.cells(root)['C7']; cell.set('t','str');cell.find(M+'v').text='问题'
        self.edit_sheet(1,change)
        self.assertTrue(any('原栏目' in e for e in self.errors()))

    def test_route_assigned_to_wrong_point_is_rejected(self):
        def change(root):
            a,b=(CONTRACT.cells(root)[ref] for ref in ('G8','G9'))
            for cell in (a,b):cell.set('t','str')
            a.find(M+'v').text,b.find(M+'v').text=b.find(M+'v').text,a.find(M+'v').text
        self.edit_sheet(1,change)
        self.assertTrue(any('不对应' in e for e in self.errors()))

    def test_missing_shared_goal_merge_is_rejected(self):
        def change(root):
            parent=root.find(M+'mergeCells')
            parent.remove(next(x for x in parent if x.get('ref')=='E8:E10'))
        self.edit_sheet(1,change)
        self.assertTrue(any('合并' in e for e in self.errors()))

    def test_independent_second_goal_is_rejected(self):
        def change(root):
            cell=CONTRACT.cells(root)['E9'];cell.set('t','str');ET.SubElement(cell,M+'v').text='另一个研究目标'
        self.edit_sheet(1,change)
        self.assertTrue(any('另设研究目标' in e for e in self.errors()))

    def test_goal_copy_instead_of_direct_link_is_rejected(self):
        def change(root):
            cell=CONTRACT.cells(root)['C6'];cell.remove(cell.find(M+'f'))
        self.edit_sheet(2,change)
        self.assertTrue(any('直接引用' in e for e in self.errors()))

    def test_changed_font_size_and_header_fill_are_rejected(self):
        key='xl/styles.xml';root=ET.fromstring(self.parts[key])
        for font in root.find(M+'fonts'):font.find(M+'sz').set('val','8')
        for fill in root.find(M+'fills'):
            color=fill.find(M+'patternFill/'+M+'fgColor')
            if color is not None:color.set('rgb','FFFF0000')
        self.parts[key]=ET.tostring(root)
        errors=self.errors()
        self.assertTrue(any('字号' in e for e in errors))
        self.assertTrue(any('表头颜色' in e for e in errors))

    def test_wrong_source_hyperlink_is_rejected(self):
        key='xl/worksheets/_rels/sheet1.xml.rels';root=ET.fromstring(self.parts[key])
        for node in root:
            if node.get('Id')=='rIdPaperSource':node.set('Target','https://example.org/wrong')
        self.parts[key]=ET.tostring(root)
        self.assertTrue(any('链接目标' in e for e in self.errors()))

    def test_invalid_input_stops_before_creating_a_workbook(self):
        for operation in ('per-point-goal','reordered-modules','missing-route','wrong-count'):
            with self.subTest(operation=operation):
                data=copy.deepcopy(self.data)
                if operation=='per-point-goal':data['points'][0]['goal']='不允许的独立目标'
                elif operation=='reordered-modules':data['modules'].reverse()
                elif operation=='missing-route':data['points'][1]['route']=''
                else:data['points'].pop()
                source=self.work/(operation+'.json');source.write_text(json.dumps(data))
                destination=self.work/(operation+'.xlsx')
                result=subprocess.run([self.node,str(SCRIPTS/'make_excel.mjs'),str(source),str(destination),'--node-modules',self.modules],capture_output=True,text=True,timeout=30)
                self.assertNotEqual(result.returncode,0)
                self.assertFalse(destination.exists())


if __name__=='__main__':unittest.main()
