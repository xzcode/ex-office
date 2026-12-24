# SPDX-License-Identifier: MIT
"""Independent openpyxl authored conditional formatting and readback."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import subprocess
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, IconSetRule, FormulaRule, Rule
from openpyxl.styles import PatternFill, Font
from openpyxl.styles.differential import DifferentialStyle
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    book=Workbook();s=book.active;s.title='Data'
    for row,value in enumerate([0,25,50,75,100],1):
        for col in [1,2,3,5]:s.cell(row,col,value)
    s['D1']='Red';s['D2']='RED';s['D3']='Unique'
    cf=s.conditional_formatting
    cf.add('A1:A5',ColorScaleRule(start_type='min',start_color='FFFF0000',mid_type='percentile',mid_value=50,mid_color='FFFFFF00',end_type='max',end_color='FF00FF00'))
    cf.add('B1:B5',DataBarRule(start_type='min',end_type='max',color='FF0000FF',showValue=False,minLength=10,maxLength=90))
    cf.add('C1:C5',IconSetRule('3Arrows','percent',[0,33,67],showValue=True,reverse=True))
    cf.add('D1:D5',Rule(type='duplicateValues',dxf=DifferentialStyle(fill=PatternFill('solid',fgColor='FFFF0000'))))
    cf.add('D1:D5',Rule(type='uniqueValues',dxf=DifferentialStyle(font=Font(color='FF0000FF'))))
    cf.add('E1:E5',Rule(type='top10',rank=1,percent=False,bottom=False,dxf=DifferentialStyle(font=Font(bold=True))))
    cf.add('F1:F5',FormulaRule(formula=['$A1>=50'],fill=PatternFill('solid',fgColor='FF0000FF'),stopIfTrue=True))
    book.save(root/'conditional.xlsx')
    subprocess.run(['node','--import','tsx','tests/m41-interop.mjs',str(root)],check=True)
    def rules(path):
        w=load_workbook(path)
        return sorted([r for group in w.active.conditional_formatting._cf_rules.values() for r in group],key=lambda r:r.priority)
    original=rules(root/'conditional.xlsx');edited=rules(root/'edited.xlsx');changed=rules(root/'rule-edited.xlsx')
    assert [(r.type,r.priority) for r in original]==[(r.type,r.priority) for r in edited]
    assert load_workbook(root/'edited.xlsx').active['A1'].value==10
    assert edited[0].colorScale.cfvo[1].type=='percentile' and edited[0].colorScale.cfvo[1].val==50
    assert edited[1].dataBar.showValue is False
    assert edited[2].iconSet.reverse is True
    assert edited[6].formula==['$A1>=50']
    assert changed[0].colorScale.color[0].rgb[-6:]=='0000FF'
    assert changed[5].type=='expression' and changed[6].type=='top10'
    with ZipFile(root/'conditional.xlsx') as a,ZipFile(root/'edited.xlsx') as b:
        assert set(a.namelist())==set(b.namelist())
        for name in a.namelist():
            if name!='xl/worksheets/sheet1.xml':
                assert a.read(name)==b.read(name),name
print('PASS M41 independent seven advanced conditional rule types, native edits, priorities and unchanged package parts')
