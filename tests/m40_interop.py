# SPDX-License-Identifier: MIT
"""Independent openpyxl source and native data-validation readback."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from math import isclose
import subprocess
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    book=Workbook();sheet=book.active;sheet.title='Data'
    sheet['E1']='Red';sheet['E2']='Blue';sheet['E3']=7
    book.defined_names.add(DefinedName('Choices',attr_text='Data!$E$1:$E$3'))
    def rule(kind,area,f1,op=None,f2=None,**kw):
        v=DataValidation(type=kind,operator=op,formula1=f1,formula2=f2,allow_blank=True,showInputMessage=True,showErrorMessage=True,**kw)
        sheet.add_data_validation(v);v.add(area)
    rule('list','A1:A3','Choices',promptTitle='Color',prompt='Select a color',errorTitle='Invalid',error='Try again',errorStyle='warning',showDropDown=False)
    rule('whole','B1:B3','1','between','10')
    rule('decimal','C1:C3','0','greaterThan')
    rule('date','D1:D3','46023','greaterThanOrEqual')
    rule('time','F1:F3','0.25','greaterThanOrEqual')
    rule('textLength','G1:G3','10','lessThanOrEqual')
    rule('custom','H1:H3','H1>0')
    book.save(root/'external.xlsx')
    bad=Workbook();dv=DataValidation(type='custom',formula1='A1>0',showErrorMessage=True);bad.active.add_data_validation(dv);dv.add('A1');dv.add('A3');bad.save(root/'unsupported.xlsx')
    subprocess.run(['node','--import','tsx','tests/m40-interop.mjs',str(root)],check=True)
    old=load_workbook(root/'external.xlsx');new=load_workbook(root/'edited.xlsx')
    assert new['Data']['B2'].value==5 and new['Data']['C2'].value==4
    old_rules=old['Data'].data_validations.dataValidation;new_rules=new['Data'].data_validations.dataValidation
    assert len(new_rules)==7
    for a,b in zip(old_rules,new_rules):
        assert a.type==b.type and str(a.sqref)==str(b.sqref) and a.formula1==b.formula1 and a.formula2==b.formula2
        assert a.operator==b.operator and a.allowBlank==b.allowBlank and a.showErrorMessage==b.showErrorMessage
        if a.type=='list':
            assert b.prompt=='Updated input prompt' and b.showDropDown is True
            assert b.errorStyle=='warning' and b.error=='Try again'
        else:
            assert a.prompt==b.prompt
    with ZipFile(root/'external.xlsx') as a,ZipFile(root/'edited.xlsx') as b:
        assert set(a.namelist())==set(b.namelist())
        for name in a.namelist():
            if name not in ['xl/worksheets/sheet1.xml','xl/styles.xml']:
                assert a.read(name)==b.read(name),name
print('PASS M40 independent seven-type native validation, named list, atomic batch validation, metadata edit/readback and protected relative multi-area rule')
