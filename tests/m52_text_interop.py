# SPDX-License-Identifier: MIT
"""Independently authored text/info formulas and native XLSX/XLS readback."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import json,subprocess
import xlsxwriter
from openpyxl import load_workbook
import xlrd
from xlrd.formula import func_defs
cases=[
 ('=ASC("ＡＢＣカタカナ")','ABCｶﾀｶﾅ','ABCｶﾀｶﾅ'),
 ('=JIS("ABCｶﾀｶﾅ")','ＡＢＣカタカナ','ＡＢＣカタカナ'),
 ('=DBCS("ABCｶﾀｶﾅ")','ＡＢＣカタカナ','ＡＢＣカタカナ'),
 ('=BAHTTEXT(A1)','หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน','ยี่สิบเอ็ดบาทยี่สิบห้าสตางค์'),
 ('=LENB(A2)',5,6),
 ('=LEFTB(A2,2)','Ex','Of'),
 ('=RIGHTB(A2,2)','el','ce'),
 ('=MIDB(A2,2,3)','xce','ffi'),
 ('=FINDB("c",A2)',3,5),
 ('=SEARCHB("C",A2)',3,5),
 ('=REPLACEB(A2,1,2,"A")','Acel','Afice'),
 ('=CELL("contents",A1)',1234,21.25),
]
with TemporaryDirectory() as tmp:
    root=Path(tmp);(root/'cases.json').write_text(json.dumps(cases,ensure_ascii=False),encoding='utf-8')
    for system in ['1900','1904']:
        with xlsxwriter.Workbook(root/f'source-{system}.xlsx',{'date_1904':system=='1904'}) as book:
            s=book.add_worksheet('Text');s.write('A1',1234);s.write('A2','Excel')
            for i,(formula,value,_) in enumerate(cases):s.write_formula(i,2,formula,None,value)
            book.add_worksheet('Other').write('A1','preserve')
    subprocess.run(['node','--import','tsx','tests/m52-text-interop.mjs',str(root)],check=True)
    for system in ['1900','1904']:
        src=root/f'source-{system}.xlsx';dst=root/f'edited-{system}.xlsx'
        a=load_workbook(src);b=load_workbook(dst);v=load_workbook(dst,data_only=True)
        for i,(formula,_,expected) in enumerate(cases,1):
            assert a['Text'].cell(i,3).value==b['Text'].cell(i,3).value,formula
            assert v['Text'].cell(i,3).value==expected,(formula,v['Text'].cell(i,3).value,expected)
        assert b['Other']['A1'].value=='preserve'
        a.close();b.close();v.close()
        with ZipFile(src) as before,ZipFile(dst) as after:
            assert set(before.namelist())==set(after.namelist())
            for name in before.namelist():
                if name not in ['xl/worksheets/sheet1.xml','xl/styles.xml','xl/sharedStrings.xml']:assert before.read(name)==after.read(name),name
    old=xlrd.open_workbook(root/'legacy.xls').sheet_by_index(0)
    for i,(formula,_,expected) in enumerate(json.loads((root/'legacy-cases.json').read_text(encoding='utf-8'))):
        assert old.cell_value(i,2)==expected,(formula,old.cell_value(i,2).value if hasattr(old.cell_value(i,2),'value') else old.cell_value(i,2),expected)
    ids=json.loads((root/'legacy-ids.json').read_text());assert len(ids)==10
    for name,identifier in ids.items():assert func_defs[identifier][0]==name,(name,identifier)
print('PASS M52f independent width/Thai/byte/CELL XLSX both date systems and ten native text BIFF8 IDs')
