# SPDX-License-Identifier: MIT
"""Independently authored shared/inline phonetic XML and native cache/font verification."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import subprocess
import xlsxwriter
from openpyxl import load_workbook
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
ET.register_namespace('',NS)
Q=lambda t:f'{{{NS}}}{t}'
def encode(node):
    return ET.tostring(node,encoding='utf-8',xml_declaration=True)
def annotation(node,reading,font_id):
    hint=ET.SubElement(node,Q('rPh'),{'sb':'0','eb':'2'})
    ET.SubElement(hint,Q('t')).text=reading
    ET.SubElement(node,Q('phoneticPr'),{'fontId':str(font_id),'type':'fullwidthKatakana','alignment':'center'})
def authored(path,system):
    original=path.with_name('base-'+system+'.xlsx')
    with xlsxwriter.Workbook(original,{'date_1904':system=='1904'}) as book:
        s=book.add_worksheet('Cities')
        s.write('A1','東京')
        s.write('A2','大阪')
        s.write_formula('C1','=PHONETIC(A1)',None,'トウキョウ')
        s.write_formula('C2','=PHONETIC(A2)',None,'オオサカ')
        s.write('E1','font marker',book.add_format({'font_name':'Noto Sans JP','font_size':6}))
        book.add_worksheet('Other').write('A1','unchanged')
    with ZipFile(original) as z:
        parts={n:z.read(n) for n in z.namelist()}
    styles=ET.fromstring(parts['xl/styles.xml'])
    fonts=styles.find(Q('fonts'))
    font_id=next(i for i,f in enumerate(fonts) if f.find(Q('name')).get('val')=='Noto Sans JP')
    assert font_id>0
    shared=ET.fromstring(parts['xl/sharedStrings.xml'])
    tokyo=next(si for si in shared if si.find(Q('t')).text=='東京')
    annotation(tokyo,'トウキョウ',font_id)
    sheet=ET.fromstring(parts['xl/worksheets/sheet1.xml'])
    osaka=next(c for c in sheet.iter(Q('c')) if c.get('r')=='A2')
    osaka.set('t','inlineStr');osaka.remove(osaka.find(Q('v')))
    inline=ET.SubElement(osaka,Q('is'));ET.SubElement(inline,Q('t')).text='大阪'
    annotation(inline,'オオサカ',font_id)
    shared.set('count',str(int(shared.get('count'))-1))
    parts['xl/sharedStrings.xml']=encode(shared);parts['xl/worksheets/sheet1.xml']=encode(sheet)
    with ZipFile(path,'w') as z:
        for n,b in parts.items():z.writestr(n,b)
def read_annotation(z,coord):
    sheet=ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
    c=next(c for c in sheet.iter(Q('c')) if c.get('r')==coord)
    if c.get('t')=='s':
        item=ET.fromstring(z.read('xl/sharedStrings.xml'))[int(c.find(Q('v')).text)]
    else:item=c.find(Q('is'))
    hint=item.find(Q('rPh'));pr=item.find(Q('phoneticPr'))
    font=ET.fromstring(z.read('xl/styles.xml')).find(Q('fonts'))[int(pr.get('fontId'))]
    return (item.find(Q('t')).text,hint.find(Q('t')).text,hint.get('sb'),hint.get('eb'),pr.get('type'),font.find(Q('name')).get('val'),float(font.find(Q('sz')).get('val')))
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    for system in ['1900','1904']:authored(root/f'source-{system}.xlsx',system)
    subprocess.run(['node','--import','tsx','tests/m52-phonetic-interop.mjs',str(root)],check=True)
    for system in ['1900','1904']:
        src=root/f'source-{system}.xlsx';dst=root/f'edited-{system}.xlsx'
        with ZipFile(src) as before,ZipFile(dst) as after:
            assert read_annotation(before,'A1')==('東京','トウキョウ','0','2','fullwidthKatakana','Noto Sans JP',6)
            assert read_annotation(after,'A1')==('東京','とうきょう','0','2','Hiragana','Noto Serif JP',7)
            assert read_annotation(after,'A2')==read_annotation(before,'A2')
            assert read_annotation(after,'A3')==read_annotation(before,'A2')
            old_sst=ET.fromstring(before.read('xl/sharedStrings.xml'))
            new_sst=ET.fromstring(after.read('xl/sharedStrings.xml'))
            assert [encode(si) for si in old_sst]==[encode(si) for si in new_sst]
            assert new_sst.get('count') is None
            assert new_sst.get('uniqueCount')==old_sst.get('uniqueCount')
            assert before.read('xl/worksheets/sheet2.xml')==after.read('xl/worksheets/sheet2.xml')
        w=load_workbook(dst);v=load_workbook(dst,data_only=True)
        assert w['Cities']['C1'].value=='=PHONETIC(A1)'
        assert w['Cities']['C3'].value=='=PHONETIC(A3)'
        assert v['Cities']['C1'].value=='とうきょう'
        assert v['Cities']['C2'].value==v['Cities']['C3'].value=='オオサカ'
        assert w['Cities']['A1'].value=='東京' and w['Other']['A1'].value=='unchanged'
        w.close();v.close()
print('PASS independently authored PHONETIC shared/inline XML, font remapping, both date systems and edited native caches')

