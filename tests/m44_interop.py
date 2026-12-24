# SPDX-License-Identifier: MIT
"""Independent protection metadata authorship and native openpyxl readback."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile, ZIP_DEFLATED
from xml.etree import ElementTree as E
import subprocess
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Protection
from openpyxl.utils.protection import hash_password
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    w=Workbook();s=w.active;s.title='Sales'
    s['A1']=10;s['B1']='=A1*2';s['C1']=3;s['A2']=4
    s['A1'].protection=Protection(locked=False);s['B1'].protection=Protection(hidden=True)
    s.protection.set_password('abc')
    w.security.lockStructure=True;w.security.set_workbook_password('xyz')
    w.save(root/'base.xlsx')
    with ZipFile(root/'base.xlsx') as z:parts={n:z.read(n) for n in z.namelist()}
    # Openpyxl does not model protectedRanges; author the native element
    # independently without borrowing an editor.
    path='xl/worksheets/sheet1.xml';raw=parts[path].decode()
    i=raw.index('/>',raw.index('<sheetProtection'))+2
    parts[path]=(raw[:i]+'<protectedRanges><protectedRange name="Input" sqref="A2:B2"/></protectedRanges>'+raw[i:]).encode()
    def save(file):
        with ZipFile(root/file,'w',ZIP_DEFLATED) as z:
            for k,v in parts.items():z.writestr(k,v)
    save('external.xlsx')
    parts[path]=parts[path].replace(b'formatCells="1"',b'formatCells="0"')
    save('unsupported.xlsx')
    subprocess.run(['node','--import','tsx','tests/m44-interop.mjs',str(root)],check=True)
    w=load_workbook(root/'edited.xlsx');s=w['Sales']
    assert s['A1'].value==25 and s['A2'].value==15 and s['B1'].value=='=A1*2'
    assert s.protection.sheet and s.protection.password==hash_password('abc')
    assert w.security.lockStructure and w.security.workbookPassword==hash_password('xyz')
    assert s['A1'].protection.locked is False and s['B1'].protection.hidden is True
    assert load_workbook(root/'edited.xlsx',data_only=True)['Sales']['B1'].value==50
    with ZipFile(root/'edited.xlsx') as z:
        e=E.fromstring(z.read(path));assert e.find('{'+NS+'}protectedRanges')[0].get('sqref')=='A2:B2'
    w=load_workbook(root/'reprotected.xlsx');s=w['Sales']
    assert s.protection.password==hash_password('new') and w.security.workbookPassword==hash_password('xyz')
    assert s['C1'].protection.locked is False
    with ZipFile(root/'reprotected.xlsx') as z:
        e=E.fromstring(z.read(path));assert e.find('{'+NS+'}protectedRanges')[0].get('sqref')=='A3'
print('PASS M44 independent workbook/sheet verifier and protection flags, allowed range, cell edits and native readback')
