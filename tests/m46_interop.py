# SPDX-License-Identifier: MIT
"""Independent native page-setup, titles, area and manual break readback."""
from pathlib import Path
from tempfile import TemporaryDirectory
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.pagebreak import Break
import subprocess
with TemporaryDirectory() as tmp:
    root=Path(tmp);w=Workbook();s=w.active;s.title='Sales, Q1'
    s.append(['Title','Amount','Total'])
    for i in range(2,9):s.append(['Row '+str(i),i,i*2])
    s.print_area='A1:C8';s.print_title_rows='1:1';s.print_title_cols='A:A'
    s.page_setup.paperSize=s.PAPERSIZE_A4;s.page_setup.orientation='landscape'
    s.sheet_properties.pageSetUpPr.fitToPage=True;s.page_setup.fitToWidth=1;s.page_setup.fitToHeight=0
    s.print_options.gridLines=True;s.print_options.headings=True
    s.oddHeader.center.text='Report &A';s.oddFooter.center.text='&P / &N'
    w.save(root/'external.xlsx')
    s.sheet_properties.pageSetUpPr.fitToPage=False;s.page_setup.fitToWidth=None;s.page_setup.fitToHeight=None;s.page_setup.scale=80
    s.row_breaks.append(Break(id=4));s.col_breaks.append(Break(id=2,max=1048575))
    w.save(root/'manual.xlsx')
    s.page_setup.blackAndWhite=True;w.save(root/'unsupported.xlsx')
    subprocess.run(['node','--import','tsx','tests/m46-interop.mjs',str(root)],check=True)
    old=load_workbook(root/'edited.xlsx').active;new=load_workbook(root/'changed.xlsx').active
    assert old['B2'].value==99 and old.sheet_properties.pageSetUpPr.fitToPage is True
    assert str(new.page_setup.paperSize)=='1' and new.page_setup.orientation=='portrait' and new.page_setup.scale==80
    assert not new.sheet_properties.pageSetUpPr.fitToPage
    assert new.print_title_rows=='$1:$1' and new.print_title_cols=='$A:$A'
    assert new.print_area=="'Sales, Q1'!$A$1:$C$8"
    assert new.row_breaks.brk[0].id==4 and new.col_breaks.brk[0].id==2
    assert new.oddFooter.center.text=='Page &P of &N' and new.print_options.gridLines
print('PASS M46 independent XLSX area, titles, page margins/setup, fit, manual breaks and header/footer readback')
