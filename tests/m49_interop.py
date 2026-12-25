# SPDX-License-Identifier: MIT
"""Independent XlsxWriter authorship and openpyxl cache/source readback."""
from pathlib import Path
from tempfile import TemporaryDirectory
from datetime import datetime, timedelta
from math import floor
import subprocess
import xlsxwriter
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel, WINDOWS_EPOCH, MAC_EPOCH

formulas=['=INDIRECT(B1)','=SUM(OFFSET(A1,1,0,2,1))','=INDIRECT("R[-2]C1",FALSE)','=NOW()','=TODAY()','=RAND()','=RANDBETWEEN(-2,2)','=C5+1']
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    for system in ['1900','1904']:
        with xlsxwriter.Workbook(root/f'source-{system}.xlsx',{'date_1904':system=='1904'}) as book:
            sheet=book.add_worksheet('Data')
            sheet.write_column('A1',[10,20,30])
            sheet.write('B1','A2')
            for i,(formula,cache) in enumerate(zip(formulas,[20,50,10,1.5,1,.5,0,2])):
                sheet.write_formula(i,2,formula,None,cache)
            book.add_worksheet('Other').write('A1','preserve')
    subprocess.run(['node','--import','tsx','tests/m49-interop.mjs',str(root)],check=True)
    for system in ['1900','1904']:
        path=root/f'edited-{system}.xlsx'
        with path.open('rb') as f:
            book=load_workbook(f,data_only=False)
            assert [book['Data'].cell(i+1,3).value for i in range(len(formulas))]==formulas
            assert book['Other']['A1'].value=='preserve'
            book.close()
        with path.open('rb') as f:
            book=load_workbook(f,data_only=True)
            v=[book['Data'].cell(i+1,3).value for i in range(len(formulas))]
            assert v[:3]==[300,320,10],v
            today=to_excel(datetime.now().replace(hour=0,minute=0,second=0,microsecond=0),WINDOWS_EPOCH if system=='1900' else MAC_EPOCH)
            assert v[4] in [today-1,today,today+1] and v[4]==floor(v[4])
            assert v[4]<=v[3]<v[4]+1 and 0<=v[5]<1 and -2<=v[6]<=2 and v[6]==int(v[6]) and v[7]==v[4]+1,v
            book.close()
    print('M49 independent XLSX source, edited references and volatile caches verified for both date systems')
