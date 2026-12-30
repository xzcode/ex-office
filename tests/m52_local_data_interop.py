# SPDX-License-Identifier: MIT
"""Independent authored/read XLSX source and caches, not external Excel OLAP/COM execution."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import subprocess
import xlsxwriter
from openpyxl import load_workbook
C='"EXCUBE_Sales"'
def make(path,system):
    with xlsxwriter.Workbook(path,{'date_1904':system=='1904'}) as w:
        s=w.add_worksheet('Facts')
        for i,row in enumerate([['D:Region','D:Product','M:Sales','M:Target'],['East','A',10,12],['West','A',70,15],['East','B',30,25]]):s.write_row(i,0,row)
        s.write_row(0,5,['Member','Property','Value']);s.write_row(1,5,['[Region].&[East]','Manager','Jo'])
        s.write_row(0,9,['Name','Property','Member']);s.write_row(1,9,['Revenue',2,'[Measures].[Target]'])
        w.define_name('EXCUBE_Sales','=Facts!$A$1:$D$4')
        w.define_name('EXCUBE_Sales_PROPERTIES','=Facts!$F$1:$H$2')
        w.define_name('EXCUBE_Sales_KPI','=Facts!$J$1:$L$2')
        s=w.add_worksheet('Cache');s.write_row(0,0,['Topic1','Value']);s.write_row(1,0,['Price',12])
        w.define_name('EXRTD_Market','=Cache!$A$1:$B$4')
        s=w.add_worksheet('Report')
        formulas=[
          (f'=CUBEMEMBER({C},"[Region].&[East]","East region")','East region'),
          (f'=CUBESET({C},"[Region].Members","All regions",2,"[Measures].[Sales]")','All regions'),
          ('=CUBESETCOUNT(B1)',2),
          (f'=CUBERANKEDMEMBER({C},B1,1)','West'),
          (f'=CUBEVALUE({C},A1,"[Measures].[Sales]")',40),
          (f'=CUBEMEMBERPROPERTY({C},A1,"Manager")','Jo'),
          (f'=CUBEKPIMEMBER({C},"Revenue",2,"Goal")','Goal'),
          (f'=CUBEVALUE({C},A1,G1)',37),
          ('=RTD("EXOffice.LocalFeed","","Market","Price")',12)]
        for i,(source,value) in enumerate(formulas):s.write_formula(0,i,source,None,value)
        w.add_worksheet('Untouched').write('A1','preserve')
with TemporaryDirectory() as tmp:
    root=Path(tmp)
    for system in ['1900','1904']:
        make(root/f'source-{system}.xlsx',system)
        with xlsxwriter.Workbook(root/f'external-{system}.xlsx',{'date_1904':system=='1904'}) as w:
            s=w.add_worksheet();s.write_formula('A1','=RTD("Other.COM","","Topic")',None,99)
            s.write_formula('A2','=CUBEVALUE("ThisWorkbookDataModel","[Measures].[Sales]")',None,42)
    subprocess.run(['node','--import','tsx','tests/m52-local-data-interop.mjs',str(root)],check=True)
    for system in ['1900','1904']:
        src=root/f'source-{system}.xlsx';dst=root/f'edited-{system}.xlsx'
        old=load_workbook(src);new=load_workbook(dst);cache=load_workbook(dst,data_only=True)
        assert new['Report']['I1'].value=='=RTD("EXOffice.LocalFeed","","Market","Price")'
        assert [new['Report'].cell(1,c).value for c in range(1,10)]==[old['Report'].cell(1,c).value for c in range(1,10)]
        assert [cache['Report'].cell(1,c).value for c in range(1,10)]==['East region','All regions',2,'West',40,'Jo','Goal',37,55]
        assert new['Cache']['B2'].value==55 and new['Untouched']['A1'].value=='preserve'
        assert set(old.defined_names)==set(new.defined_names)
        old.close();new.close();cache.close()
        with ZipFile(src) as a,ZipFile(dst) as b:
            assert a.read('xl/worksheets/sheet4.xml')==b.read('xl/worksheets/sheet4.xml')
            assert not any('connections.xml' in n for n in b.namelist())
print('PASS independent authored XLSX local CUBE/RTD formulas and cache preservation, both date systems, unsupported external provider guards')

