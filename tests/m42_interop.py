# SPDX-License-Identifier: MIT
"""Independent bounded SpreadsheetML pivot authored from ECMA-376 structure.
openpyxl parses the output graph; no Microsoft Excel execution claim."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile, ZIP_DEFLATED
from xml.etree import ElementTree as E
from math import isclose
import subprocess
from openpyxl import Workbook, load_workbook
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P='http://schemas.openxmlformats.org/package/2006/relationships'
CT='http://schemas.openxmlformats.org/package/2006/content-types'
MIME='application/vnd.openxmlformats-officedocument.spreadsheetml.'
E.register_namespace('',NS);E.register_namespace('r',R)
def node(parent,tag,**attrs):
    return E.SubElement(parent,f'{{{NS}}}{tag}',{k:str(v) for k,v in attrs.items()})
def xml(e):
    return E.tostring(e,encoding='utf-8',xml_declaration=True)
def rel(kind,path,rid='rId1'):
    root=E.Element(f'{{{P}}}Relationships')
    E.SubElement(root,f'{{{P}}}Relationship',Id=rid,Type=R+'/'+kind,Target='/'+path)
    return xml(root)
def fixture(root):
    wb=Workbook();ws=wb.active;ws.title='Data'
    for row in [('Region','Amount'),('East',10),('West',20),('East',30)]:ws.append(row)
    report=wb.create_sheet('Report')
    for row in [('Region','Sum of Amount'),('East',40),('West',20),('Grand Total',60)]:report.append(row)
    report['D1']='=GETPIVOTDATA("Amount",A1)'
    report['D2']='=GETPIVOTDATA("Amount",A1,"Region","East")'
    wb.save(root/'ordinary.xlsx')
    # Independently construct the three standard native parts, with a
    # different cache ID, non-default part paths and relationship IDs.
    cp='xl/pivotCache/cacheIndependent.xml';rp='xl/pivotCache/recordsIndependent.xml';tp='xl/pivotTables/reportIndependent.xml'
    cache=E.Element(f'{{{NS}}}pivotCacheDefinition',{'{'+R+'}id':'rIdRecords','saveData':'1','refreshOnLoad':'0','enableRefresh':'1','createdVersion':'3','refreshedVersion':'3','minRefreshableVersion':'3','recordCount':'3'})
    cs=node(cache,'cacheSource',type='worksheet');node(cs,'worksheetSource',sheet='Data',ref='A1:B4')
    fields=node(cache,'cacheFields',count=2)
    f=node(fields,'cacheField',name='Region',numFmtId=0)
    si=node(f,'sharedItems',count=2,containsSemiMixedTypes=1,containsNonDate=1,containsString=1,containsBlank=0,containsMixedTypes=0,containsNumber=0,containsInteger=0)
    for item in ['East','West']:node(si,'s',v=item)
    f=node(fields,'cacheField',name='Amount',numFmtId=0)
    node(f,'sharedItems',count=0,containsSemiMixedTypes=0,containsNonDate=1,containsString=0,containsBlank=0,containsMixedTypes=0,containsNumber=1,containsInteger=1,minValue=10,maxValue=30)
    records=E.Element(f'{{{NS}}}pivotCacheRecords',count='3')
    for index,value in [(0,10),(1,20),(0,30)]:
        record=node(records,'r');node(record,'x',v=index);node(record,'n',v=value)
    table=E.Element(f'{{{NS}}}pivotTableDefinition',name='IndependentPivot',cacheId='7',dataCaption='Values',grandTotalCaption='Grand Total',rowGrandTotals='1',colGrandTotals='1',compact='0',compactData='0',outline='0',outlineData='0',showDrill='0',createdVersion='3',updatedVersion='3',minRefreshableVersion='3',rowHeaderCaption='Region')
    node(table,'location',ref='A1:B4',firstHeaderRow=0,firstDataRow=1,firstDataCol=1)
    pf=node(table,'pivotFields',count=2)
    def pf_attrs():return dict(showAll=0,defaultSubtotal=0,compact=0,outline=0,sortType='manual')
    f=node(pf,'pivotField',axis='axisRow',**pf_attrs());it=node(f,'items',count=2);node(it,'item',x=0);node(it,'item',x=1)
    node(pf,'pivotField',dataField=1,**pf_attrs())
    rf=node(table,'rowFields',count=1);node(rf,'field',x=0)
    ri=node(table,'rowItems',count=3)
    for idx in [0,1]:node(node(ri,'i',t='data'),'x',v=idx)
    node(node(ri,'i',t='grand'),'x')
    node(node(node(table,'colItems',count=1),'i'),'x')
    df=node(table,'dataFields',count=1);node(df,'dataField',name='Sum of Amount',fld=1,subtotal='sum',showDataAs='normal',baseField=-1,baseItem=1048832)
    node(table,'pivotTableStyleInfo',name='PivotStyleMedium9',showRowHeaders=1,showColHeaders=1,showRowStripes=0,showColStripes=0,showLastColumn=1)
    with ZipFile(root/'ordinary.xlsx') as z:parts={n:z.read(n) for n in z.namelist()}
    main=E.fromstring(parts['xl/workbook.xml']);caches=node(main,'pivotCaches');c=node(caches,'pivotCache',cacheId=7);c.set('{'+R+'}id','rIdIndependentCache')
    parts['xl/workbook.xml']=xml(main)
    wrels=E.fromstring(parts['xl/_rels/workbook.xml.rels']);E.SubElement(wrels,f'{{{P}}}Relationship',Id='rIdIndependentCache',Type=R+'/pivotCacheDefinition',Target='/'+cp);parts['xl/_rels/workbook.xml.rels']=xml(wrels)
    types=E.fromstring(parts['[Content_Types].xml'])
    for path,kind in [(cp,'pivotCacheDefinition'),(rp,'pivotCacheRecords'),(tp,'pivotTable')]:
        E.SubElement(types,f'{{{CT}}}Override',PartName='/'+path,ContentType=MIME+kind+'+xml')
    parts['[Content_Types].xml']=xml(types)
    parts.update({cp:xml(cache),rp:xml(records),tp:xml(table),'xl/pivotCache/_rels/cacheIndependent.xml.rels':rel('pivotCacheRecords',rp,'rIdRecords'),'xl/pivotTables/_rels/reportIndependent.xml.rels':rel('pivotCacheDefinition',cp),'xl/worksheets/_rels/sheet2.xml.rels':rel('pivotTable',tp)})
    def save(name):
        with ZipFile(root/name,'w',ZIP_DEFLATED) as z:
            for k,v in parts.items():z.writestr(k,v)
    save('independent.xlsx')
    table.set('showDrill','1');parts[tp]=xml(table);save('unsupported.xlsx')
    # Source fixture for independently reading an EX XLS generated filtered
    # cross-tab with a native page field and a numerical measure.
    w=Workbook();ws=w.active;ws.title='Sales'
    for row in [('Region','Product','Amount','Year'),('East','A',10,2025),('West','A',20,2025),('East','B',30,2025),('East','A',40,2026),('West','B',50,2026)]:ws.append(row)
    w.save(root/'plain.xlsx')
with TemporaryDirectory() as tmp:
    root=Path(tmp);fixture(root)
    independent=load_workbook(root/'independent.xlsx')
    assert len(independent['Report']._pivots)==1
    subprocess.run(['node','--import','tsx','tests/m42-interop.mjs',str(root)],check=True)
    for file,name,total in [('edited.xlsx','IndependentPivot',90),('generated.xlsx','SalesPivot',20)]:
        w=load_workbook(root/file);sheet=w['Report'];p=sheet._pivots[0]
        assert p.name==name and p.cache.cacheSource.type=='worksheet'
        assert p.cache.recordCount==(3 if file=='edited.xlsx' else 5)
        assert len(p.cache.cacheFields)==(2 if file=='edited.xlsx' else 4)
        assert len(p.cache.records.r)==p.cache.recordCount
        assert p.rowFields[0].x==0
        if file=='edited.xlsx':
            assert sheet['B4'].value==total and p.dataFields[0].subtotal=='sum'
            assert p.cache.cacheSource.worksheetSource.ref=='A1:B4'
            assert sheet['D1'].value=='=GETPIVOTDATA("Amount",A1)'
            cached=load_workbook(root/file,data_only=True)
            assert cached['Report']['D1'].value==90 and cached['Report']['D2'].value==70
            cached.close()
        else:
            assert sheet['D7'].value==total and p.dataFields[0].subtotal=='average'
            assert p.colFields[0].x==1 and p.pageFields[0].fld==3
            assert p.pageFields[0].item==0
            assert p.cache.cacheSource.worksheetSource.ref=='A1:D6'
print('PASS M42 independently authored native pivot import, refreshed source records, openpyxl native pivot/cache/fields readback and unsupported markup protection')
