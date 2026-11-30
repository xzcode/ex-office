# SPDX-License-Identifier: MIT
"""Independent producer source overlay: ordinary data with passive modern
metadata, Word formatting outside the native profile, PPT speaker notes."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile,ZIP_DEFLATED
from lxml import etree as E
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Alignment,Font
from docx import Document
from pptx import Presentation
from pptx.util import Inches,Pt
from PIL import Image
import subprocess,sys
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG='http://schemas.openxmlformats.org/package/2006/relationships'
CT='http://schemas.openxmlformats.org/package/2006/content-types'
MC='http://schemas.openxmlformats.org/markup-compatibility/2006'
X='http://schemas.microsoft.com/office/spreadsheetml/'
def q(ns,n):return '{'+ns+'}'+n
def update(path,fn):
    with ZipFile(path) as z:parts={n:z.read(n) for n in z.namelist()}
    fn(parts)
    with ZipFile(path,'w',ZIP_DEFLATED) as z:
        for n,b in parts.items():z.writestr(n,b)
def get(parts,n):return E.fromstring(parts[n])
def put(parts,n,e):parts[n]=E.tostring(e,xml_declaration=True,encoding='UTF-8',standalone=True)
def unchanged(source,output,exceptions):
    with ZipFile(source) as a,ZipFile(output) as b:
        assert set(a.namelist())==set(b.namelist())
        for n in a.namelist():
            if n not in exceptions:assert a.read(n)==b.read(n),n
def run(directory):
    p=Path(directory).resolve();p.mkdir(parents=True,exist_ok=True)
    book=Workbook()
    for k,n in enumerate([96,62,87]):
        s=book.active if k==0 else book.create_sheet();s.title='Sheet '+str(k+1)
        s.sheet_format.baseColWidth=10;s.sheet_format.defaultRowHeight=16
        s.column_dimensions['A'].width=25.1640625
        for r in range(1,n+1):
            for c in range(1,7):
                v='Shared header' if c<=2 else r*10+c
                a=s.cell(r,c,v);a.font=Font(name='Arial',size=12,strike=True);a.alignment=Alignment(vertical='center',text_rotation=15)
                if c==3:a.number_format='#,##0'
    # Ordinary formula graph in a noncanonical producer package. A1 remains
    # the desktop smoke's string cell; C2 is a numeric cross-sheet input.
    book.worksheets[0]['D2']='=C2*2'
    book.worksheets[0]['E2']='=IF(D2=100,"OK","BAD")'
    book.worksheets[1]['C2']="='Sheet 1'!D2+1"
    book.worksheets[2]['C2']="='Sheet 2'!C2+1"
    book.save(p/'overlay.xlsx')
    def modern(parts):
        wb=get(parts,'xl/workbook.xml');ns={'mc':MC,'x15':X+'2010/11/main','x15ac':X+'2010/11/ac','xr':X+'2014/revision','xcalcf':X+'2018/calcfeatures'}
        n=E.Element(wb.tag,nsmap={**wb.nsmap,**ns})
        for k,v in wb.attrib.items():n.set(k,v)
        n.set(q(MC,'Ignorable'),'x15 xr xcalcf')
        for c in wb:n.append(c)
        alternate=E.Element(q(MC,'AlternateContent'));choice=E.SubElement(alternate,q(MC,'Choice'),Requires='x15')
        E.SubElement(choice,q(ns['x15ac'],'absPath'),url='/synthetic/')
        n.insert(1,alternate);n.insert(2,E.Element(q(ns['xr'],'revisionPtr'),revIDLastSave='0',documentId='Synthetic'))
        ext=E.SubElement(n,q(S,'extLst'));e=E.SubElement(ext,q(S,'ext'),uri='{140A7094-0E35-4892-8432-C4D2E57EDEB5}');E.SubElement(e,q(ns['x15'],'workbookPr'),chartTrackingRefBase='1')
        e=E.SubElement(ext,q(S,'ext'),uri='{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}');features=E.SubElement(e,q(ns['xcalcf'],'calcFeatures'))
        for name in ['RD','Single','LET_WF','LAMBDA_WF']:E.SubElement(features,q(ns['xcalcf'],'feature'),name='microsoft.com:'+name)
        put(parts,'xl/workbook.xml',n)
        strings=0
        for i in range(1,4):
            name=f'xl/worksheets/sheet{i}.xml';ws=get(parts,name)
            for cell in ws.iter(q(S,'c')):
                if cell.get('t')=='inlineStr':
                    inline=cell.find(q(S,'is'));assert inline.find(q(S,'t')).text=='Shared header';cell.remove(inline);cell.set('t','s');E.SubElement(cell,q(S,'v')).text='0';strings+=1
            E.SubElement(ws,q(S,'phoneticPr'),fontId='0',type='noConversion')
            put(parts,name,ws)
        sst=E.Element(q(S,'sst'),nsmap={None:S},count=str(strings),uniqueCount='1');si=E.SubElement(sst,q(S,'si'));E.SubElement(si,q(S,'t')).text='Shared header';E.SubElement(si,q(S,'phoneticPr'),fontId='0',type='noConversion')
        put(parts,'xl/sharedStrings.xml',sst)
        rel=get(parts,'xl/_rels/workbook.xml.rels');E.SubElement(rel,q(PKG,'Relationship'),Id='rIdOverlayShared',Type=R+'/sharedStrings',Target='sharedStrings.xml');put(parts,'xl/_rels/workbook.xml.rels',rel)
        ct=get(parts,'[Content_Types].xml');E.SubElement(ct,q(CT,'Override'),PartName='/xl/sharedStrings.xml',ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml');put(parts,'[Content_Types].xml',ct)
        styles=get(parts,'xl/styles.xml')
        normal=styles.find(q(S,'cellStyles')+'/'+q(S,'cellStyle'));normal.set('name','常规')
        for xf in [styles.find(q(S,'cellStyleXfs')+'/'+q(S,'xf')),styles.find(q(S,'cellXfs')+'/'+q(S,'xf'))]:
            if xf.find(q(S,'alignment')) is None:E.SubElement(xf,q(S,'alignment'),vertical='center')
        put(parts,'xl/styles.xml',styles)
    update(p/'overlay.xlsx',modern)
    word=Document();r=word.add_paragraph().add_run('Original text');r.bold=True;r.font.small_caps=True
    word.add_paragraph('Keep paragraph')
    multi=word.add_paragraph();r=multi.add_run('First ');r.bold=True;r.font.small_caps=True;r=multi.add_run('Second');r.italic=True
    word.save(p/'overlay.docx')
    deck=Presentation();image=p/'raster.png';Image.new('RGB',(40,20),(55,90,140)).save(image)
    for i in range(2):
        slide=deck.slides.add_slide(deck.slide_layouts[6]);box=slide.shapes.add_textbox(Inches(1),Inches(1),Inches(5),Inches(1))
        run=box.text_frame.paragraphs[0].add_run();run.text='Original text' if i==0 else 'Other slide';run.font.bold=True;run.font.size=Pt(24)
        slide.shapes.add_picture(str(image),Inches(6),Inches(1))
        slide.notes_slide.notes_text_frame.text='Speaker notes '+str(i+1)
        extra=slide.shapes.add_textbox(Inches(1),Inches(2.2),Inches(5),Inches(1))
        r=extra.text_frame.paragraphs[0].add_run();r.text='Alpha ';r.font.bold=True
        r=extra.text_frame.paragraphs[0].add_run();r.text='Beta';r.font.italic=True
        r=extra.text_frame.add_paragraph().add_run();r.text='Second paragraph';r.font.size=Pt(18)
        table=slide.shapes.add_table(1,2,Inches(1),Inches(4),Inches(4),Inches(1)).table
        table.cell(0,0).text='One\nTwo';table.cell(0,1).text='Other'
    deck.save(p/'overlay.pptx')
    subprocess.run(['node','--import','tsx','tests/office-source-overlay-interop.mjs',str(p)],check=True)
    x=load_workbook(p/'overlay-edited.xlsx')
    assert x.sheetnames==book.sheetnames and sum(s.max_row*s.max_column for s in x)==1470
    assert x.worksheets[0]['A1'].value=='Updated text' and x.worksheets[0]['B1'].value=='Shared header' and x.worksheets[1]['A1'].value=='Shared header'
    assert x.worksheets[0]['A1'].alignment.vertical=='center' and x.worksheets[0]['C2'].number_format=='#,##0'
    assert x.worksheets[0]['D2'].value=='=C2*2' and x.worksheets[1]['C2'].value=="='Sheet 1'!D2+1"
    assert x.worksheets[2]['C2'].value=="='Sheet 2'!C2+1"
    cached=load_workbook(p/'overlay-edited.xlsx',data_only=True)
    assert cached.worksheets[0]['C2'].value==50 and cached.worksheets[0]['D2'].value==100 and cached.worksheets[0]['E2'].value=='OK'
    assert cached.worksheets[1]['C2'].value==101 and cached.worksheets[2]['C2'].value==102
    a=x.worksheets[0]['A1'];b=x.worksheets[0]['B1']
    assert a.font.bold and a.font.italic and a.font.strike and a.font.name=='Calibri' and a.font.sz==14
    assert a.fill.fgColor.rgb=='FF165890' and a.font.color.rgb=='FF165890'
    assert a.alignment.horizontal=='right' and a.alignment.vertical=='center' and a.alignment.text_rotation==15 and a.alignment.wrap_text
    assert a.border.diagonalUp and a.border.diagonal.style=='mediumDashDot'
    assert a.number_format=='0.0000' and not b.font.bold and b.font.strike and b.font.name=='Arial'
    unchanged(p/'overlay.xlsx',p/'overlay-edited.xlsx',['xl/worksheets/sheet1.xml','xl/worksheets/sheet2.xml','xl/worksheets/sheet3.xml','xl/sharedStrings.xml','xl/styles.xml'])
    w=Document(p/'overlay-edited.docx');assert w.paragraphs[0].text=='Updated text' and w.paragraphs[0].runs[0].font.small_caps and w.paragraphs[0].runs[0].bold
    assert w.paragraphs[2].text=='FirXond'
    assert w.paragraphs[2].runs[0].font.small_caps and w.paragraphs[2].runs[0].bold and w.paragraphs[2].runs[1].italic
    unchanged(p/'overlay.docx',p/'overlay-edited.docx',['word/document.xml'])
    d=Presentation(p/'overlay-edited.pptx');assert d.slides[0].shapes[0].text=='Updated text' and d.slides[1].shapes[0].text=='Other slide'
    assert d.slides[0].notes_slide.notes_text_frame.text=='Speaker notes 1' and d.slides[1].notes_slide.notes_text_frame.text=='Speaker notes 2'
    extra=d.slides[0].shapes[2].text_frame
    assert extra.text=='AlXta\nNew paragraph' and extra.paragraphs[0].runs[0].font.bold and extra.paragraphs[0].runs[1].font.italic
    assert extra.paragraphs[1].runs[0].font.size==Pt(18)
    assert d.slides[0].shapes[3].table.cell(0,0).text=='One\nNew two' and d.slides[0].shapes[3].table.cell(0,1).text=='Other'
    unchanged(p/'overlay.pptx',p/'overlay-edited.pptx',['ppt/slides/slide1.xml'])
    print('Independent source-overlay readback: 1,470 cells, cross-sheet formula caches, append-only styles, Word/PPT cross-run replacements, tables/notes and unrelated parts preserved.')
if __name__=='__main__':
    if len(sys.argv)>1:run(sys.argv[1])
    else:
        with TemporaryDirectory(prefix='office-ex-source-overlay-') as d:run(d)
