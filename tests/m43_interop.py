# SPDX-License-Identifier: MIT
"""Independent openpyxl advanced chart authorship and native graph readback."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import subprocess
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, PieChart, AreaChart, DoughnutChart, ScatterChart, Reference, Series
from openpyxl.chart.label import DataLabelList
def title_text(t):
    return ''.join(r.t for p in t.tx.rich.p for r in (p.r or [])) if t else None
with TemporaryDirectory() as tmp:
    root=Path(tmp);wb=Workbook();s=wb.active;s.title='Sales'
    for row in [('Month','Revenue','Margin'),(1,20,2),(2,30,3),(3,50,5)]:s.append(row)
    wb.save(root/'plain.xlsx')
    def add(c,pos):
        c.add_data(Reference(s,min_col=2,min_row=1,max_row=4),titles_from_data=True)
        c.set_categories(Reference(s,min_col=1,min_row=2,max_row=4));s.add_chart(c,pos)
    b=BarChart();b.type='bar';b.x_axis.axPos='l';b.y_axis.axPos='b';b.title='Revenue by month';b.legend.position='b';b.dLbls=DataLabelList(showVal=True);add(b,'E1')
    a=AreaChart();a.x_axis.axPos='b';a.y_axis.axPos='l';a.title='Area';add(a,'E18')
    p=DoughnutChart();p.holeSize=65;p.title='Share';add(p,'E35')
    x=ScatterChart();x.scatterStyle='marker';x.x_axis.axPos='b';x.y_axis.axPos='l';x.x_axis.scaling.min=0;x.x_axis.scaling.max=4;x.x_axis.majorUnit=1
    ser=Series(Reference(s,min_col=2,min_row=1,max_row=4),Reference(s,min_col=1,min_row=2,max_row=4),title_from_data=True);ser.marker.symbol='circle';ser.marker.size=5;x.series.append(ser);s.add_chart(x,'E52')
    wb.save(root/'advanced-external.xlsx')
    # Unsupported non-linear axis must not be silently approximated.
    x.x_axis.scaling.logBase=10;wb.save(root/'unsupported.xlsx')
    subprocess.run(['node','--import','tsx','tests/m43-interop.mjs',str(root)],check=True)
    w=load_workbook(root/'external-properties.xlsx');sh=w.active;assert sh['B2'].value==25
    changed=sh._charts[0];assert isinstance(changed,BarChart) and changed.type=='bar' and title_text(changed.title)=='Changed title' and changed.legend.position=='t'
    assert changed.series[0].graphicalProperties.solidFill.srgbClr=='228844'
    w=load_workbook(root/'generated.xlsx');charts=w.active._charts
    assert len(charts)==8
    assert [type(c).__name__ for c in charts]==['BarChart','LineChart','PieChart','BarChart','AreaChart','DoughnutChart','ScatterChart','BarChart']
    assert charts[3].type=='bar' and charts[5].holeSize==65
    assert charts[6].x_axis.scaling.max==4 and charts[6].x_axis.majorUnit==1
    combined=charts[7];assert len(combined._charts)==2
    assert isinstance(combined._charts[1],LineChart)
    assert combined.y_axis.scaling.max==100 and combined._charts[1].y_axis.scaling.max==10
    assert combined._charts[1].y_axis.axId!=combined.y_axis.axId
    assert title_text(combined.title)=='combo'
    with ZipFile(root/'advanced-external.xlsx') as a,ZipFile(root/'external-edited.xlsx') as b:
        for name in a.namelist():
            if name.startswith(('xl/drawings/','xl/charts/')):assert a.read(name)==b.read(name),name
print('PASS M43 independent advanced chart import, native properties, all eight graph types and dual-axis readback')
