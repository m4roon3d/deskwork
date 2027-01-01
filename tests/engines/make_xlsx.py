import zipfile, io, struct, base64, shutil, os
import openpyxl
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import PatternFill, Font
from openpyxl.chart import BarChart, Reference
import sys
out=sys.argv[1].rstrip('/')+'/'
# --- base workbook
wb=openpyxl.Workbook(); ws=wb.active; ws.title='Sales'
ws.append(['Region','Product','Qty','Price','Total'])
import random; random.seed(7)
for i in range(60):
    q=random.randint(1,50); p=random.choice([12.5,40,99.9]); r=i+2
    ws.append([random.choice(['North','South','East','West']),random.choice(['Crate','Pallet','Drum']),q,p,f'=C{r}*D{r}'])
t=Table(displayName='tblSales',ref='A1:E61'); t.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True); ws.add_table(t)
ws.conditional_formatting.add('C2:C61',CellIsRule(operator='greaterThan',formula=['30'],fill=PatternFill('solid',bgColor='FFC7CE')))
s=wb.create_sheet('Summary'); s.append(['Region','Total'])
for r in ['North','South','East','West']: s.append([r,f'=SUMIFS(Sales!E2:E61,Sales!A2:A61,"{r}")'])
s['D1']='Lookup'; s['D2']='=INDEX(Sales!B2:B61,MATCH("East",Sales!A2:A61,0))'
ch=BarChart(); ch.add_data(Reference(s,min_col=2,min_row=1,max_row=5),titles_from_data=True); ch.set_categories(Reference(s,min_col=1,min_row=2,max_row=5)); s.add_chart(ch,'F2')
wb.save(out+'base.xlsx')
# --- Power Query + data model workbook: inject parts the way Excel stores them
M='''section Section1;

shared SalesClean = let
    Source = Excel.CurrentWorkbook(){[Name="tblSales"]}[Content],
    Typed = Table.TransformColumnTypes(Source,{{"Qty", Int64.Type}, {"Price", type number}}),
    Filtered = Table.SelectRows(Typed, each [Qty] > 10),
    Grouped = Table.Group(Filtered, {"Region"}, {{"Units", each List.Sum([Qty]), type number}})
in
    Grouped;
'''
b=io.BytesIO()
with zipfile.ZipFile(b,'w',zipfile.ZIP_DEFLATED) as z:
    z.writestr('[Content_Types].xml','<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="text/xml"/><Default Extension="m" ContentType="application/x-ms-m"/></Types>')
    z.writestr('Config/Package.xml','<?xml version="1.0" encoding="utf-8"?><Package xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><Version>2.72</Version><MinVersion>1.5.3296.0</MinVersion><Culture>en-US</Culture></Package>')
    z.writestr('Formulas/Section1.m',M)
pk=b.getvalue(); perm=b'<?xml version="1.0" encoding="utf-8"?><PermissionList><CanEvaluateFuturePackages>false</CanEvaluateFuturePackages><FirewallEnabled>true</FirewallEnabled></PermissionList>'
meta=b'<?xml version="1.0" encoding="utf-8"?><LocalPackageMetadataFile><Items/></LocalPackageMetadataFile>'
meta=struct.pack('<II',0,len(meta))+meta+struct.pack('<I',0)
blob=struct.pack('<I',0)+struct.pack('<I',len(pk))+pk+struct.pack('<I',len(perm))+perm+struct.pack('<I',len(meta))+meta+struct.pack('<I',0)
item=('<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">'+base64.b64encode(blob).decode()+'</DataMashup>').encode('utf-16')
conn='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><connection id="1" keepAlive="1" name="Query - SalesClean" description="Connection to the SalesClean query in the workbook." type="5" refreshedVersion="8" background="1" saveData="1"><dbPr connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=SalesClean;Extended Properties=&quot;&quot;" command="SELECT * FROM [SalesClean]"/></connection></connections>'
model=b'STREAM_STORAGE_SIGNATURE_)!@#$%^&*('+bytes(random.randrange(256) for _ in range(4096))   # opaque stand-in for Excel's model
src=zipfile.ZipFile(out+'base.xlsx')
with zipfile.ZipFile(out+'powerquery.xlsx','w',zipfile.ZIP_DEFLATED) as z:
    for n in src.namelist():
        d=src.read(n)
        if n=='[Content_Types].xml': d=d.replace(b'</Types>',b'<Default Extension="data" ContentType="application/vnd.openxmlformats-officedocument.model+data"/><Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/><Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/></Types>')
        if n=='xl/_rels/workbook.xml.rels': d=d.replace(b'</Relationships>',b'<Relationship Id="rIdC1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections" Target="connections.xml"/><Relationship Id="rIdM1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/powerPivotData" Target="model/item.data"/><Relationship Id="rIdX1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/></Relationships>')
        z.writestr(n,d)
    z.writestr('xl/connections.xml',conn); z.writestr('xl/model/item.data',model); z.writestr('customXml/item1.xml',item)
    z.writestr('customXml/itemProps1.xml','<?xml version="1.0" encoding="UTF-8" standalone="no"?><ds:datastoreItem ds:itemID="{11111111-2222-3333-4444-555555555555}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="http://schemas.microsoft.com/DataMashup"/></ds:schemaRefs></ds:datastoreItem>')
    z.writestr('customXml/_rels/item1.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>')

# --- macro workbook: the same workbook with a real VBA project (XlsxWriter's BSD-licensed example)
import pathlib
vba = pathlib.Path(sys.argv[2]).read_bytes()
src = zipfile.ZipFile(out + 'base.xlsx')
with zipfile.ZipFile(out + 'macros.xlsm', 'w', zipfile.ZIP_DEFLATED) as z:
    for n in src.namelist():
        d = src.read(n)
        if n == '[Content_Types].xml':
            d = d.replace(b'spreadsheetml.sheet.main+xml', b'XX').replace(b'application/vnd.openxmlformats-officedocument.XX', b'application/vnd.ms-excel.sheet.macroEnabled.main+xml')
            d = d.replace(b'</Types>', b'<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>')
        if n == 'xl/_rels/workbook.xml.rels':
            d = d.replace(b'</Relationships>', b'<Relationship Id="rIdV1" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>')
        z.writestr(n, d)
    z.writestr('xl/vbaProject.bin', vba)
