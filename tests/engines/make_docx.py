import docx, zipfile, re, sys
OUT=sys.argv[1].rstrip('/')+'/complex.docx'
from docx.shared import Pt, Cm
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
W=nsdecls('w')
d=docx.Document(); s=d.sections[0]
s.header.paragraphs[0].text='Quarterly logistics review'
fp=s.footer.paragraphs[0]; fp.add_run('Page '); fp._p.append(parse_xml(f'<w:fldSimple {W} w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'))
d.add_heading('Quarterly logistics review',0)
d.element.body.insert(1,parse_xml(f'<w:p {W}><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Contents</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'))
d.add_heading('Overview',1); p=d.add_paragraph('Freight cost '); r=p.add_run('fell'); r.bold=True; p.add_run(' this quarter.')
p._p.append(parse_xml(f'<w:ins {W} w:id="901" w:author="Reviewer" w:date="2027-01-01T10:00:00Z"><w:r><w:t xml:space="preserve"> Inserted text.</w:t></w:r></w:ins>'))
p._p.append(parse_xml(f'<w:del {W} w:id="902" w:author="Reviewer" w:date="2027-01-01T10:01:00Z"><w:r><w:delText xml:space="preserve"> Deleted text.</w:delText></w:r></w:del>'))
for t in ['Carriers','Lanes','Rates']: d.add_paragraph(t,style='List Number')
d.add_heading('Figures',2); t=d.add_table(4,4,style='Light Grid Accent 1')
for i,row in enumerate(t.rows):
    for j,c in enumerate(row.cells): c.text=f'R{i}C{j}'
t.cell(0,0).merge(t.cell(0,1)); t.cell(1,3).merge(t.cell(3,3))
q=d.add_paragraph('A paragraph with a comment.')
try: d.add_comment(q.runs, text='Please check this figure.', author='Reviewer', initials='R'); print('comment added')
except AttributeError: print('no comment support in python-docx')
d.element.body.insert(-1,parse_xml(f'<w:sdt {W}><w:sdtPr><w:alias w:val="Status"/><w:tag w:val="status"/><w:dropDownList><w:listItem w:displayText="Draft" w:value="Draft"/><w:listItem w:displayText="Final" w:value="Final"/></w:dropDownList></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Draft</w:t></w:r></w:p></w:sdtContent></w:sdt>'))
n=d.add_section(WD_SECTION.NEW_PAGE); n.orientation=WD_ORIENT.LANDSCAPE; n.page_width,n.page_height=n.page_height,n.page_width
d.add_heading('Landscape appendix',1); d.add_paragraph('Two columns of text. '*40)
n._sectPr.append(parse_xml(f'<w:cols {W} w:num="2" w:space="708"/>')) if n._sectPr.find(qn('w:cols')) is None else n._sectPr.find(qn('w:cols')).set(qn('w:num'),'2')
d.add_paragraph()._p.append(parse_xml(f'<w:r {W}><w:t>x = </w:t></w:r>'))
d.paragraphs[-1]._p.append(parse_xml('<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:f><m:num><m:r><m:t>a+b</m:t></m:r></m:num><m:den><m:r><m:t>c</m:t></m:r></m:den></m:f></m:oMath>'))
d.save(OUT)
# add a real footnote part
z=zipfile.ZipFile(OUT); P={n:z.read(n) for n in z.namelist()}; z.close()
ns='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
P['word/footnotes.xml']=(f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {ns}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Source: carrier invoices.</w:t></w:r></w:p></w:footnote></w:footnotes>').encode()
P['[Content_Types].xml']=P['[Content_Types].xml'].replace(b'</Types>',b'<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>')
P['word/_rels/document.xml.rels']=P['word/_rels/document.xml.rels'].replace(b'</Relationships>',b'<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>')
P['word/document.xml']=P['word/document.xml'].replace(b' this quarter.</w:t></w:r>',b' this quarter.</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r>',1)
with zipfile.ZipFile(OUT,'w',zipfile.ZIP_DEFLATED) as o:
    for n,b in P.items(): o.writestr(n,b)
