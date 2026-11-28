import docx, re
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
S="/home/claude/submissions/"
d=docx.Document()
sec=d.sections[0]; sec.page_width=Cm(21); sec.page_height=Cm(29.7)
for m in ("left_margin","right_margin","top_margin","bottom_margin"): setattr(sec,m,Cm(2.2))
st=d.styles["Normal"]; st.font.name="Times New Roman"; st.font.size=Pt(11)
st.element.rPr.rFonts.set(qn("w:eastAsia"),"Times New Roman")
def P(text="",bold=False,size=None,align=None,after=6,italic=False):
    p=d.add_paragraph(); p.paragraph_format.space_after=Pt(after)
    if align=="c": p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run(text); r.bold=bold; r.italic=italic
    if size: r.font.size=Pt(size)
    return p
def H(text,size=14):
    p=P(text,bold=True,size=size,after=6); p.paragraph_format.space_before=Pt(10); p.paragraph_format.keep_with_next=True
    r=p.runs[0]; r.font.color.rgb=RGBColor(0x10,0x2a,0x43); return p
def mono(text,size=8,fill="F3F6F9"):
    p=d.add_paragraph(); pf=p.paragraph_format; pf.line_spacing=1.0; pf.space_after=Pt(8)
    pPr=p._p.get_or_add_pPr(); sh=OxmlElement("w:shd"); sh.set(qn("w:val"),"clear"); sh.set(qn("w:fill"),fill); pPr.append(sh)
    lines=text.rstrip("\n").split("\n")
    for i,l in enumerate(lines):
        r=p.add_run(l); r.font.name="Courier New"; r.font.size=Pt(size)
        r._r.get_or_add_rPr().rFonts.set(qn("w:eastAsia"),"Courier New")
        if i<len(lines)-1: r.add_break()
def table(rows,widths,header):
    t=d.add_table(rows=1+len(rows),cols=len(header))
    t.autofit=False
    for col,w in zip(t.columns,widths): col.width=Cm(w)
    tw=OxmlElement("w:tblW"); tw.set(qn("w:w"),str(int(sum(widths)*567))); tw.set(qn("w:type"),"dxa")
    for old in t._tbl.tblPr.findall(qn("w:tblW")): t._tbl.tblPr.remove(old)
    t._tbl.tblPr.append(tw)
    b=OxmlElement("w:tblBorders")
    for e in ("top","left","bottom","right","insideH","insideV"):
        x=OxmlElement(f"w:{e}"); x.set(qn("w:val"),"single"); x.set(qn("w:sz"),"4"); x.set(qn("w:color"),"8CA3B8"); b.append(x)
    t._tbl.tblPr.append(b)
    lay=OxmlElement("w:tblLayout"); lay.set(qn("w:type"),"fixed"); t._tbl.tblPr.append(lay)
    for ri,row in enumerate([header]+rows):
        tr=t.rows[ri]; tr._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        if ri==0: tr._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
        for ci,val in enumerate(row):
            c=tr.cells[ci]; c.width=Cm(widths[ci])
            if ri==0:
                sh=OxmlElement("w:shd"); sh.set(qn("w:val"),"clear"); sh.set(qn("w:fill"),"DCE6F1"); c._tc.get_or_add_tcPr().append(sh)
            p=c.paragraphs[0]; p.paragraph_format.space_after=Pt(1); p.paragraph_format.line_spacing=1.0
            r=p.add_run(val)
            if False and ci==1 and ri>0: r.font.name="Courier New"; r.font.size=Pt(8); r._r.get_or_add_rPr().rFonts.set(qn("w:eastAsia"),"Courier New")
            else: r.font.size=Pt(9.5)
            if ri==0: r.bold=True
    P(after=4)

