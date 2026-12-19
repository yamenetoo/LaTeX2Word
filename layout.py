"""Word-specific layout for the SBUK thesis template."""
import re
from copy import deepcopy
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.enum.style import WD_STYLE_TYPE

def setel(parent,tag,attributes={}):
    el=parent.find(qn(tag))
    if el is None:el=OxmlElement(tag);parent.append(el)
    for k,v in attributes.items():el.set(qn(k),str(v))
    return el

def size(p,pt,bold=None,font=None):
    for r in p.runs:
        r.font.size=Pt(pt);r.font.color.rgb=RGBColor(0,0,0)
        rp=r._r.get_or_add_rPr()
        setel(rp,'w:szCs',{'w:val':pt*2})
        if bold is not None:
            r.bold=bold;setel(rp,'w:bCs',{'w:val':int(bold)})
        if font:setel(rp,'w:rFonts',{'w:cs':font})

def prefix(p,string):
    r=p.add_run(string);idx=1 if p._p.pPr is not None else 0
    p._p.remove(r._r);p._p.insert(idx,r._r)
    setel(r._r.get_or_add_rPr(),'w:rtl',{'w:val':1})

def new_after(p,text='',style=None):
    x=OxmlElement('w:p');p._p.addnext(x);q=Paragraph(x,p._parent)
    if style:q.style=style
    if text:q.add_run(text)
    return q

def page(p):p.paragraph_format.page_break_before=True
def center(p):
    p.alignment=A.CENTER;p.paragraph_format.first_line_indent=Pt(0)
    setel(p._p.get_or_add_pPr(),'w:bidi',{'w:val':1})

def set_field(p,instr,result=''):
    r=p.add_run()
    for tag,a,txt in [('w:fldChar',{'w:fldCharType':'begin'},None),('w:instrText',{'xml:space':'preserve'},instr),('w:fldChar',{'w:fldCharType':'separate'},None),('w:t',{},result),('w:fldChar',{'w:fldCharType':'end'},None)]:
        e=OxmlElement(tag)
        for k,v in a.items():e.set(qn(k),v)
        e.text=txt;r._r.append(e)

def change_first_number(p,replacement):
    for r in p.runs:
        if re.match(r'^\s*\d+(?:\.\d+)*\s*$',r.text):
            r.text=replacement;return
        if re.match(r'^\s*\d+(?:\.\d+)*\s*\t',r.text):
            r.text=re.sub(r'^\s*\d+(?:\.\d+)*\s*\t',replacement,r.text);return
    if p.runs and re.match(r'^\d+',p.runs[0].text):
        p.runs[0].text=re.sub(r'^\d+(?:\.\d+)*\s*',replacement,p.runs[0].text)

def apply_layout(d,font):
    ps=d.paragraphs
    if not ps or 'بسم' not in ps[0].text or not any('SBUKTOCMARKER' in p.text for p in ps):return
    first=next(i for i,p in enumerate(ps) if p.style.name=='Heading 1' and re.match(r'^1\s',p.text))
    toc=next(p for p in ps if p.text=='SBUKTOCMARKER')
    # The initial SBUK form has thirty-four fixed paragraphs; act on the known markers.
    def find(s): return next((i for i,p in enumerate(ps[:first]) if s in p.text),None)
    sig=find('دانشگاه شهید باهنر کرمان\n دانشکده')
    ethics=find('به نام خدا')
    student=find('تعهدنامه')
    ded=find('تقدیم به')
    front=[i for i in [1, (sig-1 if sig else None),ethics,(student-1 if student else None),ded] if i is not None]
    for i in front:page(ps[i])
    center(ps[0]);size(ps[0],26,True);ps[0].paragraph_format.space_before=Pt(280)
    for p in ps[1:(sig-1 if sig else 8)]:
        center(p);size(p,15);p.paragraph_format.space_before=Pt(8);p.paragraph_format.space_after=Pt(8);p.paragraph_format.line_spacing=1.1
        p.paragraph_format.keep_with_next=False
    ps[1].paragraph_format.space_before=Pt(12)
    if len(ps)>3:
        size(ps[3],17,True)
        bd=setel(ps[3]._p.get_or_add_pPr(),'w:pBdr')
        for s in ('top','bottom'):setel(bd,'w:'+s,{'w:val':'double','w:sz':8,'w:space':7,'w:color':'000000'})
    if sig is not None:
        for i in (sig-1,sig):
            center(ps[i]);ps[i].paragraph_format.keep_with_next=True
        size(ps[sig],14,True)
        for p in ps[sig+1:ethics or sig+7]:
            p.paragraph_format.line_spacing=Pt(14);p.paragraph_format.space_after=Pt(4);size(p,11)
    if ethics is not None and student is not None:
        center(ps[ethics]);size(ps[ethics],16,True)
        for p in ps[ethics+1:student-1]:
            size(p,10,None,'IranNastaliq');p.paragraph_format.line_spacing=Pt(13);p.paragraph_format.space_after=Pt(2);p.alignment=A.RIGHT
    if student:
        center(ps[student-1]);center(ps[student]);size(ps[student],16,True)
        ps[student].paragraph_format.space_after=Pt(8)
        for p in ps[student+1:ded or student+3]:
            size(p,11);p.paragraph_format.line_spacing=Pt(14);p.paragraph_format.space_after=Pt(3);p.alignment=A.RIGHT
    if ded:
        center(ps[ded]);size(ps[ded],18,True);ps[ded].paragraph_format.space_before=Pt(200)
        center(ps[ded+1]);size(ps[ded+1],15)
    for p in ps[:first]:
        if p.style.name=='Heading 1':
            page(p);size(p,16,True);center(p);p.paragraph_format.space_after=Pt(16)
    for i in range(next((i for i,p in enumerate(ps) if 'تشکر و قدردانی' in p.text),34),first):
        p=ps[i]
        if p.style.name!='Heading 1' and p.text!='SBUKTOCMARKER':
            p.paragraph_format.line_spacing=Pt(16);p.paragraph_format.space_after=Pt(1)
            if i>ps.index(toc):size(p,11)
    # Section 1 preliminary pagination; section 2 main numbering restarts at 1.
    d.add_section(WD_SECTION_START.NEW_PAGE)
    br=d.paragraphs[-1];ps[first]._p.addprevious(br._p)
    frontsect,bodysect=d.sections[:2]
    for sec,start,fmt in [(frontsect,1,'arabicAbjad'),(bodysect,1,'decimal')]:
        setel(sec._sectPr,'w:pgNumType',{'w:start':start,'w:fmt':fmt})
        sec.footer.is_linked_to_previous=False
        p=sec.footer.paragraphs[0];p.alignment=A.CENTER;set_field(p,' PAGE ','1')
        sec.different_first_page_header_footer=(sec is frontsect)
    frontsect.first_page_footer.is_linked_to_previous=False
    # Chapter headings on separate divider pages.
    chapter=0;fig=0;tab=0
    names=['','اول','دوم','سوم','چهارم','پنجم','ششم','هفتم']
    for i,p in enumerate(ps[first:],first):
        if p.style.name=='Heading 1':
            page(p);center(p);p.paragraph_format.keep_with_next=False
            m=re.match(r'^(\d+)\s',p.text)
            if m:
                chapter=int(m[1]);fig=tab=0
                change_first_number(p,'فصل '+names[chapter]+':\n' if chapter<len(names) else 'فصل '+str(chapter)+':\n')
                for run in p.runs:
                    if run.text=='\t':run.text=''
                p.paragraph_format.space_before=Pt(215);p.paragraph_format.space_after=Pt(0)
                size(p,24,True)
                if i+1<len(ps):page(ps[i+1])
                if i==first:p.paragraph_format.page_break_before=False
            else:
                size(p,20,True);p.paragraph_format.space_before=Pt(15);p.paragraph_format.keep_with_next=True
        elif p.style.name in ('Heading 4','Heading 5'):
            if p.style.name=='Heading 5':
                change_first_number(p,'')
                p.style='Body Text';size(p,12,True);p.paragraph_format.keep_with_next=True
        elif p.style.name=='Image Caption':
            fig+=1
            if chapter:prefix(p,f'شکل {chapter}-{fig}: ')
            center(p);size(p,10);p.paragraph_format.keep_with_next=False
        elif p.style.name=='Table Caption':
            tab+=1
            if chapter and not p.text.startswith('جدول '):pass
            center(p);size(p,10)
    # Do not let an oversized illustration move the next page out of range.
    for shape in d.inline_shapes:
        if shape.height>Cm(20):
            ratio=Cm(20)/shape.height;shape.height=Cm(20);shape.width=int(shape.width*ratio)
        if shape.width>Cm(15):
            ratio=Cm(15)/shape.width;shape.width=Cm(15);shape.height=int(shape.height*ratio)
    for ti,t in enumerate(d.tables):
        if ti==0 and len(t.columns)==5 and any('سمت' in c.text for c in t.rows[0].cells):
            setel(t._tbl.tblPr,'w:bidiVisual',{'w:val':1})
            borders=setel(t._tbl.tblPr,'w:tblBorders')
            for k in ('top','bottom','left','right','insideH','insideV'):setel(borders,'w:'+k,{'w:val':'single','w:sz':4,'w:color':'000000'})
            for row in t.rows:
                for c in row.cells:
                    for p in c.paragraphs:
                        center(p);size(p,9);p.paragraph_format.line_spacing=Pt(12)
        tw=setel(t._tbl.tblPr,'w:tblW',{'w:w':5000,'w:type':'pct'})
        total=sum(c.width or 0 for c in t.columns)
        if total>Cm(15):
            for c in t.columns:
                old=c.width;c.width=int(old*Cm(15)/total)
            for row in t.rows:
                for c in row.cells:
                    if c.width:c.width=int(c.width*Cm(15)/total)
    # Native Word TOC field, with a cached heading list (page numbers computed in Word).
    toc.clear();toc.add_run('فهرست مطالب');center(toc);size(toc,16,True);page(toc)
    toc.paragraph_format.space_after=Pt(16)
    headings=[p for p in ps if p.style.name in ('Heading 1','Heading 2','Heading 3')]
    fieldp=new_after(toc);setel(fieldp._p.get_or_add_pPr(),'w:bidi',{'w:val':1})
    r=fieldp.add_run();b=OxmlElement('w:fldChar');b.set(qn('w:fldCharType'),'begin');r._r.append(b)
    e=OxmlElement('w:instrText');e.set(qn('xml:space'),'preserve');e.text=' TOC \\o "1-3" \\h \\z \\u ';r._r.append(e)
    e=OxmlElement('w:fldChar');e.set(qn('w:fldCharType'),'separate');r._r.append(e)
    last=fieldp
    for p in headings:
        level=int(p.style.name[-1])
        name='TOC '+str(level)
        if name not in d.styles:d.styles.add_style(name,WD_STYLE_TYPE.PARAGRAPH)
        st=d.styles[name];st.base_style=d.styles['Normal'];st.font.size=Pt(11)
        setel(st.element.get_or_add_rPr(),'w:szCs',{'w:val':22})
        st.paragraph_format.space_after=Pt(2);st.paragraph_format.line_spacing=1.1
        label=p.text.strip().replace('\n',' ').replace('\t',' ')
        last=new_after(last,label,name);last.alignment=A.RIGHT
        last.paragraph_format.right_indent=Cm((level-1)*0.45);last.paragraph_format.line_spacing=Pt(14)
        setel(last._p.get_or_add_pPr(),'w:bidi',{'w:val':1});size(last,11,level==1)
    r=last.add_run();e=OxmlElement('w:fldChar');e.set(qn('w:fldCharType'),'end');r._r.append(e)
