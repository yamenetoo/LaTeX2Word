#!/usr/bin/env python3
"""SBUK source-to-Word converter. No TeX execution or shell escape."""
import argparse, re, subprocess, pathlib, tempfile, json, os, unicodedata, collections, shutil, zipfile
import fitz
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.section import WD_SECTION_START, WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
P=pathlib.Path

def braces(s,i):
    while i<len(s) and s[i].isspace(): i+=1
    if i>=len(s) or s[i]!='{': raise ValueError('missing group near '+s[i:i+100])
    start=i+1; depth=1; i+=1
    while i<len(s):
        if s[i]=='\\' and i+1<len(s) and s[i+1] in '{}%': i+=2;continue
        if s[i]=='{':depth+=1
        if s[i]=='}':
            depth-=1
            if not depth:return s[start:i],i+1
        i+=1
    raise ValueError('unterminated group')

def expand(p,root,stack=()):
    if p in stack: raise ValueError('recursive include '+str(p))
    s=re.sub(r'(?<!\\)%[^\n]*','',p.read_text(encoding='utf-8'))
    def sub(m):
        q=p.parent/m[1].strip()
        if not q.suffix:q=q.with_suffix('.tex')
        if not q.exists():q=root/q.name
        if not q.exists():raise FileNotFoundError(q)
        return '\n'+expand(q,root,(*stack,p))+'\n'
    return re.sub(r'\\(?:input|include)\s*\{([^{}]+)\}',sub,s)

def remove_groups(s,cmd,n,optional=False):
    pat=re.compile(r'\\(?:'+cmd+r')(?![A-Za-z@])\*?')
    pos=0;out=[]
    for m in pat.finditer(s):
        if m.start()<pos:continue
        i=m.end()
        if optional:
            while i<len(s) and s[i].isspace():i+=1
            if i<len(s) and s[i]=='[':
                j=s.find(']',i); i=j+1 if j>=0 else i
        try:
            for _ in range(n):_,i=braces(s,i)
        except ValueError:continue
        out.append(s[pos:m.start()]);pos=i
    return ''.join(out)+s[pos:]

def unwrap_layout(s):
    # Scaled/resized tables must remain real tables, not disappear with the wrapper.
    pat=re.compile(r'\\(scalebox|resizebox|rotatebox)(?![A-Za-z])')
    offset=0
    while True:
        m=pat.search(s,offset)
        if not m:break
        try:
            i=m.end()
            for _ in range(2 if m[1]=='resizebox' else 1):_,i=braces(s,i)
            content,end=braces(s,i)
        except ValueError:offset=m.end();continue
        s=s[:m.start()]+content+s[end:];offset=m.start()
    return s

def clean(s):
    s=unwrap_layout(s)
    # Only remove typography/layout instructions, never mathematical commands.
    s=re.sub(r'\\titleformat\*\s*\{[^{}]*\}\s*\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}', '',s)
    s=re.sub(r'\\titleformat\{\\chapter\}\[display\].*?\[\\vfill\\clearpage\]', '',s,flags=re.S)
    s=re.sub(r'\\def\\justwords#1\{[^{}]*\}', '',s)
    s=re.sub(r'\\renewcommand\s*\{\\(?:algorithmic\w+|proofname)\}\s*\{\\(?:textbf|bf)\{[^{}]*\}\}', '',s)
    s=re.sub(r'\\renewcommand\\thechapter\{\\myabjad\{chapter\}\}', '',s)
    s=remove_groups(s,'addcontentsline',3)
    s=remove_groups(s,'setlength|setcounter|addtolength',2)
    s=remove_groups(s,'pagenumbering|pagestyle|thispagestyle|vspace|hspace|rule|newgeometry|bibliographystyle',1)
    s=re.sub(r'\\(?:vskip|hskip)\s*-?(?:\d+(?:\.\d*)?|\.\d+)\s*(?:pt|cm|mm|em|ex|in)', '',s)
    s=re.sub(r'\\hrule(?:\s+height\s*[-.\d]+\s*(?:pt|cm|mm))?', '',s)
    s=re.sub(r'\\(?:makeatletter|makeatother|filcenter|selectfont|latinfont|nastaliq|titr|cleardoublepage|clearpage|newpage|FloatBarrier|noindent|hfill|vfill|begingroup|endgroup|centering|smallskip|medskip|bigskip|dotfill|qedhere)\b','',s)
    s=remove_groups(s,'fontsize',2)
    s=re.sub(r'\\begin\{(?:LTR|RTL|latin|motivation|landscape)\}|\\end\{(?:LTR|RTL|latin|motivation|landscape)\}', '',s)
    s=s.replace(r'$\-$','‌').replace(r'\unskip','')
    s=re.sub(r'\\begin\{algorithm\}(?:\[[^]]*\])?',r'\\begin{quote}',s)
    s=s.replace(r'\end{algorithm}',r'\end{quote}')
    s=re.sub(r'\\begin\{algorithmic\}(?:\[[^]]*\])?', '',s).replace(r'\end{algorithmic}','')
    # Preserve algorithm text and argument-bearing lines.
    s=re.sub(r'\\(?:STATE|State)\b', '\n\n',s)
    for k,v in {'REQUIRE':'ورودی:','Require':'ورودی:','ENSURE':'خروجی:','Ensure':'خروجی:','FOR':'برای','For':'برای','IF':'اگر','If':'اگر','ELSE':'وگرنه','Else':'وگرنه','WHILE':'تا وقتی که','While':'تا وقتی که','RETURN':'بازگردان','Return':'بازگردان','Repeat':'تکرار','REPEAT':'تکرار','Until':'تا وقتی که','UNTIL':'تا وقتی که','EndFor':'پایان برای','ENDFOR':'پایان برای','ENDIF':'پایان اگر','EndIf':'پایان اگر','EndWhile':'پایان','ENDWHILE':'پایان','Function':'تابع','EndFunction':'پایان تابع','Comment':'توضیح:'}.items():
        s=re.sub(r'\\'+k+r'(?![A-Za-z])',lambda m:'\n\n'+v+' ',s)
    return s

def norm(s):return unicodedata.normalize('NFKC',s)
def crop_figures(pdf,figs,asset):
    dst=pdf.resolve_names()
    names=sorted((k for k in dst if k.startswith('figure.caption.')),key=lambda k:int(k.rsplit('.',1)[1]))
    if len(names)!=len(figs):raise ValueError(f'PDF/source figure mismatch: {len(names)} vs {len(figs)}')
    outputs=[]
    for i,(name,fig) in enumerate(zip(names,figs),1):
        a=dst[name]; page=pdf[a['page']]; top=page.rect.height-a['to'][1]
        next_y=min([page.rect.height-v['to'][1] for k,v in dst.items() if k.startswith(('figure.caption.','table.caption.','algorithm.')) and v['page']==a['page'] and page.rect.height-v['to'][1]>top+10]+[765])
        # Persian XeTeX subset sometimes maps ک to Greek glyph. Detect numbered caption line by normalized label.
        cand=[]
        for b in page.get_text('blocks'):
            if not(top+12 < b[1] < next_y):continue
            t=norm(b[4]).replace('\n','').replace(' ','')
            if re.search(r'[۰-۹0-9]+[−–-][۰-۹0-9]+ش.{0,3}',t) or re.search(r'ش.{0,2}ل[۰-۹0-9]+[−–-]',t):
                cand.append(b[1])
        if not cand:
            # find caption using the first broad text block after graphical objects
            dr=[d['rect'] for d in page.get_drawings() if top-2<=d['rect'].y0<next_y and d['rect'].y1<next_y]
            bottom=max([r.y1 for r in dr]+[top+20])
            bbs=[b[1] for b in page.get_text('blocks') if bottom-4<=b[1]<next_y and b[2]-b[0]>120]
            if not bbs:raise ValueError(f'caption not identified: figure {i}, PDF page {a["page"]+1}')
            cand=bbs
        bottom=min(cand)-1
        if bottom-top<20:raise ValueError(f'bad figure crop {i}: {top} {bottom}')
        # Crop original illustration, not caption; caption remains editable.
        clip=fitz.Rect(80,max(0,top-3),515,bottom)
        file=asset/f'figure_{i:03}.png'
        page.get_pixmap(matrix=fitz.Matrix(2.4,2.4),clip=clip,alpha=False).save(file)
        outputs.append((file,a['page']+1,round(top),round(bottom)))
    return outputs

def setel(parent,tag,attributes={}):
    el=parent.find(qn(tag))
    if el is None:el=OxmlElement(tag);parent.append(el)
    for k,v in attributes.items():el.set(qn(k),str(v))
    return el

def rtl(s): return sum(unicodedata.bidirectional(c) in ('R','AL') for c in s)>sum(unicodedata.bidirectional(c)=='L' for c in s)
def style_doc(d,font):
    for st in d.styles:
        if st.type not in (WD_STYLE_TYPE.PARAGRAPH,WD_STYLE_TYPE.CHARACTER):continue
        st.font.name='Times New Roman';st.font.size=Pt(12);st.font.color.rgb=RGBColor(0,0,0)
        rp=st.element.get_or_add_rPr()
        rf=setel(rp,'w:rFonts',{'w:ascii':'Times New Roman','w:hAnsi':'Times New Roman','w:cs':font,'w:eastAsia':font})
        for key in list(rf.attrib):
            if key.lower().endswith('theme'): del rf.attrib[key]
        setel(rp,'w:szCs',{'w:val':24})
        if st.type==WD_STYLE_TYPE.PARAGRAPH:
            f=st.paragraph_format;f.space_after=Pt(2);f.space_before=Pt(0);f.line_spacing=Pt(20);f.line_spacing_rule=WD_LINE_SPACING.AT_LEAST
            if st.name.startswith('Heading'):
                n=int(st.name.split()[-1]); st.font.size=Pt(24 if n==1 else 14);st.font.bold=True
                setel(rp,'w:szCs',{'w:val':48 if n==1 else 28})
                f.keep_with_next=True;f.space_before=Pt(10);f.space_after=Pt(5)
            if 'Caption' in st.name:st.font.size=Pt(10);setel(rp,'w:szCs',{'w:val':20});f.line_spacing=1.15
    for p in list(d.paragraphs)+[p for t in d.tables for row in t.rows for c in row.cells for p in c.paragraphs]:
        val=p.text
        dir=rtl(val)
        pp=p._p.get_or_add_pPr()
        setel(pp,'w:bidi',{'w:val':int(dir)})
        if p.alignment!=WD_ALIGN_PARAGRAPH.CENTER:
            p.alignment=WD_ALIGN_PARAGRAPH.RIGHT if dir else WD_ALIGN_PARAGRAPH.LEFT
        if p.style.name in ('Body Text','First Paragraph') and dir and len(val)>80 and not p._p.xpath('.//w:drawing'):
            p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY;p.paragraph_format.first_line_indent=Pt(20)
        for r in p.runs:
            rp=r._r.get_or_add_rPr()
            # LTR runs remain LTR; split direction must not flip math.
            if any(unicodedata.bidirectional(c)=='AL' for c in r.text):
                setel(rp,'w:rtl',{'w:val':1});setel(rp,'w:rFonts',{'w:cs':font,'w:ascii':'Times New Roman','w:hAnsi':'Times New Roman'})
            else:
                x=rp.find(qn('w:rtl'))
                if x is not None:rp.remove(x)
        if not p._p.xpath('.//w:drawing') and not p._p.xpath('.//m:oMath'):
            p.paragraph_format.line_spacing=Pt(20)
        if p._p.xpath('.//w:drawing'):
            p.alignment=WD_ALIGN_PARAGRAPH.CENTER;p.paragraph_format.first_line_indent=Pt(0);p.paragraph_format.keep_with_next=True
    for t in d.tables:
        t.autofit=True
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    p.paragraph_format.line_spacing=1.0;p.paragraph_format.space_before=Pt(0);p.paragraph_format.space_after=Pt(2)
                    for r in p.runs:r.font.size=Pt(9);setel(r._r.get_or_add_rPr(),'w:szCs',{'w:val':18})
    for s in d.sections:
        s.page_width=Cm(21);s.page_height=Cm(29.7);s.top_margin=s.bottom_margin=s.left_margin=s.right_margin=Cm(3);s.footer_distance=Cm(1.6);s.header_distance=Cm(1.4)
    d.settings.element.append(OxmlElement('w:mirrorMargins'))
    setel(d.settings.element,'w:updateFields',{'w:val':1})

def field(p,instr,result=''):
    r=p.add_run()
    for tag,a,txt in [('w:fldChar',{'w:fldCharType':'begin'},None),('w:instrText',{'xml:space':'preserve'},instr),('w:fldChar',{'w:fldCharType':'separate'},None),('w:t',{},result),('w:fldChar',{'w:fldCharType':'end'},None)]:
        e=OxmlElement(tag)
        for k,v in a.items():e.set(qn(k),v)
        e.text=txt;r._r.append(e)

def main():
    ap=argparse.ArgumentParser();ap.add_argument('source',type=P);ap.add_argument('-o','--output',type=P,required=True);ap.add_argument('--pdf',type=P);ap.add_argument('--compile',action='store_true',help='Compile trusted source locally using latexmk and XeLaTeX (no shell escape)');ap.add_argument('--bibliography',type=P,action='append',default=[],help='Optional external BibTeX bibliography for Pandoc citeproc');ap.add_argument('--csl',type=P,help='Optional citation style');ap.add_argument('--font',default='HM XZar');ap.add_argument('--work',type=P,default=P('conversion_work'));a=ap.parse_args()
    root=a.source.resolve().parent;work=a.work.resolve();work.mkdir(parents=True,exist_ok=True);asset=work/'assets';asset.mkdir(exist_ok=True)
    s=expand(a.source.resolve(),root)
    pre,body=s.split(r'\begin{document}',1);body=body.split(r'\end{document}',1)[0]
    if a.compile:
        if not shutil.which('latexmk'):raise SystemExit('Install latexmk and XeLaTeX from TeX Live/MiKTeX, or supply --pdf.')
        subprocess.run(['latexmk','-xelatex','-interaction=nonstopmode','-halt-on-error','-no-shell-escape',a.source.name],cwd=root,check=True)
    pdfpath=(a.pdf.resolve() if a.pdf else root/(a.source.stem+'.pdf'))
    if not pdfpath.is_file():raise SystemExit('Matching compiled PDF required; pass --pdf FILE or --compile.')
    pdf=fitz.open(pdfpath)
    figs=list(re.finditer(r'\\begin\{figure\}.*?\\end\{figure\}',body,re.S))
    crops=crop_figures(pdf,figs,asset)
    # Source captions and labels are left intact, illustration itself from the corresponding compiled page.
    def fsub(m):
        i=fsub.i;fsub.i+=1
        b=m[0]; c=b.find(r'\caption')
        if c<0:raise ValueError('missing caption')
        cap,end=braces(b,c+len(r'\caption'))
        label=re.search(r'\\label\{[^{}]*\}',b)
        path=crops[i][0].as_posix()
        return '\n\\begin{figure}\n\\includegraphics[width=0.88\\textwidth]{'+path+'}\n\\caption{'+cap+'}'+(label[0] if label else '')+'\n\\end{figure}\n'
    fsub.i=0
    body=re.sub(r'\\begin\{figure\}.*?\\end\{figure\}',fsub,body,flags=re.S)
    # Standalone chapter maps are on the page immediately after each chapter divider.
    ch=sorted((k,v) for k,v in pdf.resolve_names().items() if re.fullmatch(r'chapter\.\d+',k))
    def tree(m):
        i=tree.i;tree.i+=1
        page=pdf[ch[i][1]['page']+1]; path=asset/f'tree_{i+1}.png'
        bottom=min([b[1] for b in page.get_text('blocks') if b[2]-b[0]>300 and b[0]<100]+[758])-6
        page.get_pixmap(matrix=fitz.Matrix(2.4,2.4),clip=fitz.Rect(80,78,515,bottom)).save(path)
        return '\n\\includegraphics[width=0.95\\textwidth]{'+path.as_posix()+'}\n'
    tree.i=1
    body=re.sub(r'\\begin\{tikzpicture\}.*?\\end\{tikzpicture\}',tree,body,flags=re.S)
    # Resolve cover graphics and convert any remaining PDF asset.
    def image_sub(m):
        n=m[2];q=root/n
        candidates=[q] if q.is_file() else [p for p in root.rglob('*') if p.is_file() and (p.stem==n or p.name==n)]
        candidates=[p for p in candidates if p.suffix.lower() in ('.png','.jpg','.jpeg','.pdf')]
        if not candidates:return m[0]
        q=candidates[0]
        if q.suffix.lower()=='.pdf':
            path=asset/(q.stem+'.png');fitz.open(q)[0].get_pixmap(matrix=fitz.Matrix(2,2)).save(path);q=path
        return '\\includegraphics'+(m[1] or '')+'{'+q.as_posix()+'}'
    body=re.sub(r'\\includegraphics(\[[^]]*\])?\{([^{}]+)\}',image_sub,body)
    # Native citation text from the exact authored bibliography labels.
    bib={m[2]:m[1].strip('{}') for m in re.finditer(r'\\bibitem\[([^]]+)\]\{([^{}]+)\}',body)}
    def cites(m):
        ks=[k.strip() for k in m[2].split(',')]
        vals=[bib.get(k,k) for k in ks]
        mode=m[1]
        vals=[re.sub(r'\s*\((\d{4}[a-z]?)\)',r' (\1)',v) for v in vals]
        if mode=='citeauthor':return '؛ '.join(v.split(' (')[0] for v in vals)
        if mode=='citeyear':return '؛ '.join(re.search(r'\d{4}[a-z]?',v)[0] if re.search(r'\d{4}[a-z]?',v) else v for v in vals)
        if mode in ('citet','cite'):return '؛ '.join(vals)
        vals=[re.sub(r' \((\d{4}[a-z]?)\)',r'، \1',v) for v in vals]
        return ('('+'؛ '.join(vals)+')') if mode=='citep' else '؛ '.join(vals)
    if bib:body=re.sub(r'\\(citep|citet|cite|citealp|citeauthor|citeyear)\{([^{}]+)\}',cites,body)
    # Preserve glyphs and values using the source's actual macro definitions, not guessed substitutions.
    definitions=[]
    macros=(root/'macros.tex').read_text() if (root/'macros.tex').exists() else pre
    for line in macros.splitlines():
        if re.match(r'\\(?:providecommand|renewcommand|newcommand)\{\\[^{}]+\}',line):
            # math definitions before algorithm aliases; only zero-argument macros
            if '[1]' not in line and '[2]' not in line and not re.search(r'\\(?:STATE|REQUIRE|ENSURE|FOR|END|IF|REPEAT|RETURN)\b',line):
                definitions.append(re.sub(r'^\\(?:providecommand|renewcommand|newcommand)',r'\\newcommand',line))
    definitions+= [r'\newcommand{\rr}{\mathbb{R}}',r'\newcommand{\kk}{\mathcal{K}}',r'\newcommand{\lr}[1]{#1}',r'\newcommand{\rl}[1]{#1}',r'\newcommand{\LTRfootnote}[1]{\footnote{#1}}',r'\newcommand{\persiangloss}[2]{#1 — #2\par}',r'\newcommand{\englishgloss}[2]{#2 — #1\par}',r'\newcommand{\gu}[1]{«#1»}',r'\newcommand{\doi}[1]{doi: #1}']
    # Preserve theorem titles via the LaTeX reader.
    for e,n in [('theorem','قضیه'),('lemma','لم'),('definition','تعریف'),('proposition','حکم'),('corollary','نتیجه'),('example','مثال'),('remark','ملاحظه'),('assumption','فرض'),('problem','مسأله'),('hokm','حکم'),('prooff','برهان'),('namad','نمادگذاری'),('taz','تذکر'),('nok','نکته'),('yad','یادآوری'),('gharar','قرارداد')]:
        definitions.append('\\newtheorem{'+e+'}'+('[theorem]' if e not in ('theorem','taz','nok') else '')+'{'+n+'}'+('[chapter]' if e=='theorem' else ''))
    from numbering import preserve
    body,counts,refs=preserve(body)
    print('Numbered equations, figures, tables per chapter:',counts)
    body=body.replace(r'\tableofcontents','\n\nSBUKTOCMARKER\n\n')
    body=clean(body)
    # explicit bibliography heading
    body=body.replace(r'\begin{thebibliography}',r'\chapter*{مراجع}\begin{thebibliography}')
    # Pandoc parses references using link identifiers; preserve unknown labels rather than silently deleting.
    tex='\\documentclass{report}\n'+'\n'.join(definitions)+'\n\\begin{document}\n'+body+'\n\\end{document}'
    (work/'prepared.tex').write_text(tex,encoding='utf-8')
    cmd=['pandoc',str(work/'prepared.tex'),'-f','latex','-t','docx','--standalone','--number-sections','-o',str(a.output.resolve()),'--resource-path='+str(root)]
    if a.bibliography:
        cmd+=['--citeproc']+['--bibliography='+str(b.resolve()) for b in a.bibliography]
        if a.csl:cmd+=['--csl='+str(a.csl.resolve())]
    p=subprocess.run(cmd,capture_output=True,text=True,cwd=root);(work/'pandoc.log').write_text(p.stderr)
    print('pandoc exit:',p.returncode,p.stderr[-800:]);
    if p.returncode:raise SystemExit(p.returncode)
    d=Document(a.output);style_doc(d,a.font)
    from layout import apply_layout
    apply_layout(d,a.font)
    from refs import repair_refs
    print('Residual reference repair:',repair_refs(d,s.split(r'\begin{document}',1)[1]))
    d.save(a.output)
    print('Figures:',len(crops),'maps:',tree.i-1,'tables:',len(d.tables),'paragraphs:',len(d.paragraphs))
if __name__=='__main__':main()
