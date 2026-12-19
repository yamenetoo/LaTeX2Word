"""Preserve original chapter-relative equation/float numbers and algorithm captions."""
import re,collections
from pathlib import Path
from convert import braces

def preserve(s):
    # Split into chapters, preserving starred frontmatter exactly.
    parts=re.split(r'(\\chapter\s*\{)',s)
    # Number chapter scopes by unstarred chapter starts.
    ch=0; alg=0; refs={}; out=[];counts={}
    for idx,part in enumerate(parts):
        if idx%2==1:
            ch+=1;out.append(part);continue
        eq=0;fig=0;tab=0
        # Only number true equation and align environments, not unnumbered math.
        def equations(m):
            nonlocal eq
            env,body=m[1],m[2]
            if env=='align':
                rows=body.split(r'\\')
            else:rows=[body]
            for i,row in enumerate(rows):
                if re.search(r'\\(?:nonumber|notag)\b',row):continue
                eq+=1;num=f'{ch}.{eq}'
                for l in re.findall(r'\\label\{([^{}]+)\}',row):refs[l]=num
                row=re.sub(r'\\label\{[^{}]+\}','',row)
                # The number is editable math text rather than a raw TeX tag.
                rows[i]=row.rstrip()+r'\qquad\text{('+num+')}\n'.replace(r'\n','\n')
            return '\\begin{'+env+'}'+r'\\'.join(rows)+'\\end{'+env+'}'
        if ch:part=re.sub(r'\\begin\{(equation|align)\}(.*?)\\end\{\1\}',equations,part,flags=re.S)
        # Prefix numbered float captions (including longtable). Only captioned floats count.
        def floats(m):
            nonlocal fig,tab,alg
            env=m[1]; raw=m[0]
            cap=re.search(r'\\caption\s*\{',raw)
            if not cap:return raw
            if env=='figure':
                fig+=1;num=f'{ch}-{fig}';title='شکل'
            elif env=='algorithm':
                alg+=1;num=str(alg);title='الگوریتم'
            else:
                tab+=1;num=f'{ch}-{tab}';title='جدول'
            # Algorithm is converted to an editable paragraph rather than an image.
            for l in re.findall(r'\\label\{([^{}]+)\}',raw):
                if env=='algorithm':refs[l]=num
            if env=='algorithm':
                c,e=braces(raw,cap.end()-1)
                raw=raw[:cap.start()]+'\n\\textbf{'+title+' '+num+': '+c+'}\n\n'+raw[e:]
            # Float captions numbered later by layout (figures); table captions are prefixed here.
            elif env!='figure':
                raw=raw[:cap.end()]+title+' '+num+': '+raw[cap.end():]
            return raw
        if ch:part=re.sub(r'\\begin\{(figure|table|longtable|algorithm)\}.*?\\end\{\1\}',floats,part,flags=re.S)
        counts[ch]=(eq,fig,tab);out.append(part)
    s=''.join(out)
    # Preserve exact known equation and algorithm reference values. No invented numbers for unknown labels.
    def ref(m):
        key=m[2];val=refs.get(key)
        if val is None:return m[0]
        if m[1]=='eqref':return '('+val+')'
        if m[1] in ('cref','Cref') and ':eq:' in key:return 'رابطهٔ '+val
        if m[1] in ('cref','Cref') and ':alg:' in key:return 'الگوریتم '+val
        return val
    s=re.sub(r'\\(ref|eqref|cref|Cref)\{([^{}]+)\}',ref,s)
    return s,counts,refs
