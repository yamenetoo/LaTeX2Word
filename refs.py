"""Resolve residual multi-target citations to original source numbering."""
import re
from collections import defaultdict
from docx.oxml.ns import qn

def refmap(tex):
    th=set('theorem lemma definition proposition corollary example remark assumption problem hokm prooff namad yad gharar'.split())
    ch=0;sec=sub=subsub=0;fig=tab=theorem=alg=0;target=None;res={}
    tok=re.compile(r'\\(chapter|section|subsection|subsubsection)(\*)?\s*\{|\\begin\{([^{}]+)\}|\\label\{([^{}]+)\}')
    for m in tok.finditer(tex):
        if m[1]:
            if m[2]:
                if m[1]=='chapter' and 'پیوست ب' in tex[m.end():m.end()+15]:target='ب'
                continue
            if m[1]=='chapter':ch+=1;sec=sub=subsub=fig=tab=theorem=0;target=str(ch)
            elif m[1]=='section':sec+=1;sub=subsub=0;target=f'{ch}.{sec}'
            elif m[1]=='subsection':sub+=1;subsub=0;target=f'{ch}.{sec}.{sub}'
            else:subsub+=1;target=f'{ch}.{sec}.{sub}.{subsub}'
        elif m[3]:
            env=m[3]
            if env in th:theorem+=1;target=f'{ch}.{theorem}'
            elif env=='figure':fig+=1;target=f'{ch}.{fig}'
            elif env in ('table','longtable'):tab+=1;target=f'{ch}.{tab}'
            elif env=='algorithm':alg+=1;target=str(alg)
        elif m[4] and target is not None:res[m[4]]=target
    res['app:software']='ب'
    return res

def repair_refs(doc,tex):
    refs=refmap(tex)
    fixed=0;unknown=set()
    for el in doc.element.xpath('.//w:t'):
        if not el.text:continue
        def rep(m):
            nonlocal fixed
            keys=m[1].split(',')
            if not all(k in refs for k in keys):
                unknown.update(k for k in keys if k not in refs);return m[0]
            fixed+=1;return '، '.join(refs[k] for k in keys)
        el.text=re.sub(r'\[([A-Za-z][A-Za-z0-9:_-]+(?::[A-Za-z0-9:_-]+)(?:,[A-Za-z0-9:_-]+)*)\]',rep,el.text)
    return fixed,unknown
