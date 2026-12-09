"""Auditoria independente do bloqueio: compara o perfil efetivo original e gerado."""
import re, sys, zipfile
from xml.etree import ElementTree as ET
from io import BytesIO

def enabled(v, default=False):
    return default if v is None else v.lower() in ('1','true')

def styles(z):
    root=ET.fromstring(z.read('xl/styles.xml'))
    def read(x, base):
        if x.get('applyProtection') in ('0','false'):
            return base
        p=x.find('{*}protection')
        if p is not None:
            return (enabled(p.get('locked'),True), enabled(p.get('hidden')))
        return (True,False) if enabled(x.get('applyProtection')) else base
    parents=[read(x,(True,False)) for x in root.find('{*}cellStyleXfs')]
    return [read(x,parents[int(x.get('xfId','0'))] if parents else (True,False)) for x in root.find('{*}cellXfs')]

def col_number(label):
    n=0
    for l in label: n=n*26+ord(l)-64
    return n

def perfil(z, name, st):
    cols=[st[0]]*16385
    row_masks={}; exceptions={}; merge=[]
    permissions=None; senha=None
    with z.open(name) as f:
        for _,e in ET.iterparse(f,events=('end',)):
            tag=e.tag.rsplit('}',1)[-1]
            if tag=='col':
                a,b=int(e.get('min')),int(e.get('max'))
                cols[a:b+1]=[st[int(e.get('style','0'))]]*(b-a+1)
                e.clear()
            elif tag=='row':
                rn=int(e.get('r'))
                default=st[int(e.get('s','0'))] if enabled(e.get('customFormat')) else None
                if default is not None: row_masks[rn]=default
                for c in e:
                    ref=c.get('r')
                    if not ref: continue
                    n=col_number(re.match(r'[A-Z]+',ref)[0])
                    s=st[int(c.get('s','0'))]
                    if s != (cols[n] if default is None else default): exceptions[ref]=s
                e.clear()
            elif tag=='sheetProtection':
                if enabled(e.get('sheet')):
                    permissions=tuple(sorted((k,v) for k,v in e.attrib.items()
                      if k not in ('password','algorithmName','hashValue','saltValue','spinCount')))
                    senha=e.get('password')
                e.clear()
            elif tag=='mergeCell':
                merge.append(e.get('ref'));e.clear()
    return permissions, cols if permissions else None, row_masks if permissions else None, exceptions if permissions else None, tuple(merge), senha

def compare(p,q,esperada):
    with zipfile.ZipFile(p) as org, zipfile.ZipFile(q) as out:
        if org.read('xl/styles.xml') != out.read('xl/styles.xml'):
            raise ValueError('styles.xml mudou')
        os=styles(org); ts=styles(out); qtd=0; protegidas=0; regras=0
        for n in sorted(x for x in org.namelist() if re.fullmatch(r'xl/worksheets/sheet\d+\.xml',x)):
            if n not in out.namelist(): raise ValueError(f'Aba ausente: {n}')
            a=perfil(org,n,os);b=perfil(out,n,ts)
            if a[:5]!=b[:5]:
                grupos=['permissões','estilos de coluna','estilos de linha','editabilidade das células','mesclagens']
                raise ValueError(n+': '+', '.join(k for i,k in enumerate(grupos) if a[i]!=b[i]))
            if b[0]:
                protegidas+=1
                regras+=len(b[3])
                if b[5]!=esperada: raise ValueError('Senha não padronizada: '+n)
            qtd+=1
        print(f'{qtd} abas comparadas, {protegidas} protegidas, {regras} exceções de célula preservadas, zero diferença de editabilidade.')
if __name__=='__main__':
    compare(sys.argv[1],sys.argv[2],sys.argv[3])
