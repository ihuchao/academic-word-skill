"""Academic CN formatter. Never mutate the input or unpack a package to disk."""
from pathlib import Path
import argparse,io,zipfile,json,re,hashlib,copy
from lxml import etree as E
from docx import Document
import features as F
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
Q=lambda x:W+x
H=lambda b:hashlib.sha256(b).hexdigest()
def pack(data):
 with zipfile.ZipFile(io.BytesIO(data)) as z:
  if len(z.namelist())!=len(set(z.namelist())) or any('_xmlsignatures/' in n for n in z.namelist()):raise ValueError('Duplicate parts or signed package')
  return {n:z.read(n) for n in z.namelist()}
def parse(b):return E.fromstring(b,E.XMLParser(resolve_entities=False,no_network=True))
def xml(x):return E.tostring(x,encoding='utf-8',xml_declaration=True,standalone=True)
def get(x,k,default=''):return x.get(Q(k),default) if x is not None else default
def put(x,k,v=None,**attrs):
 y=x.find(Q(k))
 if y is None:
  y=E.Element(Q(k));x.insert(0 if k in ('pPr','rPr','tblPr','tcPr','trPr','pStyle') else len(x),y)
 if v!=None:attrs['val']=v
 for key,val in attrs.items():y.set(Q(key),str(val))
 return y
def drop(x,keys):
 for k in keys.split():
  for e in x.findall(Q(k)):x.remove(e)
def order(x,keys):
 keys=keys.split()
 x[:]=sorted(x,key=lambda e:keys.index(E.QName(e).localname) if E.QName(e).localname in keys else 99)
def text(p):return ''.join(e.text or '' for e in p.iter(Q('t')))
def mapping(s):return {get(x,'styleId'):get(x.find(Q('name')),'val').lower() for x in s.findall(Q('style'))}
def style(p):return get(p.find(Q('pPr')+'/'+Q('pStyle')),'val')
def roles(p,i,names,plan):
 if any(x.tag==Q('tc') for x in p.iterancestors()):return 'cell'
 if str(i) in plan.get('roles',{}):return plan['roles'][str(i)]
 n=names.get(style(p),'normal')
 if n in ('title','heading 1','heading 2','heading 3'):return n
 if p.find('.//'+Q('drawing')) is not None:return 'figure'
 if p.find('.//'+F.M+'oMath') is not None and not text(p).strip():return 'equation'
 if not text(p).strip():
  if any(p.find('.//'+Q(k)) is not None for k in ('fldChar','instrText','fldSimple','br','sectPr')):return 'preserve'
  return 'empty'
 if P.get('thesis') and n=='normal' and len(text(p))<=70:
  label=text(p).strip()
  if re.match(r'^第[一二三四五六七八九十百零〇0-9]+章\s+',label):return 'heading 1'
  m=re.match(r'^(\d+\.\d+(?:\.\d+)?)\s+\D',label)
  if m:return 'heading '+str(1+m[1].count('.'))
 if 'caption' in n:return 'caption'
 if 'list' in n or p.find('.//'+Q('numPr')) is not None:return 'list'
 return 'body'
def font(r,size,bold=False,keep=False):
 f=put(r,'rFonts')
 if get(f,'ascii') in ('Cambria Math','Symbol','Wingdings','Wingdings 2','Wingdings 3'):return
 for k in list(f.attrib):
  if 'theme' in k.lower():del f.attrib[k]
 for k in ('ascii','hAnsi','eastAsia','cs'):f.set(Q(k),P['cn'] if k=='eastAsia' else P['latin'])
 if not keep:
  drop(r,'color');put(r,'color','000000')
 if size:
  for k in ['sz','szCs']:put(r,k,int(2*size))
 if bold:put(r,'b',1);put(r,'bCs',1)
 order(r,'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange')
def para(pp,role,keep=False):
 title=role in P['headings'];before,after=(P['headings'][role][1:] if title else (8,0) if role=='figure' and P.get('thesis') else (0,0))
 drop(pp,'spacing snapToGrid')
 if not keep:drop(pp,'pBdr shd')
 put(pp,'snapToGrid',0);put(pp,'widowControl',1)
 if title or role=='figure':put(pp,'keepNext',1)
 if title:put(pp,'keepLines',1)
 if role.startswith('heading'):put(pp,'outlineLvl',int(role[-1])-1)
 if role!='list':
  drop(pp,'ind')
  put(pp,'ind',firstLineChars=int(100*P['indent']) if role=='body' else 0,firstLine=int(20*P['body']*P['indent']) if role=='body' else 0)
 if role not in ('list','footer'):
  put(pp,'jc',{'title':'center','caption':'center','figure':'center','body':'both','subtitle':'center','headercell':'center'}.get(role,'left'))
 put(pp,'spacing',before=20*before,after=20*after,line=30 if role=='empty' else 252 if role in ('cell','headercell','reference','caption','note') else round(240*P['line']) if role=='body' else 276,lineRule='exact' if role=='empty' else 'auto')
 order(pp,'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorInd suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange')
def table(tb,idx,plan):
 pr=put(tb,'tblPr');cols=tb.findall(Q('tblGrid')+'/'+Q('gridCol'));rows=tb.findall(Q('tr'))
 if not cols or not rows:return
 kind=plan.get('tables',{}).get(str(idx),'grid')
 if kind=='preserve':return
 drop(pr,'tblStyle tblBorders tblCellMar tblInd shd')
 put(pr,'tblW',type='dxa',w=WIDTH);put(pr,'jc','center');put(pr,'tblLayout',type='fixed')
 bd=put(pr,'tblBorders')
 for k in ['top','left','bottom','right','insideH','insideV']:
  put(bd,k,'single' if kind=='grid' or k in ['top','bottom'] else 'nil',sz=4 if kind=='grid' else 10,color='000000')
 for k in ['top','left','bottom','right']:put(put(pr,'tblCellMar'),k,w=75 if k in ['left','right'] else 68,type='dxa')
 order(pr,'tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblBorders tblLayout tblCellMar tblLook tblCaption tblDescription')
 weights=[int(get(c,'w',1)) for c in cols]
 simple=all(len(row.findall(Q('tc')))==len(cols) for row in rows)
 if simple:
  weights=[max(5,sum(min(100,len(text(row.findall(Q('tc'))[j]))) for row in rows)/len(rows))**.57 for j in range(len(cols))]
 widths=[round(WIDTH*x/sum(weights)) for x in weights];widths[-1]+=WIDTH-sum(widths)
 for c,w in zip(cols,widths):c.set(Q('w'),str(w))
 for ri,row in enumerate(rows):
  tr=put(row,'trPr');drop(tr,'trHeight')
  if ri==0:put(tr,'tblHeader',1)
  pos=int(get(tr.find(Q('gridBefore')),'val',0))
  for cell in row.findall(Q('tc')):
   cp=put(cell,'tcPr');span=int(get(cp.find(Q('gridSpan')),'val',1));put(cp,'tcW',w=sum(widths[pos:pos+span]),type='dxa');pos+=span
   drop(cp,'tcBorders shd')
   if kind=='three' and not ri:put(put(cp,'tcBorders'),'bottom','single',color='000000',sz=6)
   order(cp,'cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign')
def link_style(run,size,keep):
 rp=put(run,'rPr');cfg=P['link']
 font(rp,cfg.get('size') or size,False,keep)
 if not keep:
  drop(rp,'u color');put(rp,'u',cfg['underline']);put(rp,'color',cfg['color'])
  font(rp,None,False,True)
def configure(profile,plan):
 global P,WIDTH
 P=F.config(profile,plan)
 WIDTH=P['page'][0]-P['margins']['left']-P['margins']['right']
 if WIDTH<1440:raise ValueError('Invalid text width')
 return P
def normalize(data,plan):
 if plan.get('formal_template'):return data
 d=pack(data);s=parse(d['word/styles.xml']);names=mapping(s);ids={v:k for k,v in names.items()}
 for n,cfg in P['headings'].items():
  if n not in ids:
   sid='Academic'+n.title().replace(' ','');ids[n]=sid
   st=E.SubElement(s,Q('style'));st.set(Q('type'),'paragraph');st.set(Q('styleId'),sid);put(st,'name',n);put(st,'basedOn',ids.get('normal','Normal'));put(st,'qFormat')
 for st in s.findall(Q('style')):
  n=names.get(get(st,'styleId'),get(st.find(Q('name')),'val'))
  if n in P['headings'] or n=='normal':
   pp=st.find(Q('pPr'))
   if pp is None:pp=E.SubElement(st,Q('pPr'))
   if n!='normal':para(pp,n)
   rp=st.find(Q('rPr'))
   if rp is None:rp=E.SubElement(st,Q('rPr'))
   font(rp,P['headings'].get(n,[P['body']])[0],n!='normal')
 d['word/styles.xml']=xml(s)
 for part in list(d):
  if not re.fullmatch(r'word/(document|footer\d+|header\d+|footnotes|endnotes|numbering)\.xml',part):continue
  a=parse(d[part])
  if part in ('word/footnotes.xml','word/endnotes.xml') and not any(
      any(True for _ in F.link_runs(p)) for p in a.iter(Q('p'))):
   continue
  for level in a.iter(Q('lvl')):
   rp=level.find(Q('rPr'))
   if rp is None:rp=E.SubElement(level,Q('rPr'))
   font(rp,None)
  for sec in a.iter(Q('sectPr')):
   put(sec,'pgSz',w=P['page'][0],h=P['page'][1],orient='portrait');put(sec,'pgMar',**P['margins'])
  for i,p in enumerate(a.iter(Q('p'))):
   links=set(F.link_runs(p))
   if part in ('word/footnotes.xml','word/endnotes.xml') or any(e.tag==Q('txbxContent') for e in p.iterancestors()):
    for run in links:link_style(run,P['sizes']['note'],plan.get('keep_colors'))
    continue
   if P.get('thesis') and (style(p).lower().startswith(('toc','awcover','awfront')) or p.find('.//'+Q('sectPr')) is not None):continue
   role=roles(p,i,names,plan) if part=='word/document.xml' else 'footer'
   if role=='preserve':continue
   if role=='cell':
    row=next(p.iterancestors(Q('tr')))
    if row.getparent().find(Q('tr'))==row:role='headercell'
   pp=put(p,'pPr');title=role in ids and role in P['headings']
   if title:put(pp,'pStyle',ids[role])
   if links:put(pp,'wordWrap',0)
   keep=plan.get('keep_colors',False) or i in plan.get('color_paragraphs',[])
   if role=='headercell':put(pp,'keepNext',1)
   para(pp,role,keep)
   sz=P['headings'][role][0] if title else P['sizes'].get(role,P['body'])
   for run in p.iter(Q('r')):
    if any(e.tag==F.M+'oMath' for e in run.iterancestors()) or next(run.iterancestors(Q('p')))!=p or run.find(Q('drawing')) is not None:continue
    rp=put(run,'rPr')
    if role=='title' and 24<=len(text(p))<=40:put(rp,'spacing',P['long_title_spacing_twips'])
    font(rp,sz,title or role=='headercell',keep)
    if run in links:link_style(run,sz,keep)
   if pp.find(Q('rPr')) is not None:font(pp.find(Q('rPr')),sz,title,keep)
  for i,tb in enumerate(a.iter(Q('tbl'))):
   if not plan.get('keep_colors'):table(tb,i,plan)
  for item in a.findall('.//{*}inline'):
   ext=item.find('{*}extent')
   if ext is not None and int(ext.get('cx'))>WIDTH*635:
    x=ext.get('cx');y=ext.get('cy')
    for e in item.iter():
     if e.get('cx')==x and e.get('cy')==y:e.set('cx',str(WIDTH*635));e.set('cy',str(round(int(y)*WIDTH*635/int(x))))
  d[part]=xml(a)
 out=io.BytesIO()
 with zipfile.ZipFile(out,'w',8) as z:
  for k,b in d.items():z.writestr(zipfile.ZipInfo(k,(2000,1,1,0,0,0)),b,8)
 return out.getvalue()
def audit(data):
 d=pack(data);a=parse(d['word/document.xml']);s=parse(d['word/styles.xml']);names=mapping(s)
 def desc(x):return {E.QName(k).localname:v for k,v in x.attrib.items()} if x is not None else {}
 def counts(x):
  from collections import Counter
  return dict(Counter(E.QName(e).localname for e in x.iter()))
 ps=[{'i':i,'text':text(p),'style':names.get(style(p),'normal'),'format':[(E.QName(e).localname,desc(e)) for e in p.find(Q('pPr'))] if p.find(Q('pPr')) is not None else []} for i,p in enumerate(a.iter(Q('p')))]
 issues=[]
 for i,p in enumerate(a.iter(Q('p'))):
  for r in p.iter(Q('r')):
   if not text(r):continue
   rp=r.find(Q('rPr'));f=r.find('.//'+Q('rFonts'))
   if get(f,'ascii') in ['Cambria Math','Symbol','Wingdings']:continue
   if any(get(f,k)!=want for k,want in [('eastAsia',P['cn']),('hAnsi',P['latin']),('ascii',P['latin']),('cs',P['latin'])]):issues.append([i,'font missing or different'])
   if get(r.find('.//'+Q('color')),'val')!='000000':issues.append([i,'check color'])
 for j,t in enumerate(a.iter(Q('tbl'))):
  if any(get(x,'fill') not in ['auto','FFFFFF',''] for x in t.iter(Q('shd'))):issues.append(['table',j,'fill'])
 return dict(privacy=F.scan(d),issues=issues,sha256=H(data),paragraphs=ps,styles=names,counts={k:counts(parse(b)) for k,b in d.items() if re.match('word/(document|footer|footnotes|endnotes|comments|header|styles).*xml$',k)},fonts=[desc(f) for f in a.iter(Q('rFonts'))],colors=[desc(f) for f in a.iter(Q('color'))],media={k:H(b) for k,b in d.items() if k.startswith('word/media/')},sections=[[desc(e) for e in sec] for sec in a.iter(Q('sectPr'))],theme=[desc(x) for x in s.iter(Q('color'))])
def create(obj):
 doc=Document();plan={'roles':{},'tables':{}};i=j=0
 for block in obj['blocks']:
  if 'rows' in block:
   rows=block['rows'];t=doc.add_table(rows=len(rows),cols=len(rows[0]))
   for row,values in zip(t.rows,rows,strict=True):
    for cell,v in zip(row.cells,values,strict=True):F.rich(cell.paragraphs[0],v if isinstance(v,list) else [str(v)]);i+=1
   plan['tables'][str(j)]=block.get('kind','three');j+=1
  else:
   role=block.get('role','body')
   p=doc.add_paragraph(style='List Number' if role=='list' else None)
   if 'equation' in block:
    F.equation(p,block['equation'],block.get('number'),block.get('bookmark'));role='equation'
   else:F.rich(p,block.get('runs',[block.get('text','')]))
   plan['roles'][str(i)]=role;i+=1
 out=io.BytesIO();doc.save(out);return normalize(out.getvalue(),plan)
def main():
 cli=argparse.ArgumentParser()
 cli.add_argument('mode',choices=['audit','normalize','create','clean','thesis'])
 cli.add_argument('input',type=Path);cli.add_argument('output',type=Path)
 cli.add_argument('--plan',type=Path);cli.add_argument('--profile',default='academic-cn')
 cli.add_argument('--allow',action='append',choices=['tracking','authors'])
 args=cli.parse_args()
 plan=json.loads(args.plan.read_text(encoding='utf-8-sig')) if args.plan else {}
 configure(args.profile,plan)
 data=args.input.read_bytes()
 if args.mode=='thesis':
  from thesis import build
  out=build(P,json.loads(data.decode('utf-8-sig')),normalize)
 elif args.mode=='create':out=create(json.loads(data.decode('utf-8-sig')))
 elif args.mode=='audit':out=json.dumps(audit(data),ensure_ascii=False,indent=2).encode()
 elif args.mode=='clean':
  d=pack(data);F.clean(d,args.allow);buf=io.BytesIO()
  with zipfile.ZipFile(buf,'w',8) as z:
   for k,b in d.items():z.writestr(k,b)
  out=buf.getvalue()
 else:out=normalize(data,plan)
 with args.output.open('xb') as f:f.write(out)
if __name__=='__main__':main()
