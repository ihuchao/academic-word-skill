"""Shared Word features. Do not resolve links or include their raw targets in reports."""
import hashlib, re, json
from pathlib import Path
from urllib.parse import urlsplit, unquote_plus
from lxml import etree as ET
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
URL = re.compile(r"""(?i)(?:https?://|mailto:)[^\s<>"'，。；）]+|(?:doi:\s*)?10\.\d{4,9}/[^\s<>"'，。；）]+|[\w.+-]+@[\w.-]+\.\w+""")
DRIVE = re.compile(r'(?i)file:/+|\b[a-z]:[\\/](?!/)|\\\\[^\\\s]+\\|/(?:Users|home)/[^/]+/')
TRACK = {'utm_source','utm_medium','utm_campaign','utm_content','utm_term'}
ROOT = Path(__file__).resolve().parents[1]

def merge(base, other):
    result = dict(base)
    for k, v in other.items():
        result[k] = merge(result.get(k, {}),v) if isinstance(v,dict) else v
    return result

def config(profile, plan):
    read = lambda f: json.loads(Path(f).read_text(encoding='utf-8-sig'))
    base = read(ROOT/'profiles/academic-cn.json')
    path = Path(profile)
    if not path.is_file():
        path = ROOT/'profiles'/(str(profile)+'.json')
    custom = read(path)
    if custom.get('thesis'):
        base = merge(base, read(ROOT/'profiles/thesis-base.json'))
    result = merge(base, custom)
    layers = [plan.get(k,{}) for k in ('spec','school','overrides')]
    def flatten(d, prefix=''):
        for k,v in d.items():
            if isinstance(v,dict):
                yield from flatten(v,prefix+k+'.')
            else:
                yield prefix+k,v
    seen = {}
    for layer in layers:
        for k,val in flatten(layer):
            if k in seen and seen[k]!=val:
                print('Conflicting setting, higher priority wins:',k)
            seen[k]=val
        result = merge(result,layer)
    if result.get('custom'):
        if not layers[1]:
            raise ValueError('University_Custom requires reviewed school settings in plan.school')
        print('School settings supplied:', sorted(layers[1]), 'Unspecified settings inherit generic defaults:',sorted(set(base)-set(layers[1])))
    return result

def target(url):
    url=url.strip()
    if re.match(r'(?i)^(doi:\s*)?10\.\d{4,9}/',url):
        return 'https://doi.org/'+re.sub(r'(?i)^doi:\s*','',url)
    if re.fullmatch(r'[\w.+-]+@[\w.-]+\.\w+',url):
        return 'mailto:'+url
    if any(c.isspace() for c in url) or not re.match('(?i)^(https?://[^/]+|mailto:.+@)',url):
        raise ValueError('Expected HTTP(S), DOI or mailto')
    return url

def classify(value):
    try:
        uri=urlsplit(target(value))
        host=(uri.hostname or '').lower().rstrip('.')
        path=unquote_plus(uri.path)
    except ValueError:
        return ['unclassified']
    labels=[]
    if any(unquote_plus(x.split('=')[0]).lower() in TRACK for x in uri.query.split('&')):
        labels.append('tracking')
    if host in ('chat.openai.com','chatgpt.com','www.chatgpt.com') and re.search(r'/(c|share|conversation)/[^/]+',path):
        labels.append('private-conversation')
    elif uri.scheme=='mailto':
        labels.append('email-review')
    elif host in ('doi.org','dx.doi.org'):
        labels.append('doi')
    elif host=='openai.com' or host.endswith('.openai.com') or host=='chatgpt.com':
        labels.append('official-domain')
    else:
        labels.append('web')
    return labels

def scan(parts):
    hits=[]
    def add(kind, value='', context=''):
        hits.append(dict(part=name,kind=kind,context=context,
                         fingerprint=hashlib.sha256(value.encode()).hexdigest()[:16]))
    def check(value,ctx):
        if DRIVE.search(re.sub(r'https?://','',value,flags=re.I)):
            add('local-path',value,ctx)
        for hit in URL.finditer(value):
            for label in classify(hit.group().rstrip('.,;')):
                add(label,hit.group(),ctx)
    for name,b in parts.items():
        if not name.lower().endswith(('.xml','.rels')):continue
        root=ET.fromstring(b,ET.XMLParser(resolve_entities=False,no_network=True))
        if name.startswith('customXml/'):add('custom-xml')
        if 'comments' in name.lower():add('comments')
        for e in root.iter():
            if not isinstance(e.tag,str):continue
            key=ET.QName(e).localname
            if key=='Relationship':
                if e.get('TargetMode')=='External':
                    value=e.get('Target','')
                    add('external',value,e.get('Type','').rsplit('/',1)[-1])
                    check(value,e.get('Id'))
                continue
            if key in ('creator','lastModifiedBy','Manager','Company','property') and ''.join(e.itertext()).strip():
                add('identity-review' if key!='property' else 'custom-property',''.join(e.itertext()),key)
            if key in ('ins','del','moveFrom','moveTo','vanish','webHidden','attachedTemplate','comment'):
                add('review-'+key)
            if key=='p' and e.tag==W+'p':
                for tag in ['t','instrText','delText','delInstrText']:
                    value=''.join(x.text or '' for x in e.iter(W+tag) if next(x.iterancestors(W+'p'))==e)
                    check(value,tag)
                    if tag=='t' and re.search(r'\b[A-Za-z][_^]\w+',value):
                        add('ambiguous-math',value)
            elif not any(e.tag==W+k for k in ['t','instrText','delText','delInstrText']):
                check(e.text or '',key)
            for k,v in e.attrib.items():
                if key in ('compatSetting','graphicData','schemaRef') and ET.QName(k).localname=='uri' and v.startswith(('http://schemas.','https://schemas.')):continue
                if ET.QName(k).localname in ('author','initials','email') and v:add('identity-review',v,key)
                check(v,key)
    return hits

def clean(parts, permission):
    """Only the two opt-in scopes below. Preserve original query encoding/order."""
    if not permission:raise ValueError('Explicit --allow required')
    for name in parts:
        if name!='docProps/core.xml' and not name.endswith('.rels'):continue
        root=ET.fromstring(parts[name],ET.XMLParser(resolve_entities=False,no_network=True))
        changed=False
        for e in root:
            if 'authors' in permission and name=='docProps/core.xml' and ET.QName(e).localname in ('creator','lastModifiedBy') and e.text:
                e.text=None
                changed=True
            if 'tracking' not in permission or not e.get('Type','').endswith('/hyperlink'):continue
            url=e.get('Target','')
            if not re.match('(?i)^https?://',url):continue
            main,sep,anchor=url.partition('#')
            path,_,query=main.partition('?')
            pairs=query.split('&')
            keys=[unquote_plus(q.partition('=')[0]).lower() for q in pairs]
            if any('sign' in k or k in ('token','sig','auth','key') for k in keys):continue
            rest=[q for k,q in zip(keys,pairs) if k not in TRACK]
            if rest!=pairs:
                e.set('Target',path+('?'+'&'.join(rest) if rest else '')+sep+anchor)
                changed=True
        if changed:parts[name]=ET.tostring(root,encoding='utf-8',xml_declaration=True)

def field(p, instr, cached=''):
    node=OxmlElement('w:fldSimple')
    node.set(qn('w:instr'),' '+instr+' ')
    r=p.add_run(str(cached))
    node.append(r._r)
    p._p.append(node)
    return node

def rich(p, items):
    for x in items:
        if isinstance(x,str):
            p.add_run(x)
        elif 'math' in x:
            p._p.append(math_node(x['math']))
        elif 'field' in x:
            if not re.fullmatch(r'(?i)(?:REF|SEQ)\s+[\w]+(?:\s+\\h)?|PAGE',x['field']):
                raise ValueError('Use structured URL, REF, SEQ or PAGE')
            field(p,x['field'],x.get('text',''))
        elif 'url' in x:
            href=target(x['url'])
            label=x.get('text',x['url'])
            if x.get('as_field'):
                if '"' in href:raise ValueError('Invalid field target')
                field(p,'HYPERLINK "'+href+'"',label)
            else:
                link=OxmlElement('w:hyperlink')
                link.set(qn('r:id'),p.part.relate_to(href,RT.HYPERLINK,is_external=True))
                link.append(p.add_run(label)._r)
                p._p.append(link)
        else:
            r=p.add_run(x['text'])
            if x.get('script')=='sup':r.font.superscript=True
            if x.get('script')=='sub':r.font.subscript=True
            if 'italic' in x:r.italic=x['italic']
            if 'bold' in x:r.bold=x['bold']

def math_node(expr):
    def el(parent,name,**kw):
        return ET.SubElement(parent,M+name,{M+k:v for k,v in kw.items()})
    def write(parent,x):
        if isinstance(x,list):
            for child in x:write(parent,child)
        elif isinstance(x,(str,float,int)) or 'roman' in x:
            run=el(parent,'r')
            if isinstance(x,dict):
                el(el(run,'rPr'),'sty',val='p')
                x=x['roman']
            props=ET.SubElement(run,W+'rPr')
            ET.SubElement(props,W+'rFonts',{W+'ascii':'Cambria Math',W+'hAnsi':'Cambria Math'})
            ET.SubElement(props,W+'color',{W+'val':'000000'})
            el(run,'t').text=str(x)
        else:
            op,vals=next(iter(x.items()))
            if op=='matrix':
                if not vals or not vals[0] or len({len(y) for y in vals})>1:raise ValueError('Expected rectangular matrix')
                mat=el(el(el(parent,'d'),'e'),'m')
                for row in vals:
                    mr=el(mat,'mr')
                    for cell in row:write(el(mr,'e'),cell)
                return
            tag,args={'frac':('f','num den'),'sub':('sSub','e sub'),'sup':('sSup','e sup'),
                      'root':('rad','deg e'),'sum':('nary','sub sup e'),'int':('nary','sub sup e')}[op]
            n=el(parent,tag)
            if tag=='nary':
                pr=el(n,'naryPr')
                el(pr,'chr',val='∑' if op=='sum' else '∫')
                el(pr,'limLoc',val='undOvr' if op=='sum' else 'subSup')
            if tag=='rad' and not vals[0]:el(el(n,'radPr'),'degHide',val='1')
            for key,val in zip(args.split(),vals,strict=True):
                write(el(n,key),val)
    node=OxmlElement('m:oMath')
    write(node,expr)
    return node

def equation(p,expr,number=None,bookmark=None):
    if number is None:
        para=OxmlElement('m:oMathPara')
        para.append(math_node(expr))
        p._p.append(para)
        return
    from docx.enum.text import WD_TAB_ALIGNMENT
    sec=p.part.document.sections[-1]
    width=sec.page_width-sec.left_margin-sec.right_margin
    tabs=p.paragraph_format.tab_stops
    tabs.add_tab_stop(int(width/2),WD_TAB_ALIGNMENT.CENTER)
    tabs.add_tab_stop(int(width),WD_TAB_ALIGNMENT.RIGHT)
    p.add_run('\t')
    p._p.append(math_node(expr))
    p.add_run('\t(')
    start=OxmlElement('w:bookmarkStart')
    start.set(qn('w:id'),str(number))
    start.set(qn('w:name'),bookmark or 'eq'+str(number))
    p._p.append(start)
    field(p,'SEQ Equation '+r'\* ARABIC',number)
    end=OxmlElement('w:bookmarkEnd')
    end.set(qn('w:id'),str(number))
    p._p.append(end)
    p.add_run(')')

def link_runs(p):
    """Match native links, simple fields and split complex field results."""
    fields=[]
    for r in p.iter(W+'r'):
        if next(r.iterancestors(W+'p'))!=p:continue
        for node in r:
            if node.tag==W+'fldChar':
                flag=node.get(W+'fldCharType')
                if flag=='begin':fields.append(['',False])
                elif fields and flag=='separate':fields[-1][1]=True
                elif fields and flag=='end':fields.pop()
            if fields and node.tag==W+'instrText':fields[-1][0]+=node.text or ''
        if (any(a.tag==W+'hyperlink' or (a.tag==W+'fldSimple' and 'HYPERLINK' in a.get(W+'instr','').upper()) for a in r.iterancestors())
            or any(done and 'HYPERLINK' in code.upper() for code,done in fields)):
            yield r
