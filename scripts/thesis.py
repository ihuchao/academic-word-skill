"""Profile-controlled thesis composition. All page numbers and references are Word fields."""
from io import BytesIO
from pathlib import Path
from docx import Document
from docx.shared import Pt, Twips
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from features import equation, field, rich

def start_section(doc,cfg,fmt):
    s=doc.add_section(WD_SECTION.NEW_PAGE)
    for story in (s.header,s.footer):
        story.is_linked_to_previous=False
    s.header.paragraphs[0].text=cfg['header']
    p=s.footer.paragraphs[0]
    p.alignment=1
    p.add_run(cfg['footer'])
    field(p,'PAGE','i' if fmt=='lowerRoman' else '1')
    node=OxmlElement('w:pgNumType')
    node.set(qn('w:fmt'),fmt)
    node.set(qn('w:start'),'1')
    s._sectPr.insert_element_before(node,'w:cols','w:docGrid')

def build(cfg,d,normalize):
    if not cfg.get('thesis'):raise ValueError('Choose a thesis profile')
    doc=Document()
    width=cfg['page'][0]-cfg['margins']['left']-cfg['margins']['right']
    doc.sections[0].page_width=Twips(cfg['page'][0])
    for key,value in cfg['margins'].items():setattr(doc.sections[0],key+'_margin',Twips(value))
    for key,size in [('AWCover',cfg.get('cover_size',24)),('AWFront',16)]:
        sty=doc.styles.add_style(key,WD_STYLE_TYPE.PARAGRAPH)
        sty.font.name=cfg['latin']
        sty.font.size=Pt(size)
        sty.font.bold=True
        sty._element.rPr.rFonts.set(qn('w:eastAsia'),cfg['cn'])
        sty.paragraph_format.alignment=1
        sty.paragraph_format.space_after=Pt(14)
        sty.paragraph_format.space_before=Pt(12)
    def front(title,new=False):
        p=doc.add_paragraph(title,'AWFront')
        p.paragraph_format.page_break_before=new
        return p
    def para(value,role='body'):
        p=doc.add_paragraph()
        rich(p,value if isinstance(value,list) else [value])
        if role!='body':roles[p._p]=role
        return p
    roles={}
    p=front(cfg['label'])
    p.paragraph_format.space_before=Pt(70)
    para('Generic Template  /  '+d.get('notice','通用格式，须核对学校规范'),'subtitle')
    p=doc.add_paragraph(d['title'],'AWCover')
    p.paragraph_format.space_before=Pt(68)
    p.paragraph_format.space_after=Pt(80)
    names=dict(author='作者',department='院系',major='专业',course='课程',advisor='指导教师',discipline='学科',committee='答辩委员会',date='日期')
    for key in cfg['cover']:
        p=front(names.get(key,key)+'　'+d.get('metadata',{}).get(key,'［填写］'))
        p.runs[0].font.size=Pt(13)
        p.runs[0].bold=False
        p.paragraph_format.space_before=Pt(3)
    start_section(doc,cfg,cfg['front_format'])
    for lang in cfg['abstracts']:
        english=lang=='en'
        front('Abstract' if english else '摘要')
        a=d['abstracts'][lang]
        para(a['text'])
        para(('Keywords: ' if english else '关键词：')+a['keywords'],'note')
    if 'symbols' in cfg.get('front',[]):
        front('符号说明')
        for line in d['symbols']:para(line,'note')
    if cfg['toc']:
        front('目录',len(cfg['abstracts'])>1)
        p=doc.add_paragraph()
        roles[p._p]='preserve'
        r=p.add_run()
        def char(val):
            node=OxmlElement('w:fldChar')
            node.set(qn('w:fldCharType'),val)
            p.add_run()._r.append(node)
        char('begin')
        node=OxmlElement('w:instrText')
        node.set(qn('xml:space'),'preserve')
        node.text=' TOC \\o "1-'+str(cfg['depth'])+'" \\h \\z \\u '
        p.add_run()._r.append(node)
        char('separate')
        p.add_run('请在 Word 中更新目录')
        char('end')
    start_section(doc,cfg,cfg['main_format'])
    nums=[0,0,0]
    counts=dict(table=0,figure=0,equation=0)
    def caption(kind,title):
        counts[kind]+=1
        p=para(cfg['labels'][kind]+' ','caption')
        field(p,'SEQ '+kind.title(),counts[kind])
        p.add_run('　'+title)
        if kind=='table':p.paragraph_format.keep_with_next=True
    for block in d['blocks']:
        if 'heading' in block:
            n=block.get('level',1)
            nums[n-1]+=1
            nums[n:]=[0]*(3-n)
            prefix='.'.join(map(str,nums[:n]))+' '
            if cfg['numbering']=='chapter' and n==1:prefix='第'+str(nums[0])+'章　'
            if cfg['numbering']=='none':prefix=''
            p=doc.add_heading(prefix+block['heading'],level=n)
            if block.get('page'):p.paragraph_format.page_break_before=True
        elif 'figure' in block:
            p=doc.add_paragraph()
            p.add_run().add_picture(str(Path(block['figure'])),width=Twips(round(width*.82)))
            caption('figure',block['caption'])
        elif 'rows' in block:
            caption('table',block['caption'])
            rows=block['rows']
            t=doc.add_table(rows=len(rows),cols=len(rows[0]))
            for row,values in zip(t.rows,rows,strict=True):
                for c,val in zip(row.cells,values,strict=True):
                    rich(c.paragraphs[0],val if isinstance(val,list) else [str(val)])
        elif 'equation' in block:
            counts['equation']+=1
            p=para('','equation')
            equation(p,block['equation'],counts['equation'] if cfg['equations'] else None)
        else:para(block.get('runs',block.get('text','')))
    doc.add_heading('参考文献',level=1)
    for j,item in enumerate(d['references'],1):
        para(([f'[{j}] '] if cfg['reference']=='numeric' else [])+(item if isinstance(item,list) else [item]),'reference')
    for key in cfg['back']:
        if key not in d:continue
        doc.add_heading(dict(appendix='附录',thanks='致谢',outputs='研究成果列表').get(key,key),level=1)
        for val in d[key]:para(val)
    plan={'roles':{str(j):roles[p] for j,p in enumerate(doc._element.body.iter(qn('w:p'))) if p in roles},
          'tables':{str(j):'three' for j in range(len(doc.tables))}}
    buf=BytesIO()
    doc.save(buf)
    return normalize(buf.getvalue(),plan)
