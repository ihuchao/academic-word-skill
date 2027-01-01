"""Rebuild synthetic examples in an empty directory. Run from the repository root."""
from pathlib import Path
import io, os, json, sys, zipfile, struct, zlib, math
from docx import Document
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from lxml import etree as ET
import academic as ac
from features import rich, field, math_node, equation, W, M
from thesis import build
ROOT=Path(__file__).resolve().parents[1]
PROFILES=['CN_Undergraduate_Generic','CN_Masters_Generic','CN_Doctoral_Generic','CN_Course_Paper']
DOI='10.1000/182'
LONG='https://example.org/archive/'+'sequence-of-observations-'*3+'series?dataset=synthetic&order=ascending&unit=mm#table'
def save(path,raw):
    # Remove only boilerplate parts of newly generated synthetic fixtures.
    parts=ac.pack(raw)
    for key in list(parts):
        if key.startswith(('customXml/','docProps/thumbnail')):del parts[key]
        elif key.endswith('.rels') or key=='[Content_Types].xml':
            tree=ac.parse(parts[key])
            for x in list(tree):
                if x.get('Type','').endswith(('/customXml','/thumbnail')) or 'customXml/' in x.get('PartName',''):tree.remove(x)
            parts[key]=ac.xml(tree)
    with zipfile.ZipFile(path,'x',8) as z:
        for name,b in parts.items():z.writestr(name,b)

def plot(path,ys):
    """Original raster diagram with no font dependencies."""
    def chunk(t,d):return struct.pack('!I',len(d))+t+d+struct.pack('!I',zlib.crc32(t+d))
    w,h=1050,254
    pixels=[bytearray([255]*w) for _ in range(h)]
    def rect(x,y,x1,y1,c):
        for j in range(y,y1):pixels[j][x:x1]=bytes([c])*(x1-x)
    for v in range(0,11,2):
        y=224-v*19
        rect(35,y,1015,y+2,100 if v==0 else 210)
    for j,v in enumerate(ys):rect(85+j*165,224-v*19,155+j*165,224,48)
    path.write_bytes(b'\x89PNG\r\n\x1a\n'+chunk(b'IHDR',struct.pack('!2I5B',w,h,8,0,0,0,0))+chunk(b'IDAT',zlib.compress(b''.join(b'\0'+x for x in pixels)))+chunk(b'IEND',b''))

def equation_examples(dest):
    doc=Document()
    doc.add_heading('数学符号与原生公式',0)
    doc.add_heading('1　变量、量纲与上下标',1)
    def line(*items):rich(doc.add_paragraph(),items)
    line('变量 ',dict(text='x',italic=True),dict(text='2',script='sup'),' 与 ',dict(math={'sub':['x',{'sub':['i','j']}]}),
         ' 采用斜体变量。希腊字母 α、β、λ、σ 可用作参数。')
    line('水 H',dict(text='2',script='sub'),'O 和二氧化碳 CO',dict(text='2',script='sub'),' 的元素符号用正体。')
    tb=doc.add_table(rows=3,cols=2)
    for row,values in zip(tb.rows,[['量','示例写法'],['长度',['2.5 × 10',dict(text='−3',script='sup'),' m = 2 500 μm']],['加速度',['9.81 m/s',dict(text='2',script='sup')]]]):
        for c,x in zip(row.cells,values):rich(c.paragraphs[0],x if isinstance(x,list) else [x])
    doc.add_heading('2　从离散求和到连续积分',1)
    line('对实数序列，均方根可按式（',{'field':r'REF eq1 \h','text':'1'},'）计算。')
    equation(doc.add_paragraph(),['R=',{'root':['',[{'frac':['1','n']},{'sum':['i=1','n',{'sup':[{'sub':['x','i']},'2']}]}]]}],1)
    line('连续情形下，将区间 [0, 1] 上的平方函数积分。')
    equation(doc.add_paragraph(),[{'int':['0','1',[{'sup':['x','2']},{'roman':' d'},'x']]},'=',{'frac':['1','3']}],2)
    doc.add_heading('3　偏导数与矩阵',1)
    line('若函数为两个变量的平方和，则偏导数和二阶导数矩阵为')
    equation(doc.add_paragraph(),[{'frac':['∂f','∂x']},'=2x,     H=',{'matrix':[['2','0'],['0','2']]}])
    finish(doc,dest,'math',True)

def finish(doc,dest,kind,notes=False):
    if notes:
        node=ET.SubElement(doc.paragraphs[2].add_run()._r,W+'footnoteReference')
        node.set(W+'id','1')
    buf=io.BytesIO()
    doc.save(buf)
    parts=ac.pack(buf.getvalue())
    if notes:
        ns='http://schemas.openxmlformats.org/package/2006/relationships'
        root=ET.Element(W+'footnotes',nsmap={'w':W[1:-1],'m':M[1:-1]})
        for idx,key in [('-1','separator'),('0','continuationSeparator')]:
            note=ET.SubElement(root,W+'footnote',{W+'id':idx,W+'type':key})
            ET.SubElement(ET.SubElement(ET.SubElement(note,W+'p'),W+'r'),W+key)
        note=ET.SubElement(root,W+'footnote',{W+'id':'1'})
        p=ET.SubElement(note,W+'p')
        ET.SubElement(ET.SubElement(p,W+'r'),W+'footnoteRef')
        ET.SubElement(ET.SubElement(p,W+'r'),W+'t').text=' 示例记号 '
        p.append(math_node({'sup':['σ','2']}))
        ET.SubElement(ET.SubElement(p,W+'r'),W+'t').text='　'
        link=ET.SubElement(p,W+'hyperlink',{qn('r:id'):'rIdNote'})
        ET.SubElement(ET.SubElement(link,W+'r'),W+'t').text='DOI Handbook'
        parts['word/footnotes.xml']=ac.xml(root)
        rel=ET.Element('{'+ns+'}Relationships',nsmap={None:ns})
        ET.SubElement(rel,'{'+ns+'}Relationship',Id='rIdNote',Type=RT.HYPERLINK,Target='https://doi.org/'+DOI,TargetMode='External')
        parts['word/_rels/footnotes.xml.rels']=ac.xml(rel)
        k='word/_rels/document.xml.rels'
        tree=ac.parse(parts[k])
        ET.SubElement(tree,'{'+ns+'}Relationship',Id='rIdNotes',Type=RT.FOOTNOTES,Target='footnotes.xml')
        parts[k]=ac.xml(tree)
        k='[Content_Types].xml'
        tree=ac.parse(parts[k])
        ET.SubElement(tree,'{'+ET.QName(tree).namespace+'}Override',PartName='/word/footnotes.xml',ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml')
        parts[k]=ac.xml(tree)
    buf=io.BytesIO()
    with zipfile.ZipFile(buf,'w',8) as z:
        for name,b in parts.items():z.writestr(name,b)
    save(dest/(kind+'.docx'),ac.normalize(buf.getvalue(),{}))

def links(dest,private=False):
    doc=Document()
    doc.add_heading('学术文档中的链接与引用',0)
    doc.add_heading('1　显示文字与实际地址',1)
    def line(*items):rich(doc.add_paragraph(),items)
    line('在正文中使用短标签，例如 ',dict(url='https://platform.openai.com/docs/',text='OpenAI API 文档'),'。链接目标保留完整路径。')
    line('同一 DOI 可显示为 ',dict(url=DOI,text='DOI Handbook'),'，也可直接显示标识符 ',dict(url=DOI),'。')
    line('字段示例：',dict(url='https://example.org/?view=full&lang=en',text='示例页面（英文完整版）',as_field=True),'。')
    doc.add_heading('2　长网址与表格换行',1)
    line(dict(url=LONG))
    tb=doc.add_table(rows=4,cols=2)
    for row,(title,url) in zip(tb.rows,[('类型','显示文本'),('查询参数',LONG),('电子邮箱','editor@example.org'),('普通网址','http://example.org/')]):
        row.cells[0].text=title
        rich(row.cells[1].paragraphs[0],[url if title=='类型' else dict(url=url)])
    doc.add_heading('3　审计与保留',1)
    line('示例地址 ',dict(url='https://example.org/?id=7&utm_source=example',text='记录 7'),' 中的 id 用于选择记录。审计只标记跟踪参数，不改动原始链接。')
    line('正式技术引用及必要的 AI 使用说明应予保留。示例域名仅用于测试，不代表真实出版记录。')
    rich(doc.sections[0].header.paragraphs[0],[dict(url='https://example.org/',text='链接测试样张')])
    rich(doc.sections[0].footer.paragraphs[0],[dict(url='mailto:editor@example.org',text='联系编辑')])
    if private:
        line(dict(url='https://'+'chatgpt.com/'+'share/'+'synthetic-only',text='模拟会话'))
    finish(doc,dest,'private-test' if private else 'urls')

def main(folder):
    dest=Path(folder).resolve()
    dest.mkdir(parents=True,exist_ok=True)
    ac.configure('academic-cn',{})
    equation_examples(dest)
    links(dest)
    for index,key in enumerate(PROFILES):
        cfg=ac.configure(key,{})
        ys=[2,4,6,8,6,4]
        fig=dest/'sequence.png'
        plot(fig,ys)
        title=['等间隔采样中的峰值遗漏','采样起点对均值估计的影响','有限序列的采样偏差与边界效应','用六个数理解抽样误差'][index]
        detail=['比较完整序列与两个子序列的最大值，可见漏掉峰值会改变幅度估计。','等间距抽样时，起点足以改变均值的偏差方向。','有限窗口固定了两端的取值。考察不同相位时，应同时说明边界和有效样本量。','先手算六点均值，再尝试隔点取样，观察两个结果为何不同。'][index]
        for generic in [False,True]:
            def val(real,prompt):return '［'+prompt+'］' if generic else real
            d=dict(title=val(title,'论文题目'),notice='可编辑通用模板' if generic else '虚构教学样例，数据仅供演示',
                   metadata={} if generic else {k:'示例'+v for k,v in dict(author='作者',major='专业',discipline='学科',department='院系',course='课程',advisor='导师',committee='委员会',date='日期').items()},
                   abstracts=dict(zh=dict(text=val('本文以六个等间隔观测值为例，比较完整记录和隔点采样的均值与峰值。两个起点分别得到约 4.67 和 5.33，完整均值为 5。'+detail,'概述问题、方法、结果与局限'),keywords=val('采样，算术平均，偏差','关键词')),
                   en=dict(text=val('This teaching example compares two sampling offsets in a six-point sequence. The two sample means bracket the full mean of five. Only one offset captures the peak. These observations describe the constructed sequence alone.','Abstract'),keywords=val('sampling, mean, offset','Keywords'))),
                   symbols=[val('n 表示观测数，x 表示观测值，μ 表示全序列均值。','列出符号与单位')],
                   blocks=[dict(heading=val('问题与方法','章标题')),dict(heading=val('采样方案','节标题'),level=2),
                    dict(text=val('将位置按 1 至 6 编号。固定步长为 2，分别从第一个和第二个位置开始，保留所有仍在窗口内的观测值。'+detail,'研究问题与方法')),
                    dict(heading=val('统计量','小节标题'),level=3),
                    dict(runs=['式（',dict(field=r'REF eq1 \h',text='1'),'）给出均值。',dict(math={'sub':['x','i']}),' 表示第 i 个数。面积单位示例为 mm',dict(script='sup',text='2'),'。']),
                    dict(equation=['μ=',{'frac':['1','n']},{'sum':['i=1','n',{'sub':['x','i']}]}]),
                    dict(rows=[['取样位置','观测值','均值','峰值'],['全部','2, 4, 6, 8, 6, 4','5.00','8'],['奇数位','2, 6, 6','4.67','6'],['偶数位','4, 8, 4','5.33','8']] if not generic else [['类别','数值','单位'],['［填写］','［填写］','［填写］']],caption=val('两种起点与完整记录的对照','表题')),
                    dict(figure=str(fig),caption=val('六次观测，横向依次为位置 1 至 6，纵向每格为 2','示意图，替换后填写图题')),
                    dict(heading='结果与讨论',page=not generic and index in (1,2)),
                    dict(text=val('偶数位样本包含峰值 8，奇数位样本的最大值仅为 6。两组大小相同，故用未舍入的两组均值再取平均能恢复原均值。如果组长不同，则需按各组样本数加权。','结果、解释与适用范围'))],
                   references=[['DOI Foundation. ',dict(url=DOI,text='DOI Handbook'),'（链接格式示例，DOI：',dict(url=DOI),'）。'],['IANA. ',dict(url='https://www.iana.org/help/example-domains',text='Example Domains'),'（网址示例）。']],
                   appendix=[val('复核计算：总和为 30。两个子序列的和分别为 14 与 16，样本数均为 3。','附录内容')],
                   thanks=[val('本例无实际受资助项目或协作者。','致谢内容')],outputs=[val('本教学样例未产生实际科研成果。','按要求列出成果')])
            if index in (1,2) and not generic:
                d['blocks'].append(dict(text='若截去最后一点，两组长度变为 3 和 2。此时全序列均值为 5.2，而等权平均两个子样本的均值得到约 5.33。这个差异来自权重的改变。'))
            if index==2 and not generic:
                d['blocks'].append(dict(text='这里没有假设平稳性，也没有从一个序列推断总体分布。更长的观测窗口是否减弱偏差，仍取决于序列结构和采样周期。'))
            if generic:d['blocks'][4]['runs']=['［正文及公式示例，可替换］式（',dict(field=r'REF eq1 \h',text='1'),'）中的变量为 ',dict(math={'sub':['x','i']}),'。']
            save(dest/(key+('-template' if generic else '')+'.docx'),build(cfg,d,ac.normalize))

if __name__=='__main__':main(sys.argv[1])
