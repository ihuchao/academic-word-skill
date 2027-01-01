import io,json,sys,tempfile,unittest,zipfile,subprocess
from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'scripts'))
import academic as ac,features as ft,examples as ex
from docx import Document
from lxml import etree as ET

def invariant(data):
    parts=ac.pack(data)
    output={}
    for name,b in parts.items():
        if name.endswith('.rels') or name.startswith('word/media/'):
            output[name]=ac.H(b)
        elif name.startswith('word/') and name.endswith('.xml') and name not in ('word/styles.xml','word/numbering.xml'):
            output[name]=[(x.tag,x.text,sorted(x.attrib.items())) for x in ac.parse(b).iter()
                if x.tag.startswith(ft.M) or x.tag in {ft.W+k for k in
                't instrText fldChar fldSimple vertAlign hyperlink bookmarkStart bookmarkEnd gridSpan vMerge tbl tr tc numId ilvl'.split()}]
    return output

class Features(unittest.TestCase):
    def setUp(self):
        ac.configure('academic-cn',{})

    def test_links(self):
        data=(ROOT/'examples/features/urls.docx').read_bytes()
        parts=ac.pack(data)
        hits={h['kind'] for h in ft.scan(parts)}
        self.assertTrue({'doi','official-domain','email-review','tracking','external'}<=hits)
        self.assertNotIn('private-conversation',hits)
        self.assertIn(ex.LONG.replace('&','&amp;').encode(),parts['word/_rels/document.xml.rels'])
        with self.assertRaises(ValueError):ft.clean(parts,[])
        ft.clean(parts,['tracking'])
        self.assertNotIn('tracking',[h['kind'] for h in ft.scan(parts)])
        self.assertIn(b'?id=7"',parts['word/_rels/document.xml.rels'])
        self.assertIn(ex.LONG.replace('&','&amp;').encode(),parts['word/_rels/document.xml.rels'])
        self.assertEqual(parts['word/document.xml'],ac.pack(data)['word/document.xml'])
        ac.configure('academic-cn',dict(school={'link':dict(color='0000FF',size=11,underline='none')}))
        root=ac.parse(ac.pack(ac.normalize(data,{}))['word/document.xml'])
        for p in root.iter(ft.W+'p'):
            for r in ft.link_runs(p):
                self.assertEqual(ac.get(r.find('.//'+ft.W+'color'),'val'),'0000FF')
                self.assertEqual(ac.get(r.find('.//'+ft.W+'sz'),'val'),'22')

    def test_private(self):
        with tempfile.TemporaryDirectory() as tmp:
            ex.links(Path(tmp),True)
            data=(Path(tmp)/'private-test.docx').read_bytes()
            self.assertIn('private-conversation',[h['kind'] for h in ac.audit(data)['privacy']])
        for host in ('chat.openai.com','chatgpt.com'):
            self.assertIn('private-conversation',ft.classify('https://'+host+'/c/'+'synthetic'))
        self.assertNotIn('private-conversation',ft.classify('https://openai.com/'))
        parts={'docProps/core.xml':b'<root><creator>test</creator></root>',
               'docProps/custom.xml':b'<root><property>file:///example</property></root>',
               'customXml/item1.xml':b'<root>https://example.org/?utm_source=chatgpt.com</root>',
               'word/comments.xml':('<w:comments xmlns:w="'+ft.W[1:-1]+'"><w:ins><w:vanish/></w:ins></w:comments>').encode()}
        self.assertTrue({'identity-review','custom-property','custom-xml','tracking','comments','review-ins','review-vanish','local-path'}<={h['kind'] for h in ft.scan(parts)})
        ft.clean(parts,['authors'])
        self.assertNotIn(b'test',parts['docProps/core.xml'])
        self.assertIn(b'utm_source',parts['customXml/item1.xml'])

    def test_stories_and_complex_field(self):
        p=ET.fromstring(('<w:p xmlns:w="'+ft.W[1:-1]+'"><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText>HYPER</w:instrText></w:r><w:r><w:instrText>LINK "https://example.org/"</w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Example</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>').encode())
        self.assertIn('Example',[ac.text(x) for x in ft.link_runs(p)])
        doc=Document()
        outer=doc.add_paragraph()
        box=ET.SubElement(outer.add_run()._r,ft.W+'txbxContent')
        box.append(p)
        out=io.BytesIO()
        doc.save(out)
        data=ac.normalize(out.getvalue(),{})
        self.assertEqual(invariant(out.getvalue()),invariant(data))
        el=ac.parse(ac.pack(data)['word/document.xml']).find('.//'+ft.W+'txbxContent')
        self.assertTrue(len(list(el.iter(ft.W+'u')))>0)
        self.assertIn('web',[h['kind'] for h in ac.audit(data)['privacy']])

    def test_math(self):
        data=(ROOT/'examples/features/math.docx').read_bytes()
        d=ac.pack(data)
        root=ac.parse(d['word/document.xml'])
        for k in ('oMath','oMathPara','sSub','sSup','rad','f','nary','m'):
            self.assertTrue(len(list(root.iter(ft.M+k)))>0,k)
        self.assertIn(b'Cambria Math',d['word/document.xml'])
        self.assertIn(b'oMath',d['word/footnotes.xml'])
        self.assertEqual({ac.get(e,'val') for e in root.iter(ft.W+'vertAlign')},{'superscript','subscript'})
        self.assertIn(b'REF eq1',d['word/document.xml'])
        data=ac.create({'blocks':[{'text':'x_1 and x^2'},{'equation':{'frac':['a','b']}}]})
        self.assertIn('ambiguous-math',[h['kind'] for h in ac.audit(data)['privacy']])
        self.assertIn(b'x_1 and x^2',ac.pack(data)['word/document.xml'])

    def test_profiles(self):
        for name in ex.PROFILES:
            for f in [ROOT/'examples/theses'/(name+'.docx'),ROOT/'templates'/(name+'-template.docx')]:
                data=f.read_bytes()
                cfg=ac.configure(name,{})
                root=ac.parse(ac.pack(data)['word/document.xml'])
                fields=' '.join(x.text or '' for x in root.iter(ft.W+'instrText'))
                for code in ['TOC','SEQ Figure','SEQ Table','SEQ Equation','REF eq1']:
                    self.assertIn(code,fields)
                self.assertIn('Generic Template',ac.text(root))
                self.assertEqual([ac.get(el,'fmt','decimal') for el in root.iter(ft.W+'pgNumType')],['lowerRoman','decimal'])
                self.assertEqual('研究成果列表' in ac.text(root),'outputs' in cfg['back'])
                new=ac.normalize(data,{})
                self.assertEqual(invariant(new),invariant(data))
                self.assertEqual(ac.normalize(new,{}),new)
        for f in (ROOT/'examples/features').glob('*.docx'):
            ac.configure('academic-cn',{})
            data=f.read_bytes()
            new=ac.normalize(data,{})
            self.assertEqual(invariant(data),invariant(new))
            self.assertEqual(new,ac.normalize(new,{}))

    def test_priority_and_heading_recovery(self):
        with self.assertRaises(ValueError):ac.configure('University_Custom',{})
        cfg=ac.configure('University_Custom',dict(spec=dict(body=10,line=2),school=dict(body=11,line=1.3),overrides=dict(body=13)))
        self.assertEqual((cfg['body'],cfg['line']),(13,1.3))
        doc=Document()
        doc.add_paragraph('第一章 模型')
        doc.add_paragraph('1.2 记号')
        doc.add_paragraph('1.2.1 变量')
        doc.add_paragraph('x_1')
        data=io.BytesIO()
        doc.save(data)
        data=data.getvalue()
        self.assertEqual(data,ac.normalize(data,dict(formal_template=True)))
        result=ac.normalize(data,{})
        self.assertEqual([p['style'] for p in ac.audit(result)['paragraphs']][:3],['heading 1','heading 2','heading 3'])
        self.assertEqual(invariant(data),invariant(result))
        self.assertEqual(result,ac.normalize(result,{}))
