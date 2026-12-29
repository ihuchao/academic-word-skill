import json, subprocess, sys, tempfile, unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as ET
from hashlib import sha256

ROOT = Path(__file__).resolve().parents[1]
EX = ROOT/'examples'
def run(*args):
    subprocess.run([sys.executable, ROOT/'scripts/academic.py', *args], check=True)

def structure(path):
    with ZipFile(path) as z:
        root = ET.fromstring(z.read('word/document.xml'))
        media = {n:sha256(z.read(n)).hexdigest() for n in z.namelist() if n.startswith('word/media/')}
        tags = 'p tbl tr tc gridSpan vMerge hMerge numId ilvl pStyle t br drawing'.split()
        events = [(ET.QName(e).localname, e.text, sorted(e.attrib.values()) if ET.QName(e).localname in ('numId','ilvl','pStyle','vMerge','gridSpan','hMerge') else []) for e in root.iter() if ET.QName(e).localname in tags]
        return events, media, z.read('word/_rels/document.xml.rels')

class Workflow(unittest.TestCase):
    def test_reports(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp)
            before = EX/'research-report-before.docx'
            after = EX/'research-report-after.docx'
            self.assertEqual(structure(before), structure(after))
            for src,dst in [(before,p/'one.docx'), (p/'one.docx',p/'two.docx')]:
                run('normalize',src,dst,'--plan',EX/'plan.json')
            self.assertEqual(structure(after),structure(p/'one.docx'))
            self.assertEqual((p/'one.docx').read_bytes(),(p/'two.docx').read_bytes())
            run('audit',p/'two.docx',p/'audit.json')
            a=json.loads((p/'audit.json').read_text(encoding='utf-8'))
            self.assertFalse(a['issues'])
            self.assertEqual(a['counts']['word/document.xml']['tbl'],3)
            self.assertEqual(len(a['media']),1)
            self.assertIn('heading 2',[x['style'] for x in a['paragraphs']])

    def test_create(self):
        with tempfile.TemporaryDirectory() as tmp:
            out=Path(tmp)/'report.docx'
            run('create',EX/'blocks.json',out)
            with ZipFile(out) as z:
                doc=ET.fromstring(z.read('word/document.xml'))
                self.assertEqual(len(doc.findall('.//{*}outlineLvl')),2)
                self.assertIsNotNone(doc.find('.//{*}tbl'))
                self.assertIn('ListNumber',z.read('word/document.xml').decode())
if __name__=='__main__':
    unittest.main()

