import json, re, subprocess, sys, unittest, urllib.request, urllib.error
from pathlib import Path
from io import BytesIO
import base64
from openpyxl import load_workbook

class HTTPTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.proc = subprocess.Popen([sys.executable, 'studio.py', '--port', '0'], cwd=Path(__file__).resolve().parent, stdout=subprocess.PIPE, text=True)
        line = cls.proc.stdout.readline().strip()
        cls.url = line.split()[-1]
        with urllib.request.urlopen(cls.url) as r:
            cls.html = r.read().decode()
        cls.token = re.search(r"token='([0-9a-f]+)'", cls.html).group(1)
    @classmethod
    def tearDownClass(cls):
        cls.proc.terminate(); cls.proc.wait(timeout=10); cls.proc.stdout.close()
    def post(self, action, payload, token=None, origin=None):
        req=urllib.request.Request(self.url+'/api/'+action, data=json.dumps(payload).encode(), headers={'Content-Type':'application/json','X-Local-Token':self.token if token is None else token,'Origin':self.url if origin is None else origin})
        with urllib.request.urlopen(req,timeout=10) as response:
            return json.load(response)
    def test_demo_and_full_http_merge(self):
        files=self.post('demo',{})['files']; self.assertEqual(len(files),7)
        metadata=self.post('inspect',{'files':files})['files']; self.assertEqual(sum(len(m['sheets']) for m in metadata),14)
        manifest=[{'file':m['name'],'sheets':{s['name']:{'Record ID':'Code','Employee':'Staff','Department':'Unit'} for s in m['sheets']}} for m in metadata]
        result=self.post('merge',{'files':files,'manifest':manifest});self.assertEqual(result['stats']['Active'],42)
        wb=load_workbook(BytesIO(base64.b64decode(result['workbook']['data']))); self.assertEqual(wb['Master'].max_row,43);wb.close()
    def test_invalid_session(self):
        for kwargs in ({'token':'wrong'},{'origin':'https://example.com'}):
            with self.assertRaises(urllib.error.HTTPError) as e: self.post('demo',{},**kwargs)
            self.assertEqual(e.exception.code,403)
    def test_invalid_workbook(self):
        with self.assertRaises(urllib.error.HTTPError) as e:self.post('inspect',{'files':[{'name':'bad.xlsx','data':'aGVsbG8='}]})
        self.assertEqual(e.exception.code,400)
    def test_path_traversal_rejected(self):
        with self.assertRaises(urllib.error.HTTPError) as e:self.post('inspect',{'files':[{'name':'../bad.xlsx','data':'aGVsbG8='}]})
        self.assertEqual(e.exception.code,400)

if __name__=='__main__':unittest.main()
