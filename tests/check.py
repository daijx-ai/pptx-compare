from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import base64,json,sys,subprocess
data=json.loads(Path('docs/demo.js').read_text().split('=',1)[1].rstrip(';\n'))
for i,v in enumerate(['before','after']):
    images=sorted(Path('demo',v).glob('*.png'))
    assert [base64.b64decode(s) for s in data[i]]==[p.read_bytes() for p in [Path('demo',v+'.pptx'),*images]]
with ZipFile('docs/pptx-compare.zip') as z:
    assert z.testzip() is None
    for name in z.namelist():
        p=Path(name.split('/',1)[1])
        if p.name=='example.html':p=Path('docs')/p
        if p.name!='README.md':assert z.read(name)==p.read_bytes(),name
with TemporaryDirectory() as d:
    for v,code in [('before',0),('after',1)]:
        output=Path(d,v+'.html')
        cmd=[sys.executable,'compare.py','demo/before.pptx','demo/'+v+'.pptx','-o',output]
        if code:cmd+=['--expect-text','1']
        assert subprocess.run(cmd).returncode==code
        report=output.read_text()
        if code:assert all(k in report for k in ['4 组页面需复核','「128」 → 「182」','图片缺失','原 3 → 改 4'])
