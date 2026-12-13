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
        if p.name=='README.md':
            assert '数字变化仍需复核' in z.read(name).decode()
        else:
            assert z.read(name)==p.read_bytes(),name
with TemporaryDirectory() as d:
    for v,code in [('before',0),('after',1)]:
        output=Path(d,v+'.html')
        cmd=[sys.executable,'compare.py','demo/before.pptx','demo/'+v+'.pptx','-o',output]
        if code:cmd+=['--expect-text','1']
        assert subprocess.run(cmd).returncode==code
        report=output.read_text()
        if code:assert all(k in report for k in ['4 组页面需复核','「128」 → 「182」','图片缺失','原 3 → 改 4'])

# Rebuild actual slide 2 in two otherwise identical PPTX files.
with TemporaryDirectory() as d:
    def revised(name,title,kpi):
        path=Path(d,name+'.pptx')
        with ZipFile('demo/before.pptx') as src,ZipFile(path,'w') as out:
            for key in src.namelist():
                raw=src.read(key)
                if key=='ppt/slides/slide2.xml':
                    assert b'Survey sites' in raw and b'>128<' in raw
                    raw=raw.replace(b'Survey sites',title.encode()).replace(b'>128<',b'>'+kpi.encode()+b'<')
                out.writestr(key,raw)
        return path

    for n,(before,after,review) in enumerate(json.loads(Path('tests/quantities.json').read_text())):
        original=revised('a','Survey sites',before)
        edited=revised('b','Sites surveyed',after)
        report=Path(d,f'{n}.html')
        result=subprocess.run([sys.executable,'compare.py',original,edited,'--expect-text','2','-o',report],capture_output=True)
        assert result.returncode==int(review),(before,after,result.returncode,result.stderr)
        page=report.read_text()
        assert '已声明改字' in page and '「Survey sites」 → 「Sites surveyed」' in page
        if review:
            assert '1 组页面需复核' in page and f'数字　「{before}」 → 「{after}」' in page
