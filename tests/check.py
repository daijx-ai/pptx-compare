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
        result=subprocess.run([sys.executable,'compare.py',original,edited,'--expect-text','2' if review else '2#3,2#4','-o',report],capture_output=True)
        assert result.returncode==int(review),(before,after,result.returncode,result.stderr)
        page=report.read_text()
        assert '已声明改字' in page and '「Survey sites」 → 「Sites surveyed」' in page
        if review:
            assert '1 组页面需复核' in page and f'数字　「{before}」 → 「{after}」' in page

# Reuse the browser examples, including actual image relationships and chart caches.
import re
examples=json.loads(Path('docs/cases.js').read_text().split('=',1)[1].rstrip(';\n'))
with TemporaryDirectory() as d:
    folder=Path(d)
    for name,raw in examples.items():
        (folder/name).with_suffix('.pptx').write_bytes(base64.b64decode(raw))
    def verify(a,b,status,*terms,allow=None):
        dest=folder/(b+'-result.html')
        cmd=[sys.executable,'compare.py',folder/(a+'.pptx'),folder/(b+'.pptx'),'-o',dest]
        if allow:cmd+=['--expect-text',allow]
        result=subprocess.run(cmd,capture_output=True,text=True)
        text=dest.read_text() if dest.exists() else result.stderr
        assert result.returncode==status and all(term in text for term in terms),(a,b,result.returncode,result.stderr)
        if dest.exists():dest.unlink()
    def modify(a,b,part,fn):
        with ZipFile(folder/(a+'.pptx')) as src,ZipFile(folder/(b+'.pptx'),'w') as out:
            for key in src.namelist():
                raw=src.read(key)
                out.writestr(key,fn(raw) if key==part else raw)
    for key in ('unit0','background0','cached0'):
        verify(key,key,0,'未发现未声明变化')
    verify('unit0','unit1',1,'已声明改字','单位：万元」 → 「单位：元','四季度快报」 → 「四季度简报',allow='1')
    verify('background0','background1',1,'背景图片内容或编码变化')
    verify('cached0','cached1',1,'Gross margin (%) · Q4 · 6.31 → 6.13')
    modify('cached0','uncertain','ppt/charts/chart1.xml',lambda raw:re.sub(b'<c:numCache>.*?</c:numCache>',b'',raw,flags=re.S))
    verify('uncertain','uncertain',1,'图表缓存缺失或不完整')
    modify('unit0','wrong','ppt/slides/slide1.xml',lambda raw:raw.replace('应收账款'.encode(),'应付账款'.encode()))
    verify('unit0','wrong',1,'应付账款',allow='1#2')
    verify('unit0','wrong',0,'已声明改字',allow='1#4')
    modify('unit0','subtitle','ppt/slides/slide1.xml',lambda raw:raw.replace('标题'.encode(),'副标题'.encode()))
    modify('subtitle','legit','ppt/slides/slide1.xml',lambda raw:raw.replace('快报'.encode(),'简报'.encode()))
    verify('subtitle','legit',0,'已声明改字',allow='1')
    with ZipFile(folder/'cached0.pptx') as src,ZipFile(folder/'embedded.pptx','w') as out:
        for key in src.namelist():out.writestr(key,src.read(key))
        out.writestr('ppt/embeddings/book.xlsx',b'blocked')
    verify('cached0','embedded',2,'未读取工作簿')

# Reuse one ordered ZIP directory without weakening chart failures or ZIP checks.
import importlib.util,warnings
spec=importlib.util.spec_from_file_location('checked_compare',Path('compare.py'))
compare=importlib.util.module_from_spec(spec)
sys.modules[spec.name]=compare
spec.loader.exec_module(compare)
with TemporaryDirectory() as d:
    folder=Path(d)
    source=folder/'cached0.pptx'
    source.write_bytes(base64.b64decode(examples['cached0']))
    calls=[]
    class CountedZip(ZipFile):
        def namelist(self):
            calls.append(1)
            return super().namelist()
    compare.ZipFile=CountedZip
    try:
        original=compare.read_deck(source)
    finally:
        compare.ZipFile=ZipFile
    assert len(calls)==1,'read_deck must enumerate the ZIP directory only once'
    assert any(part.chart for slide in original[0] for part in slide.parts.values())
    chart='ppt/charts/chart1.xml'
    rels='ppt/slides/_rels/slide1.xml.rels'
    with ZipFile(source) as z:
        members=[(info,z.read(info)) for info in z.infolist()]
        raw_rels=z.read(rels)
    def rebuilt(name,change=lambda key,raw:raw,extra=(),first=False):
        path=folder/(name+'.pptx')
        with warnings.catch_warnings():
            warnings.simplefilter('ignore',UserWarning)
            with ZipFile(path,'w') as z:
                if first:
                    for key,raw in extra:z.writestr(key,raw)
                for info,raw in members:
                    raw=change(info.filename,raw)
                    if raw is not None:z.writestr(info,raw)
                if not first:
                    for key,raw in extra:z.writestr(key,raw)
        return path
    missing=rebuilt('missing',lambda key,raw:None if key==chart else raw)
    verify('missing','missing',1,'图表缓存缺失或不完整')
    outside=rebuilt('outside',lambda key,raw:raw.replace(b'/ppt/charts/',b'/ppt/other/') if key==rels else raw)
    verify('outside','outside',1,'图表缓存缺失或不完整')
    rebuilt('malformed',lambda key,raw:b'<broken' if key==chart else raw)
    verify('cached0','malformed',2,'比较未完成')
    rebuilt('large-xml',lambda key,raw:b' '*(8*1024*1024+1) if key==chart else raw)
    verify('cached0','large-xml',2,'XML 超过 8 MiB')
    rebuilt('duplicate',extra=[(chart,b'<duplicate/>')])
    verify('cached0','duplicate',2,'文件过大或包含重复条目')
    rebuilt('too-many',extra=[(f'customXml/item{i}.xml',b'<unused/>') for i in range(6001-len(members))])
    verify('cached0','too-many',2,'文件过大或包含重复条目')
    # Distinct .rels member names can map to one table: preserve ZIP order.
    replacement=[('ppt/slides/other/slide1.xml.rels',raw_rels.replace(b'/ppt/charts/',b'/ppt/other/'))]
    late=rebuilt('late-rels',extra=replacement)
    early=rebuilt('early-rels',extra=replacement,first=True)
    assert any(part.chart is None and part.kind=='graphicFrame' for slide in compare.read_deck(late)[0] for part in slide.parts.values())
    assert compare.read_deck(early)==original
