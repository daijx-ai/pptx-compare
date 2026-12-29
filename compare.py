"""Local, read-only PPTX comparison. See README.md for coverage and exit codes."""
import argparse
import base64
from collections import Counter
from dataclasses import dataclass
from hashlib import sha256
from html import escape as esc
from io import BytesIO
from pathlib import Path
import posixpath
import re
import sys
import unicodedata
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile

P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
M = 1024 * 1024


def require(ok, reason):
    if not ok:
        raise ValueError(reason)


def xml(z, key):
    require(z.getinfo(key).file_size <= 8*M, 'XML 超过 8 MiB')
    raw = z.read(key).decode('utf-8-sig')
    require('\x00' not in raw and '<!DOCTYPE' not in raw and '<!ENTITY' not in raw,
            '拒绝 DTD、实体或非 UTF-8 XML')
    return ET.fromstring(raw)


def relationships(z, keys):
    tables = {}
    for k in keys:
        if not k.lower().endswith('.rels'):
            continue
        folder, name = posixpath.split(k)
        parent = posixpath.dirname(folder)
        table = tables[posixpath.join(parent, name[:-5])] = {}
        for e in xml(z, k):
            rid = e.attrib['Id']
            target = unquote(e.attrib['Target'])
            require(e.get('TargetMode', 'Internal') == 'Internal'
                    and not re.search(r'[:\\]|^//', target), '包含外链，已停止，未加载链接')
            require(rid not in table, '关系 ID 重复')
            table[rid] = posixpath.normpath(posixpath.join(parent, target)).lstrip('/')
    return tables


def styling(node):
    # Keep direct formatting, crop and rotation. Text and geometry have separate evidence.
    for el in node.iter():
        if el.tag == A+'t' or not (el.text or '').strip():
            el.text = None
        el.tail = None
        if el.tag in (A+'off', A+'ext'):
            el.attrib.clear()
        for key in (R+'embed', R+'id', 'dirty'):
            el.attrib.pop(key, None)
    return sha256(ET.tostring(node)).digest()


C = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
TITLE = re.compile(r'(?:标题|副标题|主标题|title|subtitle|heading|slide title)\s*\d*', re.I)
SCOPE = re.compile(r'单位|范围|口径|币种|时段|期间|地区|区域|统计对象|^\s*(?:[百千万亿]*元|美元|%|‰)\s*$|\b(?:units?|scope|range|currency|period|region)\b', re.I)


def chart_points(root):
    # Key by the series and point index in the cache. Never follow a workbook.
    points = {}
    for series in root.iter(C+'ser'):
        idx = series.find(C+'idx')
        if idx is None or not idx.get('val'):
            return None
        title = series.findtext(C+'tx//'+C+'v')
        cat, values = series.find(C+'cat'), series.find(C+'val')
        if not title or cat is None or values is None:
            return None
        def read_points(container):
            result = {}
            for point in container.iter(C+'pt'):
                key, val = point.get('idx'), point.findtext(C+'v')
                if not key or not val or key in result:
                    return None
                result[key] = val
            count = container.find('.//'+C+'ptCount')
            if count is None or count.get('val') != str(len(result)):
                return None
            return result
        labels, data = read_points(cat), read_points(values)
        if not labels or not data or labels.keys() != data.keys():
            return None
        for i, val in data.items():
            key = (idx.get('val'), i)
            if key in points:
                return None
            points[key] = (title, labels[i], val)
    return points or None


def image_hashes(node, refs, z, media):
    hashes = []
    for blip in node.iter(A+'blip'):
        path = refs.get(blip.get(R+'embed'))
        if path not in media:
            try:
                media[path] = sha256(z.read(path)).digest() if path and z.getinfo(path).file_size else None
            except KeyError:
                media[path] = None
        hashes.append(media[path])
    return tuple(hashes)


@dataclass
class Shape:
    name: str
    kind: str
    box: tuple | None
    text: str
    images: tuple
    style: bytes
    heading: bool
    chart: dict | None


@dataclass
class Slide:
    n: int
    sid: str
    parts: dict
    background: bytes
    background_images: tuple
    layout: str
    hidden: bool
    warnings: list

    @property
    def anchor(self):
        return tuple(s.text for s in self.parts.values() if s.text)

    @property
    def signature(self):
        return tuple((s.kind, s.text, s.box, s.images, s.style) for s in self.parts.values()), self.background, self.background_images


def read_slide(z, rels, key, n, sid, media, names):
    root = xml(z, key)
    tree = root.find(P+'cSld/'+P+'spTree')
    require(root.tag == P+'sld' and tree is not None, '无法解析幻灯片')
    refs = rels.get(key, {})
    parts, warnings = {}, []
    if root.find(P+'timing') is not None:
        warnings.append('含动画，需在 PowerPoint 核对播放效果')
    for el in tree:
        if el.tag in (P+'nvGrpSpPr', P+'grpSpPr', P+'extLst'):
            continue
        kind = el.tag.split('}')[-1]
        if kind not in ('pic', 'sp', 'cxnSp', 'graphicFrame'):
            warnings.append('组合或特殊对象未解析')
            continue
        meta = el.find('./*/'+P+'cNvPr')
        require(meta is not None, '缺少元素标识')
        ident = meta.attrib['id']
        require(ident not in parts, '元素 ID 重复，无法对齐')
        name = meta.get('name') or '#'+ident
        xfrm = el.find(P+'spPr/'+A+'xfrm') if kind != 'graphicFrame' else el.find(P+'xfrm')
        box = None
        if xfrm is not None:
            off, ext = xfrm.find(A+'off'), xfrm.find(A+'ext')
            if off is not None and ext is not None:
                box = tuple(int(v) for v in (off.get('x'), off.get('y'), ext.get('cx'), ext.get('cy')))
        if box is None:
            warnings.append(f'{name} 无直接坐标，需核对母版')
        lines = [''.join('\n' if t.tag == A+'br' else t.text or ''
                         for t in para.iter() if t.tag in (A+'t', A+'br'))
                 for para in el.iter(A+'p')]
        images = image_hashes(el, refs, z, media)
        if kind == 'pic' and not images:
            images = (None,)
        if None in images:
            warnings.append(f'{name} 图片缺失或引用失效')
        chart = None
        if kind == 'graphicFrame':
            link = el.find('.//'+C+'chart')
            if link is None:
                warnings.append('复杂对象仅检查外框和直接文字')
            else:
                path = refs.get(link.get(R+'id'))
                if path and path.startswith('ppt/charts/') and path in names:
                    chart = chart_points(xml(z,path))
                if not chart:
                    warnings.append(f'{name} 图表缓存缺失或不完整，无法核对数据')
        ph = el.find('.//'+P+'ph')
        heading = bool(TITLE.fullmatch(name) or (ph is not None and ph.get('type') in ('title','ctrTitle','subTitle')))
        parts[ident] = Shape(name, kind, box, '\n'.join(lines), images, styling(el), heading, chart)
    bg = root.find(P+'cSld/'+P+'bg')
    bg_images = image_hashes(bg, refs, z, media) if bg is not None else ()
    if None in bg_images:
        warnings.append('背景图片引用失效，无法核对')
    layout = next((v for v in refs.values() if v.startswith('ppt/slideLayouts/')), '')
    return Slide(n, sid, parts, styling(bg) if bg is not None else b'', bg_images, layout,
                 root.get('show', '1') in ('false', '0'), warnings)


def read_deck(path):
    require(path.suffix.lower()=='.pptx' and path.is_file() and path.stat().st_size<=128*M,
            '需要本地 PPTX 文件，上限 128 MiB')
    with ZipFile(path) as z:
        keys = z.namelist()
        names = set(keys)
        require(len(keys) == len(names) <= 6000 and sum(x.file_size for x in z.infolist()) <= 256*M,
                '文件过大或包含重复条目')
        require(not any(re.search('vba|activex|embeddings/', k, re.I) for k in keys)
                and 'macroenabled' not in ET.tostring(xml(z, '[Content_Types].xml'),encoding='unicode').lower(),
                '不支持宏、ActiveX 或嵌入对象（含 Excel），未读取工作簿')
        rels = relationships(z, keys)
        main = 'ppt/presentation.xml'
        deck = xml(z, main)
        size = deck.find(P+'sldSz')
        require(size is not None, '不支持此文档格式或缺少页面尺寸')
        size = int(size.attrib['cx']), int(size.attrib['cy'])
        require(min(size)>0, '无效页面尺寸')
        slides, seen, media = [], set(), {}
        for n, el in enumerate(deck.findall(P+'sldIdLst/'+P+'sldId'),1):
            sid, key = el.attrib['id'], rels[main][el.attrib[R+'id']]
            require(n<=120 and key not in seen and sid not in seen, '超过 120 页或页面标识重复')
            seen.update((sid,key))
            slides.append(read_slide(z,rels,key,n,sid,media,names))
        require(slides,'没有可识别的幻灯片')
        shared = {k:sha256(z.read(k)).digest() for k in keys
                  if k.startswith(('ppt/slideLayouts/', 'ppt/slideMasters/', 'ppt/theme/')) and not k.endswith('/')}
        return slides, size, shared


def align(old, new):
    # Unique intact content survives re-export with regenerated IDs. Then use
    # identical text (for moved images), and finally stable presentation IDs.
    pairs, used = {}, set()
    for field in ('signature','anchor','sid'):
        a = Counter(getattr(s,field) for s in old)
        b = Counter(getattr(s,field) for s in new)
        index = {getattr(s,field):s for s in new}
        for s in old:
            key = getattr(s,field)
            if s.n not in pairs and key and a[key]==b[key]==1 and index[key].n not in used:
                pairs[s.n] = index[key]
                used.add(index[key].n)
    rows = [(s,pairs.get(s.n)) for s in old]+[(None,t) for t in new if t.n not in used]
    return rows


def location(box, size):
    if box is None:
        return '位置未知'
    x,y,w,h = box
    i,j = [max(0,min(2,int(3*v/d))) for v,d in zip((x+w/2,y+h/2),size)]
    return ('左上','上方','右上','左侧','中间','右侧','左下','下方','右下')[3*j+i]


def coords(box):
    return '、'.join(f'{v/36000:.5f}'.rstrip('0').rstrip('.') for v in box) if box is not None else '未知'


# Compare tokens, never floating-point values. Keep signs, currencies and ratio punctuation.
QUANTITY = re.compile(r"(?:(?:[+±−(–-]|(?:[¥$€£₩₹₽¢₫₺₿]|US\$|HK\$|USD|CNY|RMB|EUR|GBP|JPY|HKD|CAD|AUD|人民币|美元|欧元|港币|日元|英镑))\s*){0,3}(?:\d+(?:[.,:/]\d+)*|[.,]\d+)(?:[eE][+−-]?\d+)?(?:\s*(?:[%‰‱]|个百分点|万亿|百万|千万|千|万|亿|[kmb](?![a-z])|元|块|(?:[¥$€£₩₹₽¢₫₺₿]|US\$|HK\$|USD|CNY|RMB|EUR|GBP|JPY|HKD|CAD|AUD|人民币|美元|欧元|港币|日元|英镑))){0,3}", re.IGNORECASE)


def quantities(value):
    normalized = unicodedata.normalize("NFKC", value)
    return [re.sub(r"\s+", "", token) for token in QUANTITY.findall(normalized)]


def changes(a,b,moved,planned,sizes):
    issues, expected, marks, textboxes = [], [], set(), []
    numeric_change = False
    for label,s in [('原版',a),('改版',b)]:
        if s:
            issues.extend(label+' · '+w for w in dict.fromkeys(s.warnings))
    if a is None or b is None:
        issues.append('新增页或未能配对' if not a else '原页缺失或未能配对')
        marks.update((a or b).parts)
        return issues, expected, marks, textboxes
    if moved:
        issues.append(f'顺序改变，原第 {a.n} 页现在排在第 {b.n} 页' if a.n!=b.n else '此页与其他页的先后顺序改变')
    if a.sid != b.sid:
        issues.append('页面 ID 变化，已按内容配对，请核对页序')
    if a.hidden != b.hidden:
        issues.append('页面已隐藏' if b.hidden else '页面取消隐藏')
    if a.background_images != b.background_images:
        issues.append('背景图片内容或编码变化，未识别图中文字')
    if a.background != b.background:
        issues.append('页面背景定义有变化')
    if a.layout != b.layout:
        issues.append('引用的版式有变化')
    common = a.parts.keys() & b.parts.keys()
    if [k for k in a.parts if k in common] != [k for k in b.parts if k in common]:
        issues.append('元素叠放顺序改变')
    for k in dict.fromkeys([*a.parts,*b.parts]):
        x, y = a.parts.get(k), b.parts.get(k)
        obj = x or y
        prefix = f'{(a or b).n}#{k} · '+location(obj.box,sizes[0 if x else 1])+' · '+obj.name+'　'
        start = len(issues)+len(expected)
        if not x or not y:
            kind = '图片' if obj.images else '元素'
            issues.append(prefix + (kind+'缺失' if x else '新增'+kind) + ('　'+obj.text if obj.text else ''))
        else:
            if x.kind != y.kind:
                issues.append(prefix+'元素类型变化')
            if x.chart != y.chart:
                before, after = x.chart or {}, y.chart or {}
                for point in sorted(before.keys() | after.keys()):
                    old, new = before.get(point), after.get(point)
                    if old == new:
                        continue
                    if old and new and old[:2] == new[:2]:
                        detail = f'{old[0]} · {old[1]} · {old[2]} → {new[2]}'
                    else:
                        detail = ' → '.join(' · '.join(v) if v else '—' for v in (old,new))
                    issues.append(prefix+'图表缓存　'+detail)
            if x.text != y.text:
                digits = quantities(x.text) != quantities(y.text)
                numeric_change |= digits
                scope = any(SCOPE.search(v) for v in (x.name,y.name,x.text,y.text))
                allowed = k in planned or ('' in planned and x.heading and y.heading)
                is_expected = allowed and not (digits or scope) and x.kind==y.kind=='sp' and bool(x.text.strip() and y.text.strip())
                message = prefix+('数字' if digits else '单位或范围' if scope else '文字')+f'　「{x.text}」 → 「{y.text}」'
                (expected if is_expected else issues).append(message)
                if x.box and x.box==y.box and sizes[0]==sizes[1]:
                    textboxes.append(x.box)
            if x.box != y.box:
                if x.box and y.box:
                    if x.box[:2]!=y.box[:2]:
                        issues.append(prefix+f'位置 (左、上)　{coords(x.box[:2])} → {coords(y.box[:2])} mm')
                    if x.box[2:]!=y.box[2:]:
                        issues.append(prefix+f'尺寸 (宽、高)　{coords(x.box[2:])} → {coords(y.box[2:])} mm')
                else:
                    issues.append(prefix+'坐标定义变化')
            if x.images != y.images:
                issues.append(prefix+('图片缺失' if len(y.images)<len(x.images) or None in y.images else '图片内容或编码变化'))
            if x.style != y.style:
                issues.append(prefix+'样式或其他属性变化，需目视核对')
        if len(issues)+len(expected)>start:
            marks.add(k)
    if planned and not expected and not numeric_change and not any('单位或范围　' in i for i in issues):
        issues.append('声明了改字，未找到可对应的文字替换')
    return issues,expected,marks,textboxes


def png_set(folder, slides):
    require(folder.is_dir(), 'PNG 目录不存在')
    result = {}
    for path in folder.iterdir():
        if path.suffix.lower()!='.png':
            continue
        number = re.search(r'(\d+)$', path.stem)
        require(number is not None and int(number[1]) not in result,'PNG 名称应以唯一页码结尾')
        require(path.is_file() and path.stat().st_size <= 24*M,'单张 PNG 文件过大')
        result[int(number[1])] = path
    require(set(result)==set(range(1,len(slides)+1)), 'PNG 页码必须从 1 连续覆盖全部页，含隐藏页')
    return result


def read_png(path, size):
    from PIL import Image
    with Image.open(path,formats=['PNG']) as im:
        require(im.width*im.height <= 12_000_000 and im.n_frames==1, '请提供不超过 1200 万像素的静态 PNG')
        require(abs((im.width/im.height)/(size[0]/size[1])-1)<.01,'PNG 宽高比与页面不符')
        rgba = im.convert('RGBA')
        paper = Image.new('RGB',im.size,'white')
        paper.paste(rgba,mask=rgba.getchannel('A'))
        return paper


def inline(im):
    buf = BytesIO()
    im.thumbnail((1200,900))
    im.save(buf,format='PNG')
    return '<img alt="页面对照" src="data:image/png;base64,'+base64.b64encode(buf.getvalue()).decode()+'">'


def pixels(images, textboxes, size, issues, expected):
    from PIL import Image, ImageChops, ImageDraw
    a,b = images
    if a is None or b is None:
        return '<div class="blank">无对应页</div>', '整页未配对'
    if a.size!=b.size:
        issues.append('截图分辨率不同，未逐像素比较')
        return '<div class="blank">尺寸不一致</div>', '未计算差异区域'
    r,g,blue = ImageChops.difference(a,b).split()
    mask = ImageChops.lighter(ImageChops.lighter(r,g),blue).point(lambda d:255 if d>32 else 0)
    w,h = a.size
    count = mask.histogram()[255]
    outside = mask.copy()
    pen = ImageDraw.Draw(outside)
    for x,y,cx,cy in textboxes:
        if cx>0 and cy>0:
            pen.rectangle((x*w/size[0],y*h/size[1],(x+cx)*w/size[0],(y+cy)*h/size[1]),fill=0)
    extra = outside.histogram()[255]
    if extra >= max(24,w*h*.0005):
        left,top,right,bottom = outside.getbbox()
        where = '全页范围' if right-left>w*.75 and bottom-top>h*.75 else location((left,top,right-left,bottom-top),(w,h))
        if textboxes:
            where += '（改字框外）'
        issues.append(f'{where}有明显画面变化，涉及全页 {extra/(w*h):.2%} 的像素')
    if not count and (expected or any('数字　' in p or '文字　' in p for p in issues)):
        issues.append('文字有改动，截图未见差异，请核对截图版本或文字是否被遮住')
    overlay = Image.blend(b.convert('L').convert('RGB'),Image.new('RGB',b.size,'white'),.63)
    overlay.paste('#c53224' if issues else '#047561' if expected else '#516a68',mask=mask)
    return inline(overlay), f'差异区域　{count/(w*h):.2%}'


def sketch(slide, size, marks, color, overlay=None):
    if slide is None:
        return '<div class="blank">无对应页</div>'
    w,h = size
    result = [f'<svg viewBox="0 0 960 {960*h/w:.2f}" role="img" aria-label="元素框示意">']
    for s,old in ([(slide,False),(overlay,True)] if overlay else [(slide,False)]):
        for key,obj in s.parts.items():
            if not obj.box or (old and key not in marks):
                continue
            x,y,cx,cy = (v*960/w for v in obj.box)
            c = color if key in marks else '#a3b9c1'
            fill = 'none' if old else (c if key in marks else '#d3e2e8')
            dash = 'stroke-dasharray="10 6"' if old else ''
            result.append(f'<rect x="{x:g}" y="{y:g}" width="{cx:g}" height="{cy:g}" fill="{fill}" fill-opacity=".18" stroke="{c}" stroke-width="3" {dash}/>')
            if not old and cy>15 and cx>30:
                label = (obj.text or ('▧ '+obj.name if obj.images else obj.name)).splitlines()[0]
                label = ' '.join(label.split())
                limit = max(1,int((cx-8)/25))
                if len(label)>limit:
                    label = label[:limit-1]+'…'
                result.append(f'<text x="{x+5:g}" y="{y+min(cy*.72,30):g}" font-size="{min(25,cy*.72):g}" fill="#12363c">{esc(label)}</text>')
    return ''.join(result)+'</svg>'


CSS = """
*{box-sizing:border-box}
body{margin:0;background:#f3f6f5;font:16px/1.6 system-ui,sans-serif;color:#183b3a}
main{max-width:1400px;margin:auto;padding:32px 4vw 64px}
header{margin-bottom:26px;overflow-wrap:anywhere}h1,h2,p{margin:0}h1{font-size:clamp(26px,3vw,40px);letter-spacing:-.04em;margin:6px 0}
small,figcaption,footer{color:#516a68;font-size:14px}nav{display:flex;flex-wrap:wrap;gap:9px;margin:18px 0}
a{color:#135e58;text-underline-offset:4px}
nav a{background:white;padding:6px 13px;border:1px solid #cddbd6;border-radius:6px;text-decoration:none}
nav a.warn{color:#a1301e}a:hover{background:#e8f1ee}
article{background:white;border-radius:12px;padding:22px 25px;margin:0 0 18px;border:1px solid #dce5e1;scroll-margin:12px;break-inside:avoid}
article:target{outline:2px solid #548581}
h2{font-size:21px}h2 span{font-size:15px;margin-left:14px;color:#027262}
.warn h2 span,li{color:#a3311d}li.good{color:#027262}
ul{padding-left:20px;margin:10px 0}li{white-space:pre-wrap;overflow-wrap:anywhere}
section{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:16px;margin:14px 0 5px}
figure{margin:0}figcaption{margin-bottom:6px}img,svg,.blank{width:100%;display:block;border-radius:4px;outline:1px solid #dce5e1}
.blank{padding:18%;text-align:center;background:#f4f6f5}footer{margin-top:24px}b{font-weight:650}
@media(max-width:780px){section{grid-template-columns:1fr}article{padding:16px}h2 span{display:block;margin:4px 0}}
"""


def report(old,new,sizes,expect,images,names,shared_changed):
    pairs = align(old,new)
    alert = ['母版、版式或主题文件有变化，请查看受影响页面'] if shared_changed else []
    if len(old)!=len(new):
        alert.append(f'页数变化　{len(old)} → {len(new)}')
    if sizes[0]!=sizes[1]:
        alert.append(f'页面尺寸变化　{coords(sizes[0])} → {coords(sizes[1])} mm')
    rows = []
    total = 0
    for a,b in pairs:
        moved = a and b and any(c and d and (c.n-a.n)*(d.n-b.n)<0 for c,d in pairs)
        planned = expect.get(a.n,set()) if a else set()
        issues,expected,marks,boxes = changes(a,b,moved,planned,sizes)
        if images:
            pics = [read_png(paths[s.n],size) if s else None
                    for paths,s,size in zip(images,(a,b),sizes)]
            delta,caption = pixels(pics,boxes,sizes[0],issues,expected)
            views = [inline(pic) if pic else '<div class="blank">无对应页</div>' for pic in pics]
        else:
            color = '#be311f' if issues else '#047561'
            views = [sketch(s,size,set(),color) for s,size in zip((a,b),sizes)]
            delta = sketch(b or a,sizes[1 if b else 0],marks,color,a if b else None)
            caption = '元素变化　虚线为原位置' if marks else '无可标注的元素框变化'
        x = str(a.n) if a else '—'
        y = str(b.n) if b else '—'
        title = f'原 {x} → 改 {y}'
        state = '需复核' if issues else '已声明改字' if expected else '所查项未见变化'
        css = 'warn' if issues else 'ok'
        key = 'p'+str(len(rows)+1)
        nav = f'<a class="{css}" href="#{key}">{title} · {state}</a>'
        details = ''.join(f'<li>{esc(s)}</li>' for s in issues)+''.join(
            f'<li class="good">已声明改字 · {esc(s)}</li>' for s in expected)
        figs = ''.join(f'<figure><figcaption>{label}</figcaption>{data}</figure>'
                       for label,data in zip((f'原版　第 {x} 页',f'改版　第 {y} 页',caption),[*views,delta]))
        body = f'<article id="{key}" class="{css}"><h2>{title}<span>{state}</span></h2><ul>{details}</ul><section>{figs}</section></article>'
        total += len(body)
        require(total<=96*M,'报告过大，请降低 PNG 分辨率或缩小文件')
        rows.append((bool(issues),nav,body))
    count = sum(row[0] for row in rows)
    headline = f'{count} 组页面需复核' if count else '有全局变化需复核' if alert else '所查范围未发现未声明变化'
    mode = ('已对照本地 PNG。红色标出需复核页的差异，绿色标出已声明的改字。改字框内的像素变化不单独判定为版式问题。'
            if images else '仅对照文件结构。下图为元素框示意，未核对实际渲染。图片只显示占位框，文字可能截短。')
    msg = '　'.join(alert)
    declared = '、'.join(str(n)+('#'+key if key else '') for n in sorted(expect) for key in sorted(expect[n])) or '无'
    page = f"""<!doctype html><html lang="zh-CN"><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src data:; base-uri 'none'; form-action 'none'">
<title>幻灯片对照 · {headline}</title><style>{CSS}</style>
<main id="top"><header><small>幻灯片对照　 /　 {esc(names[0])} ({len(old)} 页) → {esc(names[1])} ({len(new)} 页)</small>
<h1>{headline}</h1><b>{msg}</b><p>计划改字　{declared}。单填页码仅限标题或副标题。数字、单位和范围变化仍需复核。{mode}</p>
<nav>{''.join(r[1] for r in rows)}</nav>
<small>优先展示需复核页。页面按内容和页面 ID 配对，重复页或重新生成的文件可能配错。结果不能替代 PowerPoint 实机检查。</small></header>
{''.join(r[2] for r in sorted(rows,key=lambda r:not r[0]))}
<footer>仅检查普通页面上的直接元素。仅比较支持的图表缓存，不核实工作簿。母版、主题、动画、组合和备注等未完整覆盖。声明页内的改字仍需逐条核对。　<a href="#top">回到页码</a></footer></main></html>"""
    return page, bool(count or alert),headline


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('before',type=Path)
    ap.add_argument('after',type=Path)
    ap.add_argument('--expect-text',metavar='1,3#4',help='Expected title pages or page#object IDs. Numbers, units and scope still require review.')
    ap.add_argument('--png',nargs=2,metavar=('BEFORE_DIR','AFTER_DIR'),type=Path,help='Two sets of trusted local numbered PNGs')
    ap.add_argument('-o','--output',type=Path,default=Path('comparison.html'))
    args = ap.parse_args()
    try:
        require(args.output.suffix.lower()=='.html','输出文件应为新建的 .html')
        old,sz1,shared1 = read_deck(args.before)
        new,sz2,shared2 = read_deck(args.after)
        expected = {}
        for spec in args.expect_text.split(',') if args.expect_text is not None else []:
            require(re.fullmatch(r'[1-9][0-9]*(?:#[0-9]+)?',spec.strip()),'请填写原页码或页码#对象编号')
            page, _, key = spec.strip().partition('#')
            n = int(page)
            require(n<=len(old) and (not key or key in old[n-1].parts),'原页码或对象编号不存在')
            expected.setdefault(n,set()).add(key)
        pngs = [png_set(d,s) for d,s in zip(args.png,(old,new))] if args.png else None
        page,flag,headline = report(old,new,(sz1,sz2),expected,pngs,(args.before.name,args.after.name),shared1!=shared2)
        with args.output.open('x',encoding='utf-8') as f:
            f.write(page)
        print(headline, '·', '结构 + PNG' if pngs else '仅结构，未核对渲染', '·',args.output)
        return int(flag)
    except FileExistsError:
        print('输出已存在，请用 -o 指定新文件。原报告未更新。',file=sys.stderr)
    except (OSError, ValueError, KeyError, SyntaxError, BadZipFile, ImportError, RuntimeError, TypeError, OverflowError) as e:
        print('比较未完成，请检查输入和依赖。',e,file=sys.stderr)
    return 2


if __name__=='__main__':
    sys.exit(main())
