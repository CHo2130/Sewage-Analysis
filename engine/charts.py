"""차트 생성·삽입 (샘플 풍산 파일의 일별 수질 차트 서식 기반)
openpyxl로 저장한 xlsx(zip)에 DrawingML 차트를 직접 넣는다.
"""
import io
import re
import html
import zipfile
from pathlib import Path

A = Path(__file__).parent / 'assets'
def _rd(n): return (A / n).read_text(encoding='utf-8')

# ------------------------------------------------------------------ 꺾은선 서식 (샘플 차트 2 기준)
STY = {
    'plan': '<c:spPr><a:ln w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="sysDash"/></a:ln><a:effectLst/></c:spPr><c:marker><c:symbol val="none"/></c:marker>',
    'std': '<c:spPr><a:ln w="25400"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:prstDash val="sysDash"/></a:ln><a:effectLst/></c:spPr><c:marker><c:symbol val="none"/></c:marker>',
    'inf': '<c:spPr><a:ln w="3175"><a:solidFill><a:srgbClr val="F79646"><a:lumMod val="75000"/></a:srgbClr></a:solidFill></a:ln><a:effectLst/></c:spPr><c:marker><c:symbol val="circle"/><c:size val="3"/><c:spPr><a:solidFill><a:srgbClr val="FF6699"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:marker>',
    'eff': '<c:spPr><a:ln w="3175"><a:solidFill><a:srgbClr val="1F497D"><a:lumMod val="75000"/></a:srgbClr></a:solidFill></a:ln><a:effectLst/></c:spPr><c:marker><c:symbol val="circle"/><c:size val="3"/><c:spPr><a:solidFill><a:srgbClr val="1F497D"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:srgbClr></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:marker>',
    'avg': '<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="F79646"/></a:solidFill></a:ln><a:effectLst/></c:spPr><c:marker><c:symbol val="none"/></c:marker>',
}


def _ser(i, tx, cat, val, sty):
    return (f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/><c:tx><c:strRef><c:f>{tx}</c:f></c:strRef></c:tx>{STY[sty]}'
            f'<c:cat><c:strRef><c:f>{cat}</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>{val}</c:f></c:numRef></c:val><c:smooth val="0"/></c:ser>')


def line5(lines, rain, cat, ymax, rmax=600):
    """여러 해 일별: 주축 꺾은선 + 보조축(역축) 강우량 꺾은선"""
    T = _rd('chart2.xml')
    head = T[:T.find('<c:lineChart>')]
    catax = re.search(r'<c:catAx>.*?</c:catAx>', T, re.S).group(0)
    vals = re.findall(r'<c:valAx>.*?</c:valAx>', T, re.S)
    cat2 = re.findall(r'<c:catAx>.*?</c:catAx>', T, re.S)[1]
    tail = T[T.find('<c:legend>'):]
    s = '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>'
    s += ''.join(_ser(i, tx, cat, v, st) for i, (tx, v, st) in enumerate(lines))
    s += '<c:marker val="1"/><c:axId val="157189632"/><c:axId val="157450240"/></c:lineChart>'
    n = len(lines)
    s += ('<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>'
          f'<c:ser><c:idx val="{n}"/><c:order val="{n}"/><c:tx><c:strRef><c:f>{rain[0]}</c:f></c:strRef></c:tx>'
          '<c:spPr><a:ln w="12700" cap="flat"><a:solidFill><a:srgbClr val="5B9BD5"/></a:solidFill><a:round/></a:ln><a:effectLst/></c:spPr>'
          '<c:marker><c:symbol val="none"/></c:marker>'
          f'<c:cat><c:strRef><c:f>{cat}</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>{rain[1]}</c:f></c:numRef></c:val><c:smooth val="0"/></c:ser>'
          '<c:marker val="1"/><c:axId val="157453696"/><c:axId val="157452160"/></c:lineChart>')
    catax = catax.replace('<c:tickMarkSkip val="300"/>', '<c:tickLblSkip val="1"/><c:tickMarkSkip val="365"/>')
    catax = catax.replace('<c:bodyPr rot="180000" vert="horz" anchor="b" anchorCtr="1"/>', '<c:bodyPr rot="0" vert="horz"/>')
    major = _major(ymax)
    v1 = vals[0].replace('<c:min val="0"/>', f'<c:max val="{ymax}"/><c:min val="0"/>')
    v1 = v1.replace('<c:crossBetween val="between"/>', f'<c:crossBetween val="between"/><c:majorUnit val="{major}"/>')
    v1 = v1.replace('<c:numFmt formatCode="General" sourceLinked="1"/>', '<c:numFmt formatCode="#,##0" sourceLinked="0"/>')
    v2 = vals[1].replace('<c:orientation val="minMax"/><c:max val="50"/>', f'<c:orientation val="maxMin"/><c:max val="{rmax}"/>')
    v2 = v2.replace('<c:crossBetween val="between"/>', '<c:crossBetween val="between"/><c:majorUnit val="100"/>')
    return head + s + catax + v1 + v2 + cat2 + '</c:plotArea>' + tail


def bar(series, cat, ymax, ytitle='유량(㎥/일)'):
    F = '<a:latin typeface="+mn-ea"/><a:ea typeface="+mn-ea"/>'
    def txpr(sz, b=0):
        return f'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="{sz}" b="{b}">{F}</a:defRPr></a:pPr><a:endParaRPr lang="ko-KR"/></a:p></c:txPr>'
    sers = ''.join(
        f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/><c:tx><c:strRef><c:f>{tx}</c:f></c:strRef></c:tx>'
        f'<c:spPr><a:solidFill><a:srgbClr val="{col}"/></a:solidFill><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr>'
        f'<c:invertIfNegative val="0"/><c:cat><c:strRef><c:f>{cat}</c:f></c:strRef></c:cat>'
        f'<c:val><c:numRef><c:f>{val}</c:f></c:numRef></c:val></c:ser>' for i, (tx, val, col) in enumerate(series))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<c:date1904 val="0"/><c:lang val="ko-KR"/><c:roundedCorners val="0"/>'
            '<c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>'
            '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' + sers +
            '<c:gapWidth val="80"/><c:overlap val="0"/><c:axId val="501"/><c:axId val="502"/></c:barChart>'
            '<c:catAx><c:axId val="501"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>'
            '<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
            '<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="808080"/></a:solidFill></a:ln></c:spPr>' + txpr(1000) +
            '<c:crossAx val="502"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>'
            f'<c:valAx><c:axId val="502"/><c:scaling><c:orientation val="minMax"/><c:max val="{ymax}"/><c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>'
            '<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>'
            f'<c:title><c:tx><c:rich><a:bodyPr rot="-5400000" vert="horz"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000" b="1">{F}</a:defRPr></a:pPr><a:r><a:rPr lang="ko-KR" sz="1000" b="1">{F}</a:rPr><a:t>{ytitle}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
            '<c:numFmt formatCode="#,##0" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
            '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>' + txpr(900) +
            f'<c:crossAx val="501"/><c:crosses val="autoZero"/><c:crossBetween val="between"/><c:majorUnit val="{_major(ymax)}"/></c:valAx>'
            '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>'
            '<c:legend><c:legendPos val="t"/><c:overlay val="0"/>' + txpr(1000) + '</c:legend>'
            '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>'
            '<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr>'
            '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang="ko-KR"/></a:p></c:txPr></c:chartSpace>')


DAILY_OLD = {2: ('W', 'F', 'AC', 'L'), 3: ('X', 'G', 'AD', 'M'), 4: ('Y', 'H', 'AE', 'N')}


def daily(c):
    """최근연도 일별 유입·방류수질 — 샘플 차트 2/3/4 그대로 사용, 참조만 교체"""
    tpl = c['tpl']
    x = _rd(f'chart{tpl}.xml')
    o = DAILY_OLD[tpl]
    m = {'풍산!$H$171': c['names'][0], '풍산!$H$172': c['names'][1], '풍산!$H$173': c['names'][2], '풍산!$H$174': c['names'][3],
         '풍산!$U$1814:$U$2178': c['cat'],
         f'풍산!${o[0]}$1814:${o[0]}$2178': c['plan'], f'풍산!${o[1]}$1814:${o[1]}$2178': c['inf'],
         f'풍산!${o[2]}$1814:${o[2]}$2178': c['std'], f'풍산!${o[3]}$1814:${o[3]}$2178': c['eff']}
    x = re.sub(r'<c:f>(.*?)</c:f>', lambda mm: f'<c:f>{html.escape(m[html.unescape(mm.group(1))], quote=False)}</c:f>', x)
    if c.get('axis2'):
        axes = list(re.finditer(r'<c:valAx>.*?</c:valAx>', x, re.S))
        a = axes[1]; s = a.group(0)
        s = re.sub(r'<c:max val="[^"]*"/>', f'<c:max val="{c["axis2"]}"/>', s) if '<c:max ' in s else \
            s.replace('<c:orientation val="minMax"/>', f'<c:orientation val="minMax"/><c:max val="{c["axis2"]}"/>', 1)
        if '<c:majorUnit' not in s:
            s = s.replace('<c:crossBetween val="between"/>', f'<c:crossBetween val="between"/><c:majorUnit val="{_major(c["axis2"])}"/>')
        x = x[:a.start()] + s + x[a.end():]
    return x


def _major(v):
    """눈금 간격: 축 최대값을 4~10칸으로 나누는 1·2·2.5·5 계열 값"""
    import math
    e = 10 ** math.floor(math.log10(v / 10)) if v > 0 else 1
    for m in (1, 2, 5, 10, 20, 50, 100):
        u = m * e
        if v / u <= 10:
            return round(u, 10)
    return v / 5


def _fill_caches(x, resolve):
    def rep(mm):
        kind, f = mm.group(1), html.unescape(mm.group(2))
        vals = resolve(f)
        pts = []
        for i, v in enumerate(vals):
            if kind == 'numRef':
                if isinstance(v, (int, float)) and not isinstance(v, bool) and v == v:
                    pts.append(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>')
            elif v not in (None, ''):
                pts.append(f'<c:pt idx="{i}"><c:v>{html.escape(str(v))}</c:v></c:pt>')
        cache = (f'<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="{len(vals)}"/>' if kind == 'numRef'
                 else f'<c:strCache><c:ptCount val="{len(vals)}"/>') + ''.join(pts) + ('</c:numCache>' if kind == 'numRef' else '</c:strCache>')
        return f'<c:{kind}><c:f>{html.escape(f, quote=False)}</c:f>{cache}</c:{kind}>'
    return re.sub(r'<c:(numRef|strRef)><c:f>(.*?)</c:f>.*?</c:\1>', rep, x, flags=re.S)


def inject(xlsx, charts, resolve, P):
    zin = zipfile.ZipFile(io.BytesIO(xlsx))
    files = {n: zin.read(n) for n in zin.namelist()}
    wbx = files['xl/workbook.xml'].decode()
    rels = files['xl/_rels/workbook.xml.rels'].decode()
    rid = {}
    for m in re.finditer(r'<Relationship [^>]*>', rels):
        t = m.group(0)
        i = re.search(r'Id="([^"]+)"', t).group(1); g = re.search(r'Target="([^"]+)"', t).group(1)
        rid[i] = g
    sheet_file = {}
    for m in re.finditer(r'<sheet [^>]*>', wbx):
        t = m.group(0)
        nm = html.unescape(re.search(r'name="([^"]+)"', t).group(1)); i = re.search(r'r:id="([^"]+)"', t).group(1)
        tg = rid[i].lstrip('/'); sheet_file[nm] = tg if tg.startswith('xl/') else 'xl/' + tg
    ct = files['[Content_Types].xml'].decode()
    add_ct = []
    anchor_tpl = re.search(r'<xdr:twoCellAnchor>.*?</xdr:twoCellAnchor>', _rd('anchor_drawing.xml'), re.S).group(0)
    anchor_tpl = re.sub(r'<a:extLst>.*?</a:extLst>', '', anchor_tpl, flags=re.S)
    dhead = _rd('anchor_drawing.xml'); dhead = dhead[:dhead.find('<xdr:twoCellAnchor')]
    by = {}
    for c in charts: by.setdefault(c['sheet'], []).append(c)
    cn = sn = dn = tn = 0
    for sheet, lst in by.items():
        dn += 1
        anchors, drels = [], []
        for k, c in enumerate(lst, 1):
            cn += 1
            shape_src = None
            if c['kind'] == 'line5':
                x = line5(c['lines'], c['rain'], c['cat'], c['ymax'])
                shape_src, to_src = 'drawing3.xml', 'themeOverride2.xml'
                reps = [('<a:t>(BOD)</a:t>', f"<a:t>{c['shape'][0]}</a:t>"), ('<a:t>방류수질</a:t>', '<a:t>@@R@@</a:t>'),
                        ('<a:t>유입수질</a:t>', f"<a:t>{c['shape'][1]}</a:t>"), ('<a:t>(mg/L)</a:t>', '<a:t>@@L@@</a:t>'),
                        ('<a:t>(mg/L)</a:t>', f"<a:t>{c['shape'][4]}</a:t>"), ('@@R@@', c['shape'][3]), ('@@L@@', c['shape'][2])]
            elif c['kind'] == 'bar':
                x = bar(c['series'], c['cat'], c['ymax'])
            else:
                x = daily(c)
                shape_src = {2: 'drawing3.xml', 3: 'drawing4.xml', 4: 'drawing5.xml'}[c['tpl']]
                to_src = f"themeOverride{c['tpl']}.xml"
                item = c['item']
                reps = [('<a:t>(COD)</a:t>', '<a:t>(TOC)</a:t>')]
                if c['tpl'] == 2 and item != 'BOD':
                    reps.append(('<a:t>(BOD)</a:t>', f'<a:t>({item})</a:t>'))
            x = _fill_caches(x, resolve)
            files[f'xl/charts/chart{cn}.xml'] = x.encode('utf-8')
            add_ct.append(f'<Override PartName="/xl/charts/chart{cn}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>')
            if shape_src:
                sn += 1; tn += 1
                sx = _rd(shape_src).replace('<a:t>풍산 공공하수처리시설 </a:t>', f"<a:t>{html.escape(_short(P['name']))} </a:t>")
                for a_, b_ in reps:
                    sx = sx.replace(a_, b_, 1)
                files[f'xl/drawings/cshape{sn}.xml'] = sx.encode('utf-8')
                files[f'xl/theme/themeOverride{tn}.xml'] = _rd(to_src).encode('utf-8')
                add_ct.append(f'<Override PartName="/xl/drawings/cshape{sn}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"/>')
                add_ct.append(f'<Override PartName="/xl/theme/themeOverride{tn}.xml" ContentType="application/vnd.openxmlformats-officedocument.themeOverride+xml"/>')
                files[f'xl/charts/_rels/chart{cn}.xml.rels'] = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes" Target="../drawings/cshape{sn}.xml"/>'
                    f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride" Target="../theme/themeOverride{tn}.xml"/>'
                    '</Relationships>').encode()
            (fc, fr), (tc, tr) = c['frm'], c['to']
            a = re.sub(r'<xdr:from>.*?</xdr:from>', f'<xdr:from><xdr:col>{fc}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{fr}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>', anchor_tpl, flags=re.S)
            a = re.sub(r'<xdr:to>.*?</xdr:to>', f'<xdr:to><xdr:col>{tc}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{tr}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>', a, flags=re.S)
            a = re.sub(r'<xdr:cNvPr id="\d+" name="[^"]*">', f'<xdr:cNvPr id="{k+1}" name="차트 {k}">', a)
            a = a.replace('r:id="rId1"', f'r:id="rId{k}"')
            anchors.append(a)
            drels.append(f'<Relationship Id="rId{k}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{cn}.xml"/>')
        files[f'xl/drawings/drawing{dn}.xml'] = (dhead + ''.join(anchors) + '</xdr:wsDr>').encode('utf-8')
        files[f'xl/drawings/_rels/drawing{dn}.xml.rels'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(drels) + '</Relationships>').encode()
        add_ct.append(f'<Override PartName="/xl/drawings/drawing{dn}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>')
        sf = sheet_file[sheet]
        rp = sf.replace('worksheets/', 'worksheets/_rels/') + '.rels'
        sr = files.get(rp, b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>').decode()
        files[rp] = sr.replace('</Relationships>', f'<Relationship Id="rIdDr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing{dn}.xml"/></Relationships>').encode()
        sx = files[sf].decode()
        if 'xmlns:r=' not in sx[:800]:
            sx = sx.replace('<worksheet ', '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ', 1)
        pos = len(sx) - len('</worksheet>')
        for tag in ['<legacyDrawing', '<legacyDrawingHF', '<picture', '<oleObjects', '<controls', '<webPublishItems', '<tableParts', '<extLst']:
            i = sx.find(tag)
            if i != -1: pos = min(pos, i)
        files[sf] = (sx[:pos] + '<drawing r:id="rIdDr1"/>' + sx[pos:]).encode()
    files['[Content_Types].xml'] = ct.replace('</Types>', ''.join(add_ct) + '</Types>').encode()
    out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, b in files.items():
            z.writestr(n, b)
    return out.getvalue()


def _short(name):
    """차트 제목용 짧은 이름: '충청북도 단양군 단양 공공하수처리시설' → '단양 공공하수처리시설'"""
    m = re.search(r'(\S+\s*공공하수처리시설)\s*$', name.strip())
    return m.group(1) if m else name
