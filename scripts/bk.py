"""BK-format: local Word formatter and verifier. Python 3.9+, python-docx 1.2."""
import argparse
import datetime
import hashlib
import io
import json
import re
import sys
from pathlib import Path
from zipfile import ZipFile, BadZipFile
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table
from lxml import etree as ET

ROOT = Path(__file__).resolve().parents[1]
TPL = ROOT / "assets" / "BK.dotx"
CODES = 'SAL PD FIN HR AD WH DES QC LOG PUR DA'.split()
KEYS = '一级流程 二级流程 文件编号 版本 生效日期 流程Owner 制订 审查 会签 核准'.split()
STYLES = ['Normal', 'Heading 1', 'Heading 2', 'Heading 3']
ROLE = ['p','h1','h2','h3']
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

def require(test, message):
    if not test:
        raise ValueError(message)

def digest(f):
    return hashlib.sha256(f.read_bytes()).hexdigest()

def tidy(s):
    return re.sub(r'\s+', '', s)

def matrix(t):
    return [[c.text for c in r.cells] for r in t.rows]

def template():
    stream = io.BytesIO()
    with ZipFile(TPL) as z, ZipFile(stream, 'w', 8) as out:
        for n in z.namelist():
            b = z.read(n)
            if n == '[Content_Types].xml':
                b = b.replace(b'wordprocessingml.template.main', b'wordprocessingml.document.main')
            out.writestr(n,b)
    stream.seek(0)
    return Document(stream)

def blocks(d):
    return [x for x in d.iter_inner_content() if isinstance(x,Table) or x.text.strip()
            or x._element.xpath('.//w:drawing|.//w:pict')]

CN = r'[零〇一二三四五六七八九十百千万两0-9]+'
PREFIX = re.compile(r'^\s*(?:第'+CN+r'(?P<kind>[章节条])(?=[\s、:：.]|$)|[（(]'+CN+r'[）)])\s*[、:：.]?\s*')
JOINED = re.compile(r'^\s*第'+CN+r'(?P<kind>[章节条])(?!第|所称|规定|所列|所述|所指|的|中|有关)')
REFERENCE = re.compile(r'第'+CN+r'[章节条](?:第[（(]'+CN+r'[）)]项)?')
FORMATS = ['%1.', '%1.%2', '%1.%2.%3']

def guess(x):
    if isinstance(x, Table):
        return 'table'
    marker=PREFIX.match(x.text)
    if marker:
        return {'章':'h1','条':'h2','节':'group',None:'h3'}[marker['kind']]
    name = x.style.name
    if name in STYLES and len(x.text.strip()) <= 26:
        return ROLE[STYLES.index(name)]
    return 'p'

def scan(src):
    d = Document(src)
    print('SHA256',digest(src))
    for i,x in enumerate(blocks(d)):
        if isinstance(x,Table):
            print(i,'table',len(x.rows),len(x.columns),str(matrix(x))[:350])
        else:
            print(i,guess(x),x.style.name,x.text.strip()[:65])

def metadata(m):
    c = m['cover']
    require(set(c)<=set(KEYS),'未知首页字段 '+str(set(c)-set(KEYS)))
    title = m['title'].strip()
    code, version, date = (c.get(k,'').strip() for k in KEYS[2:5])
    require(title and not re.search(r'[<>:"/\\|?*\x00-\x1f]',title),'标题为空或含非法文件名字符')
    require(re.fullmatch(r'V\d+\.\d+',version) or not version,'版本应为 V主.次')
    if code:
        require(re.fullmatch(r'[A-Za-z0-9_-]+',code),'编号含特殊字符')
        if not m.get('legacy_reason'):
            require(re.fullmatch(r'('+'|'.join(CODES)+r')-(?!00)\d{2}-(?!00)\d{2}',code),'请使用部门代码-事项号-文件序号')
    if date:
        require(datetime.date.fromisoformat(date).isoformat()==date,'日期应为 YYYY-MM-DD')
    stage=m.get('stage','评审稿')
    require(stage in ('起草稿','评审稿','定稿'),'阶段仅支持起草稿、评审稿、定稿')
    if stage=='定稿':
        require(code and version and date,'定稿缺编号、版本或生效日期')
    filename=' '.join([code or '待编号',title,version or '版本待确认',date if stage=='定稿' else stage])+'.docx'
    return filename, title, code, version

def source_parts(src,m):
    require(digest(src)==m['sha256'],'源文件与清点时不一致，请重新核对')
    d=Document(src)
    b=blocks(d)
    require(not d._element.xpath('.//w:body/w:customXml|.//w:body/w:smartTag|.//w:body/w:altChunk'),'存在不支持的正文容器')
    for p in d.paragraphs:
        if not p.text.strip() and not p._element.xpath('.//w:drawing|.//w:pict'):
            require(not p._element.xpath('.//w:object|.//w:hyperlink|.//w:fldChar|.//w:sym|.//w:footnoteReference|.//w:endnoteReference') and 'oMath' not in p._element.xml,'存在纯对象段落，需要保真迁移')
    start=m['start']
    require(isinstance(start,int) and 0<=start<len(b),'正文起点无效')
    if start:
        require(m.get('cover_review'),'请核对首页信息、审批、签章和历史记录后写入 cover_review')
    require(not d._element.xpath('.//w:ins|.//w:del|.//w:moveFrom|.//w:moveTo|.//w:commentRangeStart|.//w:commentReference|.//w:sdt|.//w:altChunk'),'含修订、批注或内容控件，需要保真处理，不能直接扁平化')
    with ZipFile(src) as z:
        require(not any('comments' in n.lower() for n in z.namelist()),'检测到批注，需保留批注关系')
    cfg=m.get('blocks',{})
    require(set(cfg)<=set(map(str,range(start,len(b)))),'配置含无效块号')
    seq=[]
    for i,x in enumerate(b[start:],start):
        opt=cfg.get(str(i),{})
        tag=opt.get('role',guess(x))
        require(tag in ROLE+['table','caption','note','group','appendix'],'未知块类型 '+tag)
        require((tag=='table')==isinstance(x,Table),'表格和段落类型不符 '+str(i))
        xml=x._element
        for n in ('drawing','object','pict','hyperlink','footnoteReference','endnoteReference','fldSimple','fldChar','sym','numPr'):
            require(not xml.xpath('.//w:'+n),f'块 {i} 存在 {n}，需保真迁移')
        require('oMath' not in xml.xml and not xml.xpath('.//w:tbl'),f'块 {i} 有公式或嵌套表格')
        if tag=='table':
            require(opt.get('caption') or opt.get('caption_reason'), f'表格 {i} 需表名或说明已存在表名、签收表等情况')
            require(not xml.xpath('.//w:gridSpan|.//w:vMerge|.//w:hMerge|.//w:gridBefore|.//w:gridAfter'),f'块 {i} 需保留合并关系')
        elif tag=='p' and x.style.element.xpath('.//w:numPr') and not opt.get('review_numbering'):
            raise ValueError(f'块 {i} 含样式编号，先核对是否影响引用')
        seq.append((i,x,tag,opt))
    normalize(seq)
    return seq

def normalize(seq):
    # Only the in-memory copy is changed. Resolve references after the full outline is known.
    counts=[0,0,0]
    numbers={}
    for i,x,tag,opt in seq:
        if tag=='table':continue
        match=PREFIX.match(x.text)
        if not match and tag in ('h1','h2','h3','group'):
            match=JOINED.match(x.text)
        if match and not opt.get('literal'):
            require(tag in ('h1','h2','h3','group'),f'块 {i} 需按章、条、分项分级，节用 group')
            require(x.text[match.end():].strip(),f'块 {i} 缺标题，需核对下一段')
            x.text=x.text[match.end():]
        if tag not in ROLE[1:]:continue
        level=ROLE.index(tag)
        require(level==1 or counts[level-2],f'块 {i} 缺少上一级标题')
        require(not re.match(r'^\s*\d+(?:\.\d+){0,2}[.、．]?\s+',x.text) or opt.get('literal'),
                f'块 {i} 需先核对并去掉手写数字编号')
        counts[level-1]+=1
        counts[level:]=[0]*(3-level)
        numbers[i]='.'.join(map(str,counts[:level]))
    for i,x,tag,opt in seq:
        refs=opt.get('refs',{})
        seen=set()
        def replace(m):
            old=m[0]
            require(old in refs,f'块 {i} 请核对引用 {old}，refs 填目标块号或 external')
            seen.add(old)
            target=refs[old]
            if target=='external':return old
            require(target in numbers,f'块 {i} 引用 {old} 的目标没有条款编号')
            unit=' 章' if old.endswith('章') else ' 条'
            return '第 '+numbers[target]+unit
        paras=([p for row in x.rows for c in row.cells for p in c.paragraphs]
               if tag=='table' else [x])
        for p in paras:
            s=REFERENCE.sub(replace,p.text)
            if s!=p.text:p.text=s
        require(seen==set(refs),f'块 {i} 引用与原稿不一致')

def text(p,s,size=10.5,bold=False,face='黑体'):
    p.clear()
    r=p.add_run(s)
    r.font.name=face
    r._r.rPr.rFonts.set(qn('w:eastAsia'),face)
    r.font.size=Pt(size)
    r.bold=bold
    r.font.color.rgb=RGBColor.from_string('000000')

def spacing(p,gap=0):
    f=p.paragraph_format
    f.line_spacing=1.0
    f.space_before=f.space_after=Pt(gap)

def label(d,s,below=False):
    p=d.add_paragraph()
    p.alignment=1
    spacing(p,3)
    p.paragraph_format.keep_with_next=not below
    text(p,s,10.5,True)
    return p

def element(name,**attrs):
    x=OxmlElement('w:'+name)
    for k,v in attrs.items():
        x.set(qn('w:'+k),str(v))
    return x

def grid(d,x,o):
    nr,nc=len(x.rows),len(x.columns)
    w=o.get('widths',[18/nc]*nc)
    require(len(w)==nc and min(w)>0 and sum(w)<=18.001,'列宽数量或总宽错误')
    t=d.add_table(rows=0,cols=nc)
    t.autofit=False
    t.alignment=1
    for col,v in zip(t.columns,w):
        col.width=Cm(v)
    pr=t._tbl.tblPr
    edges=element('tblBorders')
    pr.append(edges)
    for k in ['top','bottom','left','right','insideH','insideV']:
        edges.append(element(k,val='single',sz=5,color='778893'))
    margins=element('tblCellMar')
    pr.append(margins)
    for k,v in [('top',28),('bottom',28),('left',85),('right',85)]:
        margins.append(element(k,type='dxa',w=v))
    for j,values in enumerate(matrix(x)):
        row=t.add_row()
        head=j==0 and o.get('header',True)
        rp=row._tr.get_or_add_trPr()
        if head:
            rp.append(element('tblHeader'))
        if max(map(len,values))<300:
            rp.append(element('cantSplit'))
        row.height=Cm(o.get('min_height',.68))
        for k,(c,v) in enumerate(zip(row.cells,values)):
            c.width=Cm(w[k])
            c.vertical_alignment=1
            if head:
                c._tc.get_or_add_tcPr().append(element('shd',fill='DCE6EB'))
            p=c.paragraphs[0]
            spacing(p)
            p.alignment=1 if head or k in o.get('center',[]) else 2 if k in o.get('money',[]) else 0
            text(p,v,9 if o.get('compact') else 10.5,head)
            if (head and nr>1) or (o.get('keep') and j<nr-1):
                p.paragraph_format.keep_with_next=True

def build(src,m,dest,pages):
    name,title,code,version=metadata(m)
    seq=source_parts(src,m)
    d=template()
    body=d._element.body
    sep=next(x for x in body if x.tag==W+'p' and x.xpath('./w:pPr/w:sectPr'))
    for x in list(body):
        if x is sep: break
        if x.tag==W+'p' and '【' in ''.join(x.itertext()):body.remove(x)
    for x in list(body)[list(body).index(sep)+1:-1]:body.remove(x)
    cover,hist=d.tables
    text(cover.cell(0,0).paragraphs[0],title,18,True,'微软雅黑')
    for j,key in enumerate(KEYS):
        text(cover.cell(j,2).paragraphs[0],m['cover'].get(key,''),10.5,False,'微软雅黑')
    for j,row in enumerate(m.get('history',[]),2):
        require(len(row)==5 and j<len(hist.rows),'修订记录超出模板容量或不是五项，请另附续表')
        for k,s in enumerate(row,1):text(hist.cell(j,k).paragraphs[0],s,9)
    p=d.sections[-1].header.paragraphs[0]
    for r in p.runs:
        if '〔制度名称〕' in r.text:
            r.text=r.text.split('〔')[0]+'　'.join(filter(None,[title,code,version]))
    if pages is not None:
        require(pages>0,'总页数须为正数')
        d.sections[-1].footer._element.xpath('.//w:t')[-2].text=str(pages)
    for i,x,tag,opt in seq:
        if tag=='table':
            if opt.get('caption'):label(d,opt['caption'])
            grid(d,x,opt)
            continue
        if tag in ('group','appendix'):
            p=d.add_paragraph(x.text,STYLES[2 if tag=='group' else 1])
            p._p.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val=0
        elif tag=='caption':
            p=label(d,x.text,opt.get('below',False))
        else:
            p=d.add_paragraph(x.text,STYLES[ROLE.index(tag)] if tag in ROLE else 'Normal')
            if tag=='h3' and not opt.get('keep',len(x.text)<=26):
                p.paragraph_format.keep_with_next=False
            if tag=='note':
                spacing(p,3)
                text(p,x.text,9)
        if opt.get('new_page'):p.paragraph_format.page_break_before=True
        if opt.get('keep'):p.paragraph_format.keep_with_next=True
        if m.get('compact_spacing') and tag in ROLE+['group','appendix']:
            pr=p._p.get_or_add_pPr()
            for prop in ['autoSpaceDE','autoSpaceDN']:
                pr.insert_element_before(element(prop,val=0),'w:spacing','w:ind','w:jc','w:outlineLvl')
            for r in p.runs:
                r._r.get_or_add_rPr().append(element('spacing',val=-4))
    if seq[-1][2]=='table':
        p=d.add_paragraph()
        spacing(p)
        p.paragraph_format.line_spacing=Pt(1)
        pr=p._p.get_or_add_pPr()
        rp=element('rPr')
        rp.append(element('sz',val=2))
        pr.append(rp)
    stream=io.BytesIO()
    d.save(stream)
    dest.mkdir(exist_ok=True,parents=True)
    path=dest/name
    with path.open('xb') as f:f.write(stream.getvalue())
    return path

def check(src,m,f):
    name,title,code,version=metadata(m)
    seq=source_parts(src,m)
    issues=[]
    def test(ok,why):
        if not ok:issues.append(why)
    test(f.name==name,'文件名应为 '+name)
    with ZipFile(f) as z:
        require(z.testzip() is None,'Word 压缩包损坏')
        for n in z.namelist():
            if n.endswith(('.xml','.rels')): ET.fromstring(z.read(n))
    d=Document(f)
    ref=template()
    numbering=d.part.numbering_part.element
    test(numbering.xpath('./w:num[@w:numId="1"]/w:abstractNumId/@w:val')==['0']
         and not numbering.xpath('./w:num[@w:numId="1"]/w:lvlOverride'),'主编号被重设')
    for idx,fmt in enumerate(FORMATS):
        path=f'./w:abstractNum[@w:abstractNumId="0"]/w:lvl[@w:ilvl="{idx}"]/'
        for key,val in [('numFmt','decimal'),('lvlText',fmt),('start','1'),('pStyle',d.styles[STYLES[idx+1]].style_id)]:
            test(numbering.xpath(path+'w:'+key+'/@w:val')==[val],f'第 {idx+1} 级编号 {key} 异常')
    require(len(d.sections)==2,'应为封面、正文两节')
    for i,s in enumerate(d.sections):
        test(all(a and abs(a.cm-b)<.015 for a,b in zip([s.page_width,s.page_height,s.top_margin,s.bottom_margin,s.left_margin,s.right_margin,s.header_distance,s.footer_distance],[21,29.7,1.5,1.5,1.5,1.5,1,1])),f'第 {i+1} 节纸张或边距')
        test(s.header.paragraphs[0].text.strip().startswith('制度文件'),f'第 {i+1} 节页眉标识缺失')
    s=d.sections[-1]
    hdr=''.join(p.text for p in s.header.paragraphs)
    test(all(x in hdr for x in ['制度文件',title,code,version]) and '〔' not in hdr,'页眉与首页不一致')
    test(not d.sections[0]._sectPr.xpath('./w:footerReference'),'封面页脚应留空')
    test(s._sectPr.xpath('./w:pgNumType/@w:start')==['1'],'正文未从1开始')
    fields=[i.strip() for i in s.footer._element.xpath('.//w:instrText/text()')]
    test(fields==['PAGE','SECTIONPAGES'] and s.footer.paragraphs[0].alignment==1,'页脚应居中且用 PAGE 和 SECTIONPAGES')
    require(len(d.tables)>=2,'缺少首页表')
    first=d.tables[0]
    test(first.cell(0,0).text==title,'封面标题')
    t=first.cell(0,0).paragraphs[0]
    test(t.alignment==1 and t.runs and t.runs[0].font.size==Pt(18) and t.runs[0].bold and t.runs[0].font.name=='微软雅黑','封面标题格式')
    test(t.paragraph_format.line_spacing==Pt(24) and t.paragraph_format.line_spacing_rule==3,'封面行距')
    test(first._tbl.xpath('./w:tblGrid/w:gridCol/@w:w')==ref.tables[0]._tbl.xpath('./w:tblGrid/w:gridCol/@w:w') and len(first.rows)==10,'封面原表结构变化')
    for j,key in enumerate(KEYS):
        test(tidy(first.cell(j,1).text)==key and first.cell(j,2).text==m['cover'].get(key,''),'封面 '+key)
    history=matrix(d.tables[1])
    test(history[:2]==matrix(ref.tables[1])[:2] and [r[1:] for r in history[2:] if any(r[1:])]==m.get('history',[]),'修订记录')
    for k in STYLES:
        st=d.styles[k]
        orig=ref.styles[k]
        for path in ['w:rPr/w:rFonts/@w:eastAsia','w:rPr/w:sz/@w:val','w:pPr/w:spacing/@w:line','w:pPr/w:spacing/@w:lineRule','w:pPr/w:spacing/@w:before','w:pPr/w:spacing/@w:after','w:pPr/w:numPr/w:ilvl/@w:val','w:pPr/w:numPr/w:numId/@w:val']:
            test(st.element.xpath(path)==orig.element.xpath(path),k+' '+path)
        test(st.font.bold==orig.font.bold,k+' 加粗')
    test(not d._element.xpath('.//w:rStyle[contains(@w:val,"编写提示")]') and '灰色提示' not in d._element.xml,'模板灰字未清理')
    body=blocks(d)[2:]
    expected=[]
    for i,x,role,opt in seq:
        if role=='table' and opt.get('caption'):expected.append((i,opt['caption'],'caption',{}))
        expected.append((i,x,role,opt))
    require(len(body)==len(expected),f'正文块数量 {len(body)}，应有 {len(expected)}')
    for y,(i,x,role,opt) in zip(body,expected):
        msg=f'原稿块 {i} '
        if role=='table':
            if not isinstance(y,Table):
                issues.append(msg+'缺表格')
                continue
            test(matrix(x)==matrix(y),msg+'表内数据或顺序变化')
            test(sum(c.width.cm for c in y.columns)<=18.03,msg+'表格过宽')
            for side,value in [('left','85'),('right','85'),('top','28'),('bottom','28')]:
                test(y._tbl.xpath('./w:tblPr/w:tblCellMar/w:'+side+'/@w:w')==[value],msg+'单元格边距')
            if opt.get('header',True):
                test(y.rows[0]._tr.xpath('.//w:tblHeader'),msg+'缺跨页表头')
            for j,r in enumerate(y.rows):
                for c in r.cells:
                    for p in c.paragraphs:
                        test(p.paragraph_format.line_spacing==1.0 and p.paragraph_format.space_after==Pt(0) and p.paragraph_format.space_before==Pt(0),msg+'表格行距')
                        test(all(u.font.name=='黑体' and u.font.size in (Pt(9),Pt(10.5)) for u in p.runs if u.text),msg+'表格字体')
                        if not j and opt.get('header',True):test(p.alignment==1 and all(u.bold for u in p.runs if u.text),msg+'表头格式')
        else:
            require(not isinstance(y,Table),msg+'段落变成表格')
            test(y.text==(x if isinstance(x,str) else x.text),msg+'文字、数值或顺序变化')
            if role in ROLE:
                idx=ROLE.index(role)
                if idx:test(not y._p.xpath('./w:pPr/w:numPr'),msg+'标题自动编号被覆盖')
                test(y.style.name==STYLES[idx],msg+'段落样式')
                test(not y._p.xpath('./w:pPr/w:spacing|.//w:rPr/w:sz|.//w:rPr/w:rFonts'),msg+'存在额外行距或字体覆盖，请核实')
            if role in ('group','appendix'):
                test(y.style.name==STYLES[2 if role=='group' else 1] and y._p.xpath('./w:pPr/w:numPr/w:numId/@w:val')==['0'],msg+'分组或附件占用条款编号')
            if role=='caption':
                test(y.paragraph_format.line_spacing==1.0 and y.paragraph_format.space_before==Pt(3) and y.paragraph_format.space_after==Pt(3),msg+'图表题段距')
                test(y.alignment==1 and all(r.bold and r.font.size==Pt(10.5) for r in y.runs),msg+'图表题格式')
    require(not issues,'检查失败：'+'；'.join(dict.fromkeys(issues))[:1500])
    print('结构检查通过，已对照正文及表格。原稿首页映射、历史编号与台账仍需人工核对。')
    print('未填字段：', '、'.join(k for k in KEYS if not m['cover'].get(k)) or '无')

def rendered(path):
    import pdfplumber
    with pdfplumber.open(path) as pdf:
        n=len(pdf.pages)-1
        require(n>0,'没有正文')
        print(f'预览物理页 {n+1}，无空白页时重建参数 --pages {n}')
        require(all(any(c['text'].strip() for c in p.chars) for p in pdf.pages),
                '有页面无可提取文字，请用 preview.py 的 --pdf 输出逐页图片，人工核对空白页及页码')
        for i,p in enumerate(pdf.pages[1:],1):
            require(any(50<c['top']<p.height-48 and tidy(c['text']).strip('\u200b\ufeff') for c in p.chars) or any(img['top']>55 for img in p.images),f'正文第 {i} 页疑似空白，先修复分页再更新页数')
        for i,p in enumerate(pdf.pages):
            text=tidy(p.extract_text() or '')
            foot=tidy(''.join(c['text'] for c in p.chars if c['top']>p.height-49))
            if not i:
                require('文件修订记录' in text and not re.search('第[0-9]+页',foot),'封面或修订表分页异常')
            else:
                require(f'第{i}页共{n}页' in foot,f'正文第 {i} 页页码异常：{foot[:65]}')
                chars=[c for c in p.chars if 50<c['top']<p.height-48 and c['text'].strip()]

                require(not any(c['x0']<0 or c['x1']>p.width+1 for c in chars),f'第 {i} 页文字越界')
            require(not re.search(r'错误[!！]|Error!|未定义书签|Reference source not found',text),f'物理页 {i+1} 存在异常域')
        print(f'分页检查通过：封面 1 页，正文及附件 {n} 页。还需逐页查看视觉排版。')
        return n

def main():
    a=argparse.ArgumentParser()
    sp=a.add_subparsers(dest='command',required=True)
    for cmd in ['scan','build','check','pages']:
        sub=sp.add_parser(cmd)
        sub.add_argument('source',type=Path)
        if cmd in ('build','check'):
            sub.add_argument('config',type=Path)
            sub.add_argument('target',type=Path)
        if cmd=='build':sub.add_argument('--pages',type=int)
        if cmd=='check':sub.add_argument('--preview',type=Path)
    args=a.parse_args()
    if args.command=='scan':return scan(args.source)
    if args.command=='pages':
        rendered(args.source)
        return
    m=json.loads(args.config.read_text(encoding='utf-8-sig'))
    if args.command=='build':
        f=build(args.source,m,args.target,args.pages)
        print('候选文件',f)
    else:f=args.target
    check(args.source,m,f)
    if getattr(args,'preview',None):
        n=rendered(args.preview)
        cache=Document(f).sections[-1].footer._element.xpath('.//w:t/text()')[-2]
        require(str(n)==cache,'总页数缓存未同步，请在新目录用 --pages '+str(n)+' 重建')
    else:print('尚未核验实际分页，不得视为最终通过。')

if __name__=='__main__':
    try:main()
    except (ValueError,KeyError,IndexError,TypeError,AttributeError,BadZipFile,OSError,ImportError) as e:
        sys.exit('BK-format 未通过：'+str(e))
