"""默认从需求正文导出网页和 Word。测试用例与埋点方案可分别单独导出网页。"""
import argparse
from pathlib import Path
from html import escape
import re
from urllib.parse import quote
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
cli = argparse.ArgumentParser(description=__doc__)
mode = cli.add_mutually_exclusive_group()
mode.add_argument("--tests-only", action="store_true", help="仅更新独立测试用例网页")
mode.add_argument("--tracking-only", action="store_true", help="仅更新埋点方案网页")
args = cli.parse_args()
tests_only = args.tests_only
tracking = args.tracking_only
export_word = not (tests_only or tracking)
name = "PRD"
if tracking:
    name = "埋点方案"
elif tests_only:
    name = "测试用例"
SOURCE = ROOT / f"chromatic_V1.0_{name}.md"
doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.left_margin, sec.right_margin = Cm(2.05), Cm(2.05)
sec.top_margin, sec.bottom_margin = Cm(1.85), Cm(1.75)
sec.footer_distance = Cm(.85)
doc.core_properties.title = SOURCE.read_text().splitlines()[0][2:]
doc.core_properties.subject = "版本范围、页面与业务规则、验收条件及待决事项"
doc.core_properties.author = "CHROMATIC"

def font(style, size, color="25292D", bold=False):
    style.font.name = "Arial"
    style.font.size, style.font.bold = Pt(size), bold
    style.font.color.rgb = RGBColor.from_string(color)
    faces=style._element.get_or_add_rPr().rFonts
    for k in list(faces.attrib):
        if "theme" in k.lower(): del faces.attrib[k]
    faces.set(qn("w:eastAsia"), "PingFang SC")

normal = doc.styles["Normal"]
font(normal, 10.5)
normal.paragraph_format.space_after = Pt(7)
normal.paragraph_format.line_spacing = Pt(16)
for name, size in [("Title",21), ("Heading 1",18), ("Heading 2",13)]:
    style = doc.styles[name]
    font(style, size, "000000", True)
    style.paragraph_format.space_before = Pt({"Title":0, "Heading 1":15, "Heading 2":9}[name])
    style.paragraph_format.space_after = Pt(12 if name == "Title" else 7)
    style.paragraph_format.keep_with_next = True
    style.paragraph_format.line_spacing = Pt(size * 1.45)
    pr = style._element.get_or_add_pPr()
    b = pr.find(qn("w:pBdr"))
    if b is not None: pr.remove(b)
for name, size, col in [("文档元信息",10,"53606B"),("矩阵正文",9.6,"232930"),("页脚信息",8.5,"56616D")]:
    st = doc.styles.add_style(name,WD_STYLE_TYPE.PARAGRAPH)
    st.base_style = normal
    font(st,size,col)
    st.paragraph_format.space_after = Pt(0 if name!="文档元信息" else 15)
    st.paragraph_format.line_spacing = Pt(14 if name == "矩阵正文" else 15)
def element(tag, **attrs):
    e=OxmlElement("w:"+tag)
    for k,v in attrs.items():e.set(qn("w:"+k),str(v))
    return e
def add_link(para, title, dest):
    link=element("hyperlink")
    if dest.startswith("#"):
        link.set(qn("w:anchor"),dest[1:].replace("-","_"))
    else:
        url=quote(dest, safe="/:?#=&%")
        rid=para.part.relate_to(url,RT.HYPERLINK,is_external=True)
        link.set(qn("r:id"),rid)
    r=element("r"); pr=element("rPr")
    pr.append(element("color", val="25577A"));pr.append(element("u", val="single"))
    r.append(pr);tx=element("t");tx.text=title;r.append(tx);link.append(r);para._p.append(link)
def inline_parts(s):
    for part in re.split(r'(\*\*[^*]+\*\*|\[[^\]]+\]\([^)]+\))',s):
        if not part:continue
        m=re.fullmatch(r'\[([^\]]+)\]\(([^)]+)\)',part)
        if m:yield "link",m[1],m[2]
        elif part.startswith("**") and part.endswith("**"):yield "bold",part[2:-2],None
        else:yield "text",part,None
def inline(para, s):
    for kind,value,dest in inline_parts(s):
        if kind=="link":add_link(para,value,dest)
        elif kind=="bold":para.add_run(value).bold=True
        else:para.add_run(value)
def web_inline(s):
    parts=[]
    for kind,value,dest in inline_parts(s):
        value=escape(value)
        if kind=="link":value=f'<a href="{escape(dest,quote=True)}">{value}</a>'
        elif kind=="bold":value=f'<strong>{value}</strong>'
        else:value=re.sub(r'`([^`]+)`',r'<code>\1</code>',value)
        parts.append(value)
    return ''.join(parts)
def web_table(rows):
    header = rows[0]
    is_index = header[0] == "演示入口"
    is_acceptance = tests_only and header == ["编号", "场景与操作", "预期结果"]
    layout = " reading-list" if tracking or len(header) <= 4 else ""
    if tracking and header[:2] == ["编号", "动作"]:
        layout += " events"
    if is_acceptance:
        layout += " cases"
    region = ' id="overview"' if is_index else ""
    label = escape("、".join(header))
    headings = "".join(f'<th scope="col">{web_inline(title)}</th>' for title in header)
    body = []
    for row in rows[1:]:
        anchor = f' id="{escape(row[0])}"' if is_acceptance else ""
        cells = []
        for title, value in zip(header, row):
            content = web_inline(value)
            if is_acceptance and title == "编号":
                content = f'<a href="#{escape(value)}">{content}</a>'
            caption = f' data-label="{escape(title)}"' if layout else ""
            cells.append(f'<td{caption}>{content}</td>')
        body.append(f'<tr{anchor}>{"".join(cells)}</tr>')
    return (f'<div{region} class="table-wrap{layout}" role="region" tabindex="0" aria-label="{label}">'
            f'<table><thead><tr>{headings}</tr></thead><tbody>{"".join(body)}</tbody></table></div>')
def add_table(rows):
    header = rows[0]
    widths={"想核对什么":[.32,.42,.26],"展示层级":[.22,.36,.42],"谁的问题":[.26,.45,.29],"对象":[.20,.32,.48],"操作":[.27,.38,.35],
      "岗位":[.19,.81],"编导操作":[.27,.73],"创建／编辑字段":[.29,.71],"产品资料分组":[.24,.76],"当前状态":[.25,.38,.37],"区块":[.19,.81],
      "时点／操作":[.26,.43,.31],"工作环节":[.20,.80],"进度卡片":[.25,.75],
      "展示位置":[.33,.48,.19],"场景":[.23,.77],"编号":[.10,.36,.54],"议题":[.21,.39,.40]}
    widths.update({"工作单分组":[.24,.76],"演示入口":[.24,.405,.355],"查找或操作":[.17,.40,.43],"编号":[.13,.35,.52]})
    if header == ["展示位置","指标及单位","查看方式"]:widths["展示位置"]=[.19,.45,.36]
    widths.update({"需要解决的问题":[.24,.36,.40],"统计卡":[.18,.45,.37],"规则":[.16,.42,.42],
        "配置":[.20,.25,.55],"表头":[.23,.77],"入口":[.21,.32,.47],"批量字段":[.21,.79],
        "页面":[.24,.76],"记录单位":[.17,.4,.43],"拍摄安排":[.22,.78],"判断顺序":[.35,.42,.23],
        "操作及结果":[.26,.29,.25,.20],"比率":[.26,.38,.36],"数据块":[.25,.48,.27],
        "来源":[.19,.40,.41],"品牌与项目":[.24,.10,.16,.12,.12,.12,.14]})
    if len(header) == 3 and header[0] in ("岗位", "资料"):
        ratios=[.19,.39,.42]
    elif len(header) == 2:
        ratios=[.23,.77]
    else:
        ratios=widths.get(header[0],[1/len(header)]*len(header))
    if len(ratios)!=len(header):ratios=[1/len(header)]*len(header)
    tb=doc.add_table(rows=0,cols=len(header));tb.alignment=WD_TABLE_ALIGNMENT.CENTER;tb.autofit=False
    for col,ratio in zip(tb.columns,ratios): col.width=Cm(16.9*ratio)
    props=tb._tbl.tblPr
    borders=element("tblBorders")
    for edge in ["top","left","bottom","right","insideH","insideV"]:borders.append(element(edge,val="single",sz="4",color="D9D9D9"))
    props.append(borders)
    marg=element("tblCellMar")
    for edge,width in [("top",55),("bottom",55),("left",93),("right",93)]:marg.append(element(edge,w=width,type="dxa"))
    props.append(marg)
    for i,data in enumerate(rows):
        row=tb.add_row();trpr=row._tr.get_or_add_trPr()
        trpr.append(element("cantSplit"))
        if i==0:trpr.append(element("tblHeader",val="true"))
        for j,(c,val) in enumerate(zip(row.cells,data)):
            c.width=Cm(16.9*ratios[j]);c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            c._tc.get_or_add_tcPr().append(element("shd",fill="344654" if not i else "F3F6F8" if i%2==0 else "FFFFFF"))
            para=c.paragraphs[0];para.style="矩阵正文";inline(para,val)
            if j == 0 and header[0] == "编号" and len(val) > 8:
                for run in para.runs:
                    run.font.size = Pt(9)
            if i==0:
                para.paragraph_format.keep_with_next=True
                for run in para.runs:run.bold=True;run.font.color.rgb=RGBColor.from_string("FFFFFF")
    return tb

footer=sec.footer.paragraphs[0];footer.style="页脚信息"
footer.alignment=WD_ALIGN_PARAGRAPH.RIGHT
footer.add_run("CHROMATIC   /   产品需求   ·   V1.0      ")
footer._p.append(element("fldSimple",instr="PAGE"))
lines=SOURCE.read_text().splitlines()
web=[]
chapters=[]
in_list=False
i=0; after_table=False
pending_anchor=None
bookmarks={}
def mark_heading(h):
    global pending_anchor
    if pending_anchor is None:return
    key=pending_anchor.replace("-","_")
    if key in bookmarks:raise ValueError("重复的阅读位置："+key)
    bid=len(bookmarks)+1;bookmarks[key]=bid
    h._p.insert(1,element("bookmarkStart",id=bid,name=key))
    h._p.append(element("bookmarkEnd",id=bid))
    pending_anchor=None
while i<len(lines):
    line=lines[i].strip();i+=1
    if in_list and not line.startswith("- "):
        web.append("</ul>");in_list=False
    if not line or line.startswith("<!--"):continue
    if tracking and line.startswith("```"):
        start = i
        while i < len(lines) and lines[i].strip() != "```":
            i += 1
        if i == len(lines):
            raise ValueError("代码块未闭合")
        block = escape("\n".join(lines[start:i]))
        web.append(f"<pre><code>{block}</code></pre>")
        i += 1
        continue
    if tracking and re.match(r"^\d+\. ", line):
        web.append("<ol>")
        i -= 1
        while i < len(lines) and re.match(r"^\d+\. ", lines[i]):
            web.append(f"<li>{web_inline(lines[i].split('. ', 1)[1])}</li>")
            i += 1
        web.append("</ol>")
        continue
    anchor=re.fullmatch(r'<a id="([\w-]+)"></a>',line)
    if anchor:
        if pending_anchor:raise ValueError("没有标题的阅读位置："+pending_anchor)
        pending_anchor=anchor[1];continue
    if line.startswith("# "):doc.add_paragraph(line[2:], "Title");web.append(f'<h1>{web_inline(line[2:])}</h1>');continue
    if line.startswith("## "):
        h=doc.add_paragraph(line[3:], "Heading 1")
        anchor=f' id="{escape(pending_anchor)}"' if pending_anchor else ''
        if pending_anchor:
            chapters.append(f'<a href="#{escape(pending_anchor)}">{escape(line[3:])}</a>')
        web.append(f'<h2{anchor}>{web_inline(line[3:])}</h2>')
        mark_heading(h)
        after_table=False;continue
    if line.startswith("### "):
        anchor=f' id="{escape(pending_anchor)}"' if pending_anchor else ''
        if tracking and pending_anchor:
            chapters.append(f'<a class="subchapter" href="#{escape(pending_anchor)}">{escape(line[4:])}</a>')
        web.append(f'<h3{anchor}>{web_inline(line[4:])}</h3>')
        h=doc.add_paragraph(line[4:],"Heading 2");mark_heading(h);after_table=False;continue
    if tracking and line.startswith("#### "):
        web.append(f"<h4>{web_inline(line[5:])}</h4>")
        continue
    if line.startswith("|"):
        grid=[line]
        while i<len(lines) and lines[i].strip().startswith("|"):grid.append(lines[i].strip());i+=1
        rows=[[c.strip() for c in x.strip("|").split("|")] for x in grid]
        if len(rows)<2 or not all(re.fullmatch(r':?-+:?',c) for c in rows[1]):raise ValueError("表头缺少分隔行："+line)
        del rows[1]
        if any(len(r)!=len(rows[0]) for r in rows):raise ValueError("表格列数不匹配："+line)
        if export_word:
            add_table(rows)
        web.append(web_table(rows))
        after_table=True
        continue
    if line.startswith("- "):
        if not in_list:web.append("<ul>");in_list=True
        web.append(f'<li>{web_inline(line[2:])}</li>')
    else:web.append(f'<p>{web_inline(line)}</p>')
    para=doc.add_paragraph(style="文档元信息" if line.startswith("版本 V") else "Normal")
    if after_table:para.paragraph_format.space_before=Pt(9);after_table=False
    if re.match(r"(?:\*\*修订记录。\*\* )?\d{4}-\d{2}-\d{2} · \d+\.\d+：",line):
        para.paragraph_format.space_after = Pt(2)
        para.paragraph_format.line_spacing = Pt(14)
    if re.match(r"^\d{4}-\d{2}-\d{2} · \d+\.\d+：",line):
        # Keep the chronological revision list compact so the final entries do not spill onto an almost empty page.
        para.paragraph_format.space_after=Pt(0)
    if line.startswith("**按业务问题查阅**"):
        para.paragraph_format.keep_with_next = True
    inline(para,line)
output=SOURCE.with_suffix(".docx")
missing=set(k.replace("-","_") for k in re.findall(r'\]\(#([\w-]+)\)',"\n".join(lines)))-bookmarks.keys()
if pending_anchor or missing:raise ValueError("缺少目录目标："+str(pending_anchor or missing))
if export_word:
    doc.save(output)
    print(output)
if in_list:web.append("</ul>")
template=Path(__file__).with_name("PRD阅读版模板.html").read_text(encoding="utf-8")
if tracking:
    navigation = ('<a href="index.html#v1-0">版本首页</a><a href="#events">事件字典</a>'
                  '<a href="#entries">入口对照</a><a href="#checks">验收</a>')
    # 埋点方案的正文和列表与宽表、示例代码共用版心，窄屏沿用模板的逐行阅读样式。
    styles = """
    main,.reader nav{max-width:1220px}
    main{padding:clamp(24px,3.4vw,48px)}
    h1{text-wrap:balance}
    main>p,main>ul,main>ol{max-width:none}
    main>ol{padding-left:1.6em}
    li+li{margin-top:.5em}
    code{font: .91em/1.55 ui-monospace,SFMono-Regular,Consolas,monospace;color:#663455}
    pre{background:#f7f5f8;border:1px solid #e5dfe6;border-radius:8px;padding:16px;white-space:pre-wrap}
    .chapters .subchapter{padding-left:24px;font-size:14px}
    main>p:nth-of-type(2) a{display:inline-block}
    @media screen and (min-width:701px){
      .events table{min-width:970px}
      .events.reading-list:not(.cases) td:first-child{min-width:4em}
      .events th:nth-child(2){width:10%}
      .events th:nth-child(3){width:15%}
      .events th:nth-child(4){width:18%}
      .events th:nth-child(5){width:25%}
      .reading-list:not(.events) td:first-child{width:18%}
    }
    @media screen and (max-width:700px){
      main{padding:22px 16px}
      .reading-list td{overflow-wrap:anywhere}
    }
"""
    template = re.sub(r"(?m)^[ \t]*</style>", styles + "  </style>", template, count=1)
elif tests_only:
    navigation = '<a href="chromatic_V1.0_PRD.html#overview">业务索引</a><a href="chromatic_V1.0_Demo.html">演示原型</a><a href="UI风格/界面规则手册.html#ui-acceptance">界面验收</a>'
else:
    navigation = ('<a href="#overview">业务索引</a><a data-cases href="chromatic_V1.0_测试用例.html">测试用例</a>'
                  '<a href="#open">待决事项</a><a class="download" href="chromatic_V1.0_PRD.docx" download>Word 版</a>')
template=template.replace("{{NAVIGATION}}",navigation)
page=template.replace("{{TITLE}}",escape(lines[0][2:])).replace("{{CHAPTERS}}","\n".join(chapters))
page=page.replace("{{CONTENT}}","\n".join(web))
SOURCE.with_suffix(".html").write_text(page,encoding="utf-8")
print(SOURCE.with_suffix(".html"))
