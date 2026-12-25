"""在项目本地核对首页、PRD、独立测试用例、流程图和埋点方案。只读，不访问网络。"""
from collections import Counter
from functools import lru_cache
from pathlib import Path
import re
from struct import unpack
from urllib.parse import unquote, urlsplit
from zipfile import ZipFile
from lxml import etree, html

ROOT = Path(__file__).resolve().parent.parent
PRD = ROOT / 'chromatic_V1.0_PRD.md'
CASES = ROOT / 'chromatic_V1.0_测试用例.md'
TRACKING = ROOT / 'chromatic_V1.0_埋点方案.md'
FLOW = ROOT / '视频制作任务流程图'
DEMO = ROOT / 'chromatic_V1.0_Demo.html'


@lru_cache(None)
def page(path):
    return html.fromstring(path.read_text(encoding='utf-8'))


def equal(a, b, message):
    if a != b:
        raise ValueError(message)


def verify_cases():
    source = CASES.read_text(encoding='utf-8')
    rows = []
    for line in source.splitlines():
        if line.startswith('| AC'):
            cells = [value.strip() for value in line.strip('|').split('|')]
            if len(cells) != 3 or not all(cells):
                raise ValueError(f'用例行缺少编号、操作或结果：{line[:40]}')
            rows.append([re.sub(r'\[([^\]]+)\]\([^)]+\)', r'\1', value).replace('**', '').replace(chr(96), '') for value in cells])
    ids = [row[0] for row in rows]
    dup = [k for k, n in Counter(ids).items() if n > 1]
    if not ids or dup:
        raise ValueError('用例编号缺失或重复：' + '、'.join(dup))
    for key in ids:
        if key.split('.')[0] not in ids:
            raise ValueError('缺少原用例编号：' + key)
    web = page(CASES.with_suffix('.html'))
    records = web.xpath('//main//tbody/tr')
    equal(ids, [row.get('id') for row in records], '用例编号与网页定位不一致')
    shown = [[cell.text_content().strip() for cell in row.xpath('td')] for row in records]
    equal(rows, shown, '用例正文与网页不同，请运行 python3 工具/导出PRD.py --tests-only')
    return len(ids)


def verify_tracking():
    source = TRACKING.read_text(encoding='utf-8')
    web = page(TRACKING.with_suffix('.html'))
    # 比较逐段文字和单元格，另查正文链接，防止只更新了文字源稿。
    blocks = []
    for line in source.splitlines():
        if not line or line.startswith(('<a id=', '```', '<!--')):
            continue
        if line.startswith('|'):
            if not line.startswith('|---'):
                blocks.extend(cell.strip() for cell in line.strip('|').split('|'))
        else:
            blocks.append(re.sub(r'^(?:#+ |\d+\. |- )', '', line))
    expected = [re.sub(r'\[([^\]]+)\]\([^)]+\)', r'\1', block).replace('**', '').replace('`', '').strip()
                for block in blocks]
    shown = []
    for block in web.xpath('//main/*'):
        if block.tag == 'div':
            shown.extend(cell.text_content() for cell in block.xpath('.//th | .//td'))
        elif block.tag in ('ol', 'ul'):
            shown.extend(item.text_content() for item in block.xpath('li'))
        else:
            shown.extend(line.strip() for line in block.text_content().splitlines())
    message = '埋点方案与网页不同，请运行 python3 工具/导出PRD.py --tracking-only'
    equal(expected, shown, message)
    equal(re.findall(r'\]\(([^)]+)\)', source), web.xpath('//main//a/@href'), message)


def verify():
    case_count = verify_cases()
    verify_tracking()
    source = PRD.read_text(encoding='utf-8')
    web = page(PRD.with_suffix('.html'))
    equal(web.xpath('//main//tr[starts-with(@id, "AC")]'), [], '详细测试步骤应维护在独立测试用例中')
    version = re.search(r'^版本 V.+$', source, re.M).group()
    equal(web.xpath('//main/p[1]')[0].text_content(), version, '网页修订号与正文不一致')
    with ZipFile(PRD.with_suffix('.docx')) as z:
        if z.testzip() is not None:
            raise ValueError('Word 容器损坏')
        w = etree.fromstring(z.read('word/document.xml'))
    ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    word = [''.join(p.xpath('.//w:t/text()', namespaces=ns)) for p in w.xpath('//w:body//w:p', namespaces=ns)]
    read = [n.text_content() for n in web.xpath('//main//*[self::td or self::th or self::h1 or self::h2 or self::h3 or self::p or self::li]')]
    def clean(s):
        return ' '.join(re.sub(r'^- ', '', s).replace(chr(96), '').split())
    equal([clean(s) for s in word if s], [clean(s) for s in read if s], 'Word 与网页正文或表格内容不一致')
    index = ROOT / 'index.html'
    overview = FLOW / '流程图总览.html'
    tracking = TRACKING.with_suffix('.html')
    entries = [DEMO.name, PRD.with_suffix('.html').name, overview.relative_to(ROOT).as_posix(), tracking.name]
    equal(page(index).xpath('//article[@id="v1-0"]//nav/a/@href'), entries, 'V1.0 入口与正式文件不一致')
    refs = 0
    for f in (index, PRD.with_suffix('.html'), CASES.with_suffix('.html'), overview, tracking):
        for link in page(f).xpath('//@href | //@src'):
            u = urlsplit(link)
            if u.scheme or u.netloc:
                continue
            dest = (f.parent / unquote(u.path)).resolve() if u.path else f
            if ROOT not in dest.parents or not dest.is_file():
                raise ValueError(f'{f.name} 缺少本地文件：{link}')
            if u.fragment and dest.suffix == '.html' and dest != DEMO:
                if not page(dest).xpath('//*[@id=$k]', k=unquote(u.fragment)):
                    raise ValueError(f'{f.name} 缺少定位：{link}')
            refs += 1
    check = (FLOW / '首期Demo改动清单.md').read_text()
    rows = [[c.strip() for c in line.strip('|').split('|')] for line in check.splitlines() if re.match(r'^\| \d{2} ', line)]
    equal([[c.text_content() for c in r.xpath('td')] for r in page(overview).xpath('//section[@id="changes"]//tbody/tr')], rows, '流程图网页的清单与文字源不一致')
    figures = [p for p in page(overview).xpath('//img/@src | //a/@href') if p.endswith('.svg')]
    for name in set(figures):
        svg = (FLOW / name).resolve()
        node = etree.parse(str(svg)).getroot()
        with svg.with_suffix('.png').open('rb') as f:
            header = f.read(24)
        equal(header[:8], b'\x89PNG\r\n\x1a\n', f'{svg.name} 的 PNG 文件无效')
        width, height = unpack('>II', header[16:])
        equal(width * int(node.get('height')), height * int(node.get('width')), f'{svg.name} 的 PNG 比例不符')
    print(f'{version}\n埋点方案正文及链接、{case_count} 条独立测试用例与网页一致，{len(read)} 个 Word／网页正文段落或单元格，{refs} 处本地引用，{len(rows)} 项流程清单，{len(set(figures))} 对图件通过。')


if __name__ == '__main__':
    verify()
