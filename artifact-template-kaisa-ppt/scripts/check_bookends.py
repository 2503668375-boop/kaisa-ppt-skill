"""核对公司模板的画布、封面和封底，以及原题名框内指定的文字。"""
import argparse
import hashlib
import posixpath
import re
import unicodedata
from xml.etree import ElementTree as ET
from zipfile import ZipFile

P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'


def links(book, part):
    folder, name = posixpath.split(part)
    rel = posixpath.join(folder, '_rels', name + '.rels')
    if rel not in book.namelist():
        return {}
    return {e.get('Id'): (e.get('Type').split('/')[-1],
            posixpath.normpath(posixpath.join(folder, e.get('Target'))).lstrip('/'))
            for e in ET.fromstring(book.read(rel)) if e.get('TargetMode') != 'External'}


def title_shapes(root):
    """The three company covers use a title placeholder or a shape named 标题 2."""
    for shape in root.iter(P + 'sp'):
        props = shape.find(P + 'nvSpPr')
        placeholder = props.find(P + 'nvPr/' + P + 'ph')
        name = props.find(P + 'cNvPr').get('name', '')
        if ((placeholder is not None and placeholder.get('type') in ('title', 'ctrTitle'))
                or re.fullmatch(r'(?:标题|Title)\s*\d*', name, re.IGNORECASE)):
            if shape.find(P + 'txBody') is not None:
                yield shape


def title_bodies(root):
    return (shape.find(P + 'txBody') for shape in title_shapes(root))


def cover_heading_style(root):
    """Read the visible heading, leaving subtitle and presenter layout independent."""
    body = next(title_bodies(root), None)
    paragraph = body.find(A + 'p') if body is not None else None
    if paragraph is None:
        return None, []
    paragraph_props = paragraph.find(A + 'pPr')
    alignment = paragraph_props.get('algn') if paragraph_props is not None else None
    runs = []
    for run in paragraph.findall(A + 'r'):
        if not (run.findtext(A + 't') or '').strip():
            continue
        props = run.find(A + 'rPr')
        if props is None:
            runs.append(None)
            continue
        fill = next((n for n in props if n.tag in (A + 'solidFill', A + 'noFill',
                     A + 'gradFill', A + 'pattFill')), None)
        font = props.find(A + 'ea')
        color = [(n.tag, sorted(n.attrib.items())) for n in fill.iter()] if fill is not None else None
        runs.append((props.get('sz'), props.get('b') in ('1', 'true'),
                     font.get('typeface') if font is not None else None, color))
    return alignment, runs


def same_heading_style(original, revised):
    alignment, allowed = original
    actual_alignment, used = revised
    return bool(allowed and used and actual_alignment == alignment and used[0] == allowed[0]
                and all(style in allowed for style in used))


def title_frame(root):
    shapes = list(title_shapes(root))
    tree = root.find(P + 'cSld/' + P + 'spTree')
    if len(shapes) == 1 and shapes[0] in list(tree):
        return shapes[0].find(P + 'spPr/' + A + 'xfrm')


def allow_downward_growth(original, revised, canvas_height):
    # Compare everything as before, except a permitted extension of the lower edge.
    old, new = title_frame(original), title_frame(revised)
    if old is None or new is None or old.get('rot', '0') != '0':
        return
    old_ext, new_ext = old.find(A + 'ext'), new.find(A + 'ext')
    offset = old.find(A + 'off')
    if old_ext is None or new_ext is None or offset is None:
        return
    height = int(old_ext.get('cy'))
    bottom_limit = canvas_height - int(offset.get('y'))
    if 0 < height <= int(new_ext.get('cy')) <= bottom_limit:
        new_ext.set('cy', old_ext.get('cy'))


def page_art(book, part, cover_text=None, root=None):
    if root is None:
        root = ET.fromstring(book.read(part))
    rels = links(book, part)
    if cover_text is not None:
        for body in title_bodies(root):
            for paragraph in body.findall(A + 'p'):
                # Runs and line breaks may change inside the fixed title box.
                cover_text.append(''.join(t.text or '' for t in paragraph.iter(A + 't')))
                body.remove(paragraph)

    def visible(e):
        attrs = dict(e.attrib)
        if e.tag == P + 'cNvPr':
            attrs.pop('title', None)
            attrs.pop('descr', None)
        for key, value in list(attrs.items()):
            if key.startswith(R) and value in rels:
                kind, dest = rels[value]
                attrs[key] = hashlib.sha256(book.read(dest)).hexdigest() if kind == 'image' else kind
        return (e.tag, sorted(attrs.items()), (e.text or '').strip(), [visible(c) for c in e
                if c.tag not in (P + 'extLst', A + 'extLst', P + 'custDataLst')])

    if root.tag == A + 'theme':
        return visible(root.find(A + 'themeElements'))
    drawing = [visible(c) for c in root.find(P + 'cSld') if c.tag in (P + 'bg', P + 'spTree')]
    styles = [visible(c) for c in root if c.tag in (P + 'clrMap', P + 'clrMapOvr', P + 'txStyles')]
    return root.get('showMasterSp', '1'), drawing, styles


def signature(book, part, cover_text=None, root=None):
    layers = [page_art(book, part, cover_text, root)]
    for kind in ('slideLayout', 'slideMaster', 'theme'):
        part = next(dst for relation, dst in links(book, part).values() if relation == kind)
        layers.append(page_art(book, part))
    return layers


def presentation(book):
    part = 'ppt/presentation.xml'
    root = ET.fromstring(book.read(part))
    rels = links(book, part)
    pages = [rels[e.get(R + 'id')][1] for e in root.find(P + 'sldIdLst')]
    if len(pages) < 2:
        raise ValueError('缺少封面或封底')
    return pages, root.find(P + 'sldSz')


def inspect(filename, growth_template=None, cover_details=None):
    with ZipFile(filename) as book:
        pages, size = presentation(book)
        cover = ET.fromstring(book.read(pages[0]))
        if growth_template is not None:
            with ZipFile(growth_template) as template:
                template_pages, template_size = presentation(template)
                reference = ET.fromstring(template.read(template_pages[0]))
                allow_downward_growth(reference, cover, int(template_size.get('cy')))
        texts = []
        closing = ET.fromstring(book.read(pages[-1]))
        if cover_details is not None:
            cover_details['heading'] = cover_heading_style(cover)
            cover_details['hidden'] = [label for label, slide in [('封面', cover), ('封底', closing)]
                                       if slide.get('show', '1') in ('0', 'false')]
        closing_runs = [t for body in title_bodies(closing) for t in body.iter(A + 't')]
        closing_text = ''.join(t.text or '' for t in closing_runs)
        # Keep text styles and the text box in the fixed-asset comparison.
        # Check the closing phrase separately so the old orange master can be localized.
        for run in closing_runs:
            run.text = ''
        assets = ((size.get('cx'), size.get('cy')), signature(book, pages[0], texts, cover),
                  signature(book, pages[-1], root=closing))
        return assets, texts, closing_text


def compact(text):
    return ''.join(unicodedata.normalize('NFKC', text).split())


def check_literal_footers(filename, shape_name, skip_slides=None):
    """Check a known manual page-number shape against the presentation's page order."""
    passed = True
    skip_set = set(skip_slides or ())
    checked = 0
    with ZipFile(filename) as book:
        pages, _ = presentation(book)
        first = int(ET.fromstring(book.read('ppt/presentation.xml')).get('firstSlideNum', '1'))
        if len(pages) <= 2:
            print('没有内页可核对手填页码。')
            return False
        for position, part in enumerate(pages[1:-1], start=2):
            if position in skip_set:
                continue
            checked += 1
            root = ET.fromstring(book.read(part))
            shapes = []
            for shape in root.iter(P + 'sp'):
                prop = shape.find(P + 'nvSpPr/' + P + 'cNvPr')
                if prop is not None and prop.get('name') == shape_name:
                    shapes.append(shape)
            expected = first + position - 1
            if len(shapes) != 1:
                issue = f'找到 {len(shapes)} 个同名页码框，请核对该页'
            elif any(f.get('type') == 'slidenum' for f in shapes[0].iter(A + 'fld')):
                issue = '该页使用自动页码，请在导出页面上核对'
            else:
                actual = ''.join(t.text or '' for t in shapes[0].iter(A + 't')).strip()
                if actual.isascii() and actual.isdigit() and int(actual) == expected:
                    continue
                issue = f'页码框显示「{actual}」，按本稿页序应为 {expected}'
            print(f'第 {position} 张幻灯片：{issue}')
            passed = False
    if passed:
        skip_note = f'（已跳过第 {sorted(skip_set)} 页）' if skip_set else ''
        print(f'已核对 {checked} 张内页的手填页码{skip_note}。')
    return passed


def matches_cover(actual, title, presenter, date):
    if presenter is None:
        # The standard orange cover has one title paragraph and one date paragraph.
        return [compact(line) for line in actual] == [compact(title), compact(date)]

    heading = re.escape(compact(title))
    name = r'(?:汇报(?:人|单位|部门):?)?' + re.escape(compact(presenter))
    when = r'(?:(?:汇报)?(?:时间|日期):?)?' + re.escape(compact(date))
    sep = r'[|/·,、—–-]*'
    metadata = f'(?:{name}{sep}{when}|{when}{sep}{name})'
    return re.fullmatch(heading + sep + metadata, compact(''.join(actual))) is not None


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('company_template')
    parser.add_argument('report')
    parser.add_argument('--title', help='完整封面题名，含需要保留的版本号')
    parser.add_argument('--presenter', '--reporter', help='明确要求署名时填写已核实的汇报人或单位')
    parser.add_argument('--date', help='已核实的汇报时间，按封面日期格式填写')
    parser.add_argument('--closing', help='核对本次指定的完整封底文案')
    parser.add_argument('--footer-shape', help='正文使用同名手填页码框时，按实际幻灯片顺序核对该形状')
    parser.add_argument('--skip-footer-slides', help='跳过不放页码的章节过渡页或全图内页，逗号分隔页码（如 2,6,11）')
    parser.add_argument('--allow-cover-title-grow', action='store_true',
                        help='允许原封面题名框仅向下扩高至画布内，以整体下移署名和日期')
    args = parser.parse_args()
    fields = (args.title, args.presenter, args.date)
    check_fields = any(value is not None for value in fields)
    if check_fields and not (args.title and compact(args.title) and args.date and compact(args.date)):
        parser.error('核对题名框时请同时提供非空的 --title 和 --date。')
    if args.presenter is not None and not compact(args.presenter):
        parser.error('--presenter 须填写已确认的署名。')
    if args.closing is not None and not compact(args.closing):
        parser.error('--closing 须填写本次指定的非空收尾文案。')
    if check_fields and any(re.fullmatch(r'待定|待补[充]?|待确认|待填写|[Xx×]+|汇报人|姓名|标题|日期',
                                         compact(value)) for value in fields if value is not None):
        parser.error('请按本次任务提供已确认的封面字段，不能使用占位字。')

    reference_details, report_details = {}, {}
    expected, _, template_closing = inspect(args.company_template, cover_details=reference_details)
    actual, cover, closing = inspect(args.report, args.company_template if args.allow_cover_title_grow else None,
                                     cover_details=report_details)
    results = [x == y for x, y in zip(expected, actual)]
    for label, passed in zip(['画布', '固定封面', '固定封底'], results):
        print(label, '一致' if passed else '有差异')
    hidden = report_details['hidden']
    results.append(not hidden)
    print('首尾页放映', '已启用' if not hidden else '已隐藏：' + '、'.join(hidden))
    standard_closing = '汇报完毕　敬请指示'
    is_standard = compact(template_closing) in ('Thankyou', compact(standard_closing))
    if is_standard:
        passed = same_heading_style(reference_details['heading'], report_details['heading'])
        results.append(passed)
        print('封面主题名字体、字号、字色、字重及对齐', '一致' if passed else '有差异')
    if check_fields:
        passed = matches_cover(cover, *fields)
        results.append(passed)
        label = '封面题名、汇报时间' if args.presenter is None else '封面题名、汇报人、汇报时间'
        print(label, '与指定值一致' if passed else '缺失、有多余文字或与指定值不符')
    else:
        print('本次核对固定资产。文字核对请提供 --title 和 --date，需要署名时加 --presenter。')
    expected_closing = args.closing
    if expected_closing is None and template_closing:
        expected_closing = standard_closing if is_standard else template_closing
    if expected_closing is not None:
        passed = compact(closing) == compact(expected_closing)
        results.append(passed)
        if not closing and not template_closing:
            print('封底题名框没有可读文字。请在导出页面上核对图片内收尾文案。')
        else:
            print('封底文案', '与指定值一致' if passed else '缺失或与指定值不符')
    elif not template_closing:
        print('模板封底没有可读题名。已比对固定资产，图片内文案需核对实际页面。')
    if args.footer_shape:
        skip_slides = []
        if args.skip_footer_slides:
            for item in args.skip_footer_slides.split(','):
                item = item.strip()
                if item.isdigit():
                    skip_slides.append(int(item))
                elif item:
                    parser.error(f'--skip-footer-slides 包含无效页码：{item}')
        results.append(check_literal_footers(args.report, args.footer_shape, skip_slides=skip_slides))
    print('正文内容及版面请对照实际导出页面检查。')
    raise SystemExit(0 if all(results) else 1)
