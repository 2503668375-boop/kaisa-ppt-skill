"""佳兆业汇报 PPTX 全稿自动体检脚本：检查占位字、字段冒号漏填、AI 黑话/售楼书串台词、旧模板残留、违禁小字、隐藏页、备注、碎单位框、超重图片与字体字号。"""
from __future__ import annotations

import argparse
import posixpath
import re
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'

PLACEHOLDER_PATTERNS = [
    ('占位词', re.compile(r'待定|待补充|待确认|待填写|待完善|Lorem\s+ipsum|\bTBD\b|\bTODO\b', re.IGNORECASE)),
    ('连续占位符号', re.compile(r'(?<![A-Za-z])(?:XX+|××+)(?![A-Za-z])')),
]

INTERNAL_LEAK_PATTERNS = [
    ('内部工具/抓取痕迹', re.compile(r'从金山导出|金山文档导出|工作底稿|核验过程|ChatGPT|Claude|Antigravity', re.IGNORECASE)),
    ('页底来源/核验备注', re.compile(r'(?:数据|资料)?来源[:：]|注[:：].*(?:核验|口径说明|内部参考)')),
]

AI_STYLE_PATTERNS = [
    (
        'AI 咨询黑话/空泛套词',
        re.compile(
            r'赋能|抓手|闭环|势能|心智|底层逻辑|组合拳|颗粒度|同频共振|相互咬合|交叉收敛|全维度|多措并举|降维打击|量价齐升|价值释放'
        ),
    ),
    (
        'AI 元话语/机械翻转句式',
        re.compile(
            r'本文将|本页主要|本页旨在|综上所述|值得注意的是|由此可见|下面从.{1,6}维度|不是[^，。；\n]{1,18}而是'
        ),
    ),
]

BROCHURE_HYPE_PATTERN = re.compile(
    r'私邸|顶奢|臻稀|绝版|传世大宅|奢阔|当红不让|引爆全城|一席争藏|塔尖人群|尊崇备至|沉浸式'
)
QUOTED_TITLE_PATTERN = re.compile(r'《[^》]{1,40}》')

METRIC_EMPTY_COLON_PATTERN = re.compile(
    r'^[^\n。；！？]{1,24}(?:均价|单价|总价|价格|流速|去化率?|备案率?|货值|面积|套数|折扣|周期|预算|金额|占比)[:：]\s*$'
)
NEXT_KEY_COLON_PATTERN = re.compile(r'^[^：:\n]{2,20}[:：]')
BARE_UNIT_PATTERN = re.compile(r'^(?:万套|万/㎡|万元/㎡|元/㎡|亿元|万元|套|组|个月|%)$')
EMOJI_PATTERN = re.compile(r'[\U0001F300-\U0001FAFF\u2600-\u27BF]')

AI_NOTE_PATTERN = re.compile(r'AI\s*生成', re.IGNORECASE)


def links(book: ZipFile, part: str) -> dict[str, tuple[str, str]]:
    folder, name = posixpath.split(part)
    rel = posixpath.join(folder, '_rels', name + '.rels')
    if rel not in book.namelist():
        return {}
    return {
        e.get('Id'): (
            e.get('Type', '').split('/')[-1],
            posixpath.normpath(posixpath.join(folder, e.get('Target', ''))).lstrip('/'),
        )
        for e in ET.fromstring(book.read(rel))
        if e.get('TargetMode') != 'External'
    }


def extract_slide_text(root: ET.Element) -> str:
    lines = []
    for p in root.iter(A + 'p'):
        txt = ''.join(t.text or '' for t in p.iter(A + 't')).strip()
        if txt:
            lines.append(txt)
    return '\n'.join(lines)


def find_empty_metric_fields(root: ET.Element) -> list[str]:
    """Detect lines like '2026年12月均价：' where the value after the colon was left blank."""
    hits: list[str] = []
    containers = list(root.findall('.//' + P + 'sp')) + list(root.findall('.//' + A + 'tc'))
    for node in containers:
        paras = [
            ''.join(t.text or '' for t in p.iter(A + 't')).strip()
            for p in node.findall('.//' + A + 'p')
        ]
        paras = [line for line in paras if line]
        for idx, line in enumerate(paras):
            if METRIC_EMPTY_COLON_PATTERN.match(line):
                is_last = idx == len(paras) - 1
                next_is_key = (not is_last) and bool(NEXT_KEY_COLON_PATTERN.match(paras[idx + 1]))
                if is_last or next_is_key:
                    hits.append(line)
    return sorted(set(hits))


def find_detached_unit_boxes(root: ET.Element) -> list[str]:
    """Detect tiny standalone unit textboxes (e.g. '万套', '万/㎡') stacked over numbers."""
    units: list[str] = []
    for sp in root.findall('.//' + P + 'sp'):
        txt = ''.join(t.text or '' for t in sp.iter(A + 't')).strip()
        if txt and BARE_UNIT_PATTERN.match(txt):
            units.append(txt)
    return units


def extract_template_cover_terms(template_path: Path) -> list[str]:
    """Extract non-trivial title lines from a template's first slide to catch stale cover text."""
    terms: list[str] = []
    with ZipFile(template_path, 'r') as book:
        pres = ET.fromstring(book.read('ppt/presentation.xml'))
        pres_rels = links(book, 'ppt/presentation.xml')
        sld_ids = pres.find(P + 'sldIdLst')
        if sld_ids is None or len(sld_ids) == 0:
            return terms
        first_part = pres_rels[sld_ids[0].get(R + 'id')][1]
        root = ET.fromstring(book.read(first_part))
        for line in extract_slide_text(root).splitlines():
            clean = re.sub(r'\[V[\d.]+\]', '', line).strip()
            if len(clean) >= 4 and not re.fullmatch(r'[\d.\-/年月日\s]+', clean):
                terms.append(clean)
    return terms


def inspect_deck(
    pptx_path: Path,
    min_font_pt: float = 8.5,
    extra_old_terms: list[str] | None = None,
    allow_sources: bool = False,
    skip_style_check: bool = False,
) -> tuple[list[str], list[str], dict]:
    errors: list[str] = []
    warnings: list[str] = []
    ea_fonts: Counter[str] = Counter()

    size_mb = pptx_path.stat().st_size / 1024 / 1024
    if size_mb > 25.0:
        warnings.append(
            f'文件体积偏大（{size_mb:.2f} MB > 25 MB），建议入稿前将高清大图缩放至长边 1920–2400px 并适度压缩，或用 scripts/init_deck.py 清理旧模板孤立媒体。'
        )

    extra_pattern = None
    if extra_old_terms:
        escaped = [re.escape(t) for t in extra_old_terms if t.strip()]
        if escaped:
            extra_pattern = re.compile('|'.join(escaped))

    with ZipFile(pptx_path, 'r') as book:
        pres = ET.fromstring(book.read('ppt/presentation.xml'))
        pres_rels = links(book, 'ppt/presentation.xml')
        sld_ids = pres.find(P + 'sldIdLst')
        pages = [pres_rels[e.get(R + 'id')][1] for e in sld_ids] if sld_ids is not None else []
        media_files = [n for n in book.namelist() if n.startswith('ppt/media/')]

        # Heavy single-media check (> 3.5 MB uncompressed)
        heavy_media = []
        for m in media_files:
            m_mb = book.getinfo(m).file_size / 1024 / 1024
            if m_mb > 3.5:
                heavy_media.append((m_mb, posixpath.basename(m)))
        if heavy_media:
            heavy_media.sort(reverse=True)
            top_desc = '、'.join(f'{name}({mb:.1f}MB)' for mb, name in heavy_media[:3])
            warnings.append(
                f'包内存在 {len(heavy_media)} 个超 3.5MB 的未压缩媒体（{top_desc}），易导致飞书/微信/OA 传输卡顿。'
            )

        body_slide_count = 0
        visual_slide_count = 0
        prev_text_only_slide: int | None = None

        for idx, part in enumerate(pages, start=1):
            root = ET.fromstring(book.read(part))
            slide_rels = links(book, part)
            is_bookend = idx in (1, len(pages))

            # Count visual evidence objects on this slide (images, tables, charts)
            has_table = root.find('.//' + A + 'tbl') is not None
            has_chart = any('chart' in kind.lower() for kind, _ in slide_rels.values())
            has_image = (root.find('.//' + P + 'pic') is not None) or any(
                kind == 'image' for kind, _ in slide_rels.values()
            )
            has_visual = has_table or has_chart or has_image

            # 1. Hidden slide check
            if root.get('show', '1') in ('0', 'false'):
                errors.append(f'第 {idx} 页为隐藏幻灯片（show="0"），正式交付前请删除或取消隐藏。')

            # 2. Notes slide check
            for kind, dest in slide_rels.values():
                if kind == 'notesSlide' and dest in book.namelist():
                    nroot = ET.fromstring(book.read(dest))
                    note_texts = []
                    for sp in nroot.iter(P + 'sp'):
                        ph = sp.find(P + 'nvSpPr/' + P + 'nvPr/' + P + 'ph')
                        if ph is not None and ph.get('type') == 'sldNum':
                            continue
                        txt = ''.join(t.text or '' for t in sp.iter(A + 't')).strip()
                        if txt:
                            note_texts.append(txt)
                    if note_texts:
                        snippet = ' / '.join(note_texts)[:60]
                        warnings.append(f'第 {idx} 页存在讲者备注残留：「{snippet}」')

            # 3. Text pattern & empty-metric-field checks
            full_text = extract_slide_text(root)
            for label, pat in PLACEHOLDER_PATTERNS:
                matches = sorted(set(pat.findall(full_text)))
                if matches:
                    errors.append(f'第 {idx} 页发现{label}：{", ".join(matches)}')

            empty_fields = find_empty_metric_fields(root)
            if empty_fields:
                errors.append(
                    f'第 {idx} 页发现指标冒号后疑似漏填数值：{", ".join(f"「{x}」" for x in empty_fields)}（无成交请写明“无成交”及参考均价）'
                )

            if extra_pattern:
                matches = sorted(set(extra_pattern.findall(full_text)))
                if matches:
                    errors.append(f'第 {idx} 页发现指定旧词残留：{", ".join(matches)}')

            for label, pat in INTERNAL_LEAK_PATTERNS:
                if allow_sources and label == '页底来源/核验备注':
                    continue
                matches = sorted(set(pat.findall(full_text)))
                if matches:
                    errors.append(f'第 {idx} 页发现{label}：{", ".join(matches)}')

            if AI_NOTE_PATTERN.search(full_text):
                warnings.append(f'第 {idx} 页包含「AI生成」字样，请确认仅为合规的方案示意图标注，而非工具痕迹。')

            # 3b. Emoji zero-tolerance check in formal reports
            emoji_hits = sorted(set(EMOJI_PATTERN.findall(full_text)))
            if emoji_hits:
                errors.append(
                    f'第 {idx} 页发现 Emoji 图标（{"".join(emoji_hits)}），正式地产/集团汇报严禁使用 Emoji 装饰。'
                )

            # 3c. Visual richness & anti-AI card-wall layout check on body slides
            compact_len = len(re.sub(r'\s+', '', full_text))
            is_section_divider = (not is_bookend) and compact_len <= 35
            if not is_bookend and not is_section_divider:
                body_slide_count += 1
                if has_visual:
                    visual_slide_count += 1
                    prev_text_only_slide = None
                else:
                    if compact_len >= 90:
                        warnings.append(
                            f'第 {idx} 页为纯文字排版（约 {compact_len} 字，无图片/图纸/表格/原生图表），建议补充真实图纸、实拍或数据图表做到图文并茂。'
                        )
                    if prev_text_only_slide is not None:
                        warnings.append(
                            f'第 {prev_text_only_slide}、{idx} 页连续两页无图无表无图表，存在“纯文字砌墙”AI 排版风险。'
                        )
                    prev_text_only_slide = idx

                # Detect heavy rounded-rectangle card-wall when there is no map/image/chart/table
                if not has_visual:
                    filled_round_rects = 0
                    for sp in root.findall('.//' + P + 'sp'):
                        prst = sp.find(P + 'spPr/' + A + 'prstGeom')
                        has_fill = sp.find(P + 'spPr/' + A + 'solidFill') is not None
                        has_txt = bool(''.join(t.text or '' for t in sp.iter(A + 't')).strip())
                        if prst is not None and prst.get('prst') == 'roundRect' and has_fill and has_txt:
                            filled_round_rects += 1
                    if filled_round_rects >= 6:
                        warnings.append(
                            f'第 {idx} 页无图表/图片却堆砌了 {filled_round_rects} 个带底色圆角卡片，请核查是否排成了“网页风 AI 圆角卡片墙”。'
                        )

            # 4. AI jargon & brochure hype check
            if not skip_style_check:
                for label, pat in AI_STYLE_PATTERNS:
                    matches = sorted(set(pat.findall(full_text)))
                    if matches:
                        warnings.append(
                            f'第 {idx} 页检出{label}（{", ".join(matches)}），建议改为具体量化指标、差额或落地动作。'
                        )
                unquoted_text = QUOTED_TITLE_PATTERN.sub('', full_text)
                brochure_hits = sorted(set(BROCHURE_HYPE_PATTERN.findall(unquoted_text)))
                if brochure_hits:
                    warnings.append(
                        f'第 {idx} 页疑似混入售楼书浮夸词（{", ".join(brochure_hits)}），内部经营/定价页建议还原为客观物理与交易指标。'
                    )

            # 5. Detached bare-unit textboxes check
            detached_units = find_detached_unit_boxes(root)
            if len(detached_units) >= 2:
                sample_u = '、'.join(detached_units[:4])
                warnings.append(
                    f'第 {idx} 页检测到 {len(detached_units)} 个独立纯单位小文本框（{sample_u}），建议将 KPI 数字与单位合并至同一文本框混排字号，防止异机/WPS 错位。'
                )

            # 6. Font family & tiny font size checks
            small_runs = []
            for run in root.iter(A + 'r'):
                txt = (run.findtext(A + 't') or '').strip()
                if not txt:
                    continue
                rpr = run.find(A + 'rPr')
                if rpr is None:
                    continue
                sz = rpr.get('sz')
                if sz and sz.isdigit():
                    pt = int(sz) / 100.0
                    if pt < min_font_pt:
                        small_runs.append(f'{pt:g}pt「{txt[:12]}」')
                ea = rpr.find(A + 'ea')
                if ea is not None and ea.get('typeface') and not ea.get('typeface', '').startswith('+'):
                    ea_fonts[ea.get('typeface')] += 1

            if small_runs:
                sample = '、'.join(small_runs[:4])
                more = f' 等 {len(small_runs)} 处' if len(small_runs) > 4 else ''
                warnings.append(f'第 {idx} 页存在小于 {min_font_pt:g}pt 的小字：{sample}{more}')

        # 7. Visual richness ratio across whole deck
        if body_slide_count >= 4:
            visual_ratio = visual_slide_count / body_slide_count
            if visual_ratio < 0.80:
                warnings.append(
                    f'全稿正文图文/图表承载率偏低（{visual_slide_count}/{body_slide_count} 页 = {visual_ratio:.0%} < 80%），正式地产汇报须图文并茂，请补充真实图纸、实拍或数据图表。'
                )

        # 8. Font consistency & serif-in-PPT check
        if len(ea_fonts) > 2:
            top_fonts = ', '.join(f'{k}({v})' for k, v in ea_fonts.most_common(5))
            warnings.append(f'全稿显式指定的中文字体超过 2 种，可能存在字体混用：{top_fonts}')
        serif_hits = [f'{k}({v})' for k, v in ea_fonts.items() if any(s in k for s in ('宋体', 'SimSun', 'NSimSun'))]
        if serif_hits:
            warnings.append(f'PPT 正文检测到衬线宋体字体（应统一为微软雅黑/苹方等无衬线字体）：{", ".join(serif_hits)}')

    stats = {
        'slides': len(pages),
        'size_mb': size_mb,
        'media_count': len(media_files),
        'ea_fonts': dict(ea_fonts.most_common()),
    }
    return errors, warnings, stats


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('report', help='待体检的 PPTX 文件路径')
    parser.add_argument('--min-font-pt', type=float, default=8.5, help='最小字号告警阈值（默认 8.5 pt）')
    parser.add_argument('--template', help='可选：传入原模板路径（如 assets/reference.pptx），自动排查原封面旧题名残留')
    parser.add_argument('--old-terms', help='额外排查的旧项目名或旧日期，逗号分隔（如 "旧项目A,2025.08"）')
    parser.add_argument('--allow-sources', action='store_true', help='本次任务明确要求署引来源时，放行“来源：”字段')
    parser.add_argument('--skip-style-check', action='store_true', help='对外广告创意提案稿需要保留宣传修辞时，跳过内部汇报黑话/售楼书词告警')
    parser.add_argument('--strict', action='store_true', help='将告警也视为失败（退出码非 0）')
    args = parser.parse_args()

    extra_terms = [x.strip() for x in args.old_terms.split(',')] if args.old_terms else []
    if args.template:
        extra_terms.extend(extract_template_cover_terms(Path(args.template)))
    errors, warnings, stats = inspect_deck(
        Path(args.report),
        min_font_pt=args.min_font_pt,
        extra_old_terms=extra_terms or None,
        allow_sources=args.allow_sources,
        skip_style_check=args.skip_style_check,
    )

    print(f'=== 全稿体检报告：{args.report} ===')
    print(f'总页数：{stats["slides"]} 页 | 体积：{stats["size_mb"]:.2f} MB | 媒体数：{stats["media_count"]}')
    if stats['ea_fonts']:
        font_summary = ', '.join(f'{k}({v})' for k, v in stats['ea_fonts'].items())
        print(f'显式东亚字体分布：{font_summary}')

    if errors:
        print(f'\n[必须处理 - {len(errors)} 项]')
        for item in errors:
            print(f'  ✗ {item}')
    else:
        print('\n[必须处理 - 0 项] 未发现占位字、指标漏填、旧模板残留、隐藏页或违禁内部痕迹。')

    if warnings:
        print(f'\n[建议复核 - {len(warnings)} 项]')
        for item in warnings:
            print(f'  ! {item}')
    else:
        print('[建议复核 - 0 项]')

    failed = bool(errors) or (args.strict and bool(warnings))
    raise SystemExit(1 if failed else 0)


if __name__ == '__main__':
    main()
