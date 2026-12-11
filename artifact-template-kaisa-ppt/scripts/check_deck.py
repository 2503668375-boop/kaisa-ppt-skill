"""佳兆业汇报 PPTX 全稿自动体检脚本：检查占位字、旧模板残留、违禁小字、隐藏页、备注、字体混用与过小字号。"""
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


def inspect_deck(pptx_path: Path, min_font_pt: float = 8.5, extra_old_terms: list[str] | None = None,
                 allow_sources: bool = False) -> tuple[list[str], list[str], dict]:
    errors: list[str] = []
    warnings: list[str] = []
    ea_fonts: Counter[str] = Counter()

    size_mb = pptx_path.stat().st_size / 1024 / 1024
    if size_mb > 15.0:
        warnings.append(f'文件体积较大（{size_mb:.2f} MB），请确认是否残留未压缩图片或旧模板孤立媒体（可用 scripts/init_deck.py 起稿）。')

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

        for idx, part in enumerate(pages, start=1):
            root = ET.fromstring(book.read(part))
            slide_rels = links(book, part)

            # 1. Hidden slide check
            if root.get('show', '1') in ('0', 'false'):
                errors.append(f'第 {idx} 页为隐藏幻灯片（show="0"），正式交付前请删除或取消隐藏。')

            # 2. Notes slide check
            for kind, dest in slide_rels.values():
                if kind == 'notesSlide' and dest in book.namelist():
                    nroot = ET.fromstring(book.read(dest))
                    # Ignore pure slide number placeholder in notes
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

            # 3. Text pattern checks
            full_text = extract_slide_text(root)
            for label, pat in PLACEHOLDER_PATTERNS:
                matches = sorted(set(pat.findall(full_text)))
                if matches:
                    errors.append(f'第 {idx} 页发现{label}：{", ".join(matches)}')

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

            # 4. Font family & tiny font size checks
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

        # 5. Font consistency & serif-in-PPT check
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
        print('\n[必须处理 - 0 项] 未发现占位字、旧模板残留、隐藏页或违禁内部痕迹。')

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
