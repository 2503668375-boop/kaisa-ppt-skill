"""从公司原生 PPTX 模板提取干净工作壳（仅保留封面、1页标准内页占位、封底），并清理孤立媒体文件。"""
from __future__ import annotations

import argparse
import posixpath
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'

ET.register_namespace('p', P[1:-1])
ET.register_namespace('a', A[1:-1])
ET.register_namespace('r', R[1:-1])


def rels_path_for(part: str) -> str:
    folder, name = posixpath.split(part)
    return posixpath.join(folder, '_rels', name + '.rels')


def resolve_target(part: str, target: str) -> str:
    folder = posixpath.dirname(part)
    return posixpath.normpath(posixpath.join(folder, target)).lstrip('/')


def build_blank_body_slide(layout_rel_target: str) -> tuple[bytes, bytes]:
    """Create a minimal editable content slide inheriting the template's standard body layout."""
    slide_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        ' xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld><p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
        '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '</p:spTree></p:cSld>'
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
        '</p:sld>'
    ).encode('utf-8')
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{REL_NS}">'
        '<Relationship Id="rId1"'
        ' Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"'
        f' Target="{layout_rel_target}"/>'
        '</Relationships>'
    ).encode('utf-8')
    return slide_xml, rels_xml


def find_body_layout_target(book: ZipFile, slide_parts: list[str]) -> str:
    """Pick the most common body slideLayout target from middle slides."""
    counts: dict[str, int] = {}
    for part in slide_parts[1:-1]:
        rp = rels_path_for(part)
        if rp not in book.namelist():
            continue
        for rel in ET.fromstring(book.read(rp)):
            if rel.get('Type', '').endswith('/slideLayout'):
                tgt = rel.get('Target', '')
                counts[tgt] = counts.get(tgt, 0) + 1
    if counts:
        return max(counts.items(), key=lambda kv: kv[1])[0]
    # Fallback to cover's layout
    rp = rels_path_for(slide_parts[0])
    for rel in ET.fromstring(book.read(rp)):
        if rel.get('Type', '').endswith('/slideLayout'):
            return rel.get('Target', '')
    return '../slideLayouts/slideLayout1.xml'


def collect_reachable_parts(entries: dict[str, bytes]) -> set[str]:
    """Walk relationships from root and presentation.xml to find all live OPC parts."""
    reachable: set[str] = {'[Content_Types].xml', '_rels/.rels'}
    queue: list[str] = []

    def add_rels_of(part: str, rp: str):
        if rp not in entries:
            return
        reachable.add(rp)
        for rel in ET.fromstring(entries[rp]):
            if rel.get('TargetMode') == 'External':
                continue
            target = rel.get('Target', '')
            if not target:
                continue
            resolved = target.lstrip('/') if part == '' else resolve_target(part, target)
            if resolved in entries and resolved not in reachable:
                reachable.add(resolved)
                queue.append(resolved)

    add_rels_of('', '_rels/.rels')
    while queue:
        current = queue.pop()
        add_rels_of(current, rels_path_for(current))
    return reachable


def create_clean_shell(template_path: Path, output_path: Path, include_blank_body: bool = True) -> dict:
    with ZipFile(template_path, 'r') as src:
        entries = {name: src.read(name) for name in src.namelist()}

        pres_xml = ET.fromstring(entries['ppt/presentation.xml'])
        pres_rels_xml = ET.fromstring(entries['ppt/_rels/presentation.xml.rels'])
        rid_to_rel = {el.get('Id'): el for el in pres_rels_xml}

        sld_id_lst = pres_xml.find(P + 'sldIdLst')
        sld_ids = list(sld_id_lst)
        if len(sld_ids) < 2:
            raise ValueError('模板少于 2 页，无法提取封面和封底。')

        slide_parts = [resolve_target('ppt/presentation.xml', rid_to_rel[el.get(R + 'id')].get('Target'))
                       for el in sld_ids]
        body_layout = find_body_layout_target(src, slide_parts)

        cover_el = sld_ids[0]
        closing_el = sld_ids[-1]
        drop_els = sld_ids[1:-1]

        # Remove middle slide refs from sldIdLst and presentation.xml.rels
        drop_rids = set()
        for el in drop_els:
            rid = el.get(R + 'id')
            drop_rids.add(rid)
            sld_id_lst.remove(el)
        for rel in list(pres_rels_xml):
            if rel.get('Id') in drop_rids:
                pres_rels_xml.remove(rel)

        # Optionally insert one clean blank body slide inheriting the standard body layout
        new_slide_part = None
        if include_blank_body:
            existing_nums = [int(p.split('slide')[-1].split('.')[0])
                             for p in slide_parts if p.startswith('ppt/slides/slide') and p.endswith('.xml')]
            # Reuse slide2.xml if it was dropped, else pick next integer
            candidate = 'ppt/slides/slide2.xml'
            if candidate in (slide_parts[0], slide_parts[-1]):
                candidate = f'ppt/slides/slide{max(existing_nums, default=2) + 1}.xml'
            new_slide_part = candidate
            new_slide_xml, new_slide_rels = build_blank_body_slide(body_layout)
            entries[new_slide_part] = new_slide_xml
            entries[rels_path_for(new_slide_part)] = new_slide_rels

            used_rids = {el.get('Id') for el in pres_rels_xml}
            rid_num = 1
            while f'rId{rid_num}' in used_rids:
                rid_num += 1
            new_rid = f'rId{rid_num}'

            used_sids = {int(el.get('id')) for el in sld_id_lst}
            new_sid = max(used_sids, default=255) + 1

            rel_el = ET.SubElement(pres_rels_xml, f'{{{REL_NS}}}Relationship', {
                'Id': new_rid,
                'Type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide',
                'Target': 'slides/' + posixpath.basename(new_slide_part),
            })
            _ = rel_el
            body_sld_id = ET.Element(P + 'sldId', {'id': str(new_sid), R + 'id': new_rid})
            sld_id_lst.insert(1, body_sld_id)

        # Strip notesSlide references on cover and closing to avoid stale speaker notes
        for kept_el in (cover_el, closing_el):
            kept_part = resolve_target('ppt/presentation.xml', rid_to_rel[kept_el.get(R + 'id')].get('Target'))
            rp = rels_path_for(kept_part)
            if rp in entries:
                rroot = ET.fromstring(entries[rp])
                changed = False
                for rel in list(rroot):
                    if rel.get('Type', '').endswith('/notesSlide'):
                        rroot.remove(rel)
                        changed = True
                if changed:
                    entries[rp] = ET.tostring(rroot, encoding='utf-8', xml_declaration=True)

        entries['ppt/presentation.xml'] = ET.tostring(pres_xml, encoding='utf-8', xml_declaration=True)
        entries['ppt/_rels/presentation.xml.rels'] = ET.tostring(pres_rels_xml, encoding='utf-8', xml_declaration=True)

        # Prune unreachable parts (dropped slides, orphan media, orphan notes)
        reachable = collect_reachable_parts(entries)
        kept_entries = {k: v for k, v in entries.items() if k in reachable}

        # Sync [Content_Types].xml: drop Overrides for removed parts and ensure new_slide_part is registered
        ET.register_namespace('', CT_NS)
        ct_root = ET.fromstring(kept_entries['[Content_Types].xml'])
        existing_overrides = set()
        for ov in list(ct_root):
            if ov.tag == f'{{{CT_NS}}}Override':
                part_name = ov.get('PartName', '').lstrip('/')
                if part_name not in kept_entries:
                    ct_root.remove(ov)
                else:
                    existing_overrides.add(part_name)
        if new_slide_part and new_slide_part not in existing_overrides:
            ET.SubElement(ct_root, f'{{{CT_NS}}}Override', {
                'PartName': '/' + new_slide_part,
                'ContentType': 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
            })
        kept_entries['[Content_Types].xml'] = ET.tostring(ct_root, encoding='utf-8', xml_declaration=True)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(output_path, 'w', compression=ZIP_DEFLATED) as dst:
        for name in sorted(kept_entries):
            dst.writestr(name, kept_entries[name])

    src_size = template_path.stat().st_size
    dst_size = output_path.stat().st_size
    kept_media = [n for n in kept_entries if n.startswith('ppt/media/')]
    return {
        'src_mb': src_size / 1024 / 1024,
        'dst_mb': dst_size / 1024 / 1024,
        'slides': 3 if include_blank_body else 2,
        'media_count': len(kept_media),
        'body_layout': body_layout,
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('template', help='公司原生模板路径（如 assets/reference.pptx）')
    parser.add_argument('output', help='输出的干净工作壳路径')
    parser.add_argument('--no-body', action='store_true', help='只保留封面和封底，不插入空白内页')
    args = parser.parse_args()

    stats = create_clean_shell(Path(args.template), Path(args.output), include_blank_body=not args.no_body)
    print(
        f"已生成干净工作壳：{args.output}\n"
        f"  体积：{stats['src_mb']:.2f} MB -> {stats['dst_mb']:.2f} MB\n"
        f"  页数：{stats['slides']} 页（内页版式：{stats['body_layout']}）\n"
        f"  保留媒体：{stats['media_count']} 个"
    )


if __name__ == '__main__':
    main()
