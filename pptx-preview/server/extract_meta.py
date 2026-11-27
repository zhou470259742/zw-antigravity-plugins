#!/usr/bin/env python3
"""Extract slide count, titles, speaker notes, and normalized element bounding boxes from a .pptx file (stdlib only)."""
import json
import sys
import zipfile
import xml.etree.ElementTree as ET

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def get_text(elem):
    parts = []
    for p in elem.findall(".//a:p", NS):
        runs = [t.text for t in p.findall(".//a:t", NS) if t.text]
        if runs:
            parts.append("".join(runs).strip())
    return "\n".join([x for x in parts if x])


def read_xfrm(xfrm_elem):
    if xfrm_elem is None:
        return None
    off = xfrm_elem.find("a:off", NS)
    ext = xfrm_elem.find("a:ext", NS)
    if off is None or ext is None:
        return None
    try:
        x = int(off.attrib.get("x", "0"))
        y = int(off.attrib.get("y", "0"))
        cx = int(ext.attrib.get("cx", "0"))
        cy = int(ext.attrib.get("cy", "0"))
        return (x, y, cx, cy)
    except ValueError:
        return None


def collect_elements(container, sld_w, sld_h, out, parent_map=None):
    """Collect normalized (0..1) bounding boxes of shapes, textboxes, pictures, and tables."""
    for child in list(container):
        tag = child.tag.split("}")[-1]

        if tag == "grpSp":
            grp_pr = child.find("p:grpSpPr", NS)
            xfrm = grp_pr.find("a:xfrm", NS) if grp_pr is not None else None
            box = read_xfrm(xfrm)
            ch_off = xfrm.find("a:chOff", NS) if xfrm is not None else None
            ch_ext = xfrm.find("a:chExt", NS) if xfrm is not None else None
            if box and ch_off is not None and ch_ext is not None:
                gx, gy, gcx, gcy = box
                cox = int(ch_off.attrib.get("x", "0"))
                coy = int(ch_off.attrib.get("y", "0"))
                ccx = max(1, int(ch_ext.attrib.get("cx", "1")))
                ccy = max(1, int(ch_ext.attrib.get("cy", "1")))

                def map_fn(x, y, cx, cy, _gx=gx, _gy=gy, _gcx=gcx, _gcy=gcy, _cox=cox, _coy=coy, _ccx=ccx, _ccy=ccy, _pm=parent_map):
                    nx = _gx + (x - _cox) * (_gcx / _ccx)
                    ny = _gy + (y - _coy) * (_gcy / _ccy)
                    ncx = cx * (_gcx / _ccx)
                    ncy = cy * (_gcy / _ccy)
                    return _pm(nx, ny, ncx, ncy) if _pm else (nx, ny, ncx, ncy)

                collect_elements(child, sld_w, sld_h, out, map_fn)
            else:
                collect_elements(child, sld_w, sld_h, out, parent_map)
            continue

        kind = None
        name = ""
        text = ""
        box = None

        if tag == "sp":
            nv = child.find("p:nvSpPr/p:cNvPr", NS)
            name = nv.attrib.get("name", "") if nv is not None else ""
            sp_pr = child.find("p:spPr", NS)
            box = read_xfrm(sp_pr.find("a:xfrm", NS) if sp_pr is not None else None)
            text = get_text(child)
            kind = "文本" if text else "形状"
        elif tag == "pic":
            nv = child.find("p:nvPicPr/p:cNvPr", NS)
            name = nv.attrib.get("name", "") if nv is not None else ""
            descr = nv.attrib.get("descr", "") if nv is not None else ""
            sp_pr = child.find("p:spPr", NS)
            box = read_xfrm(sp_pr.find("a:xfrm", NS) if sp_pr is not None else None)
            kind = "图片"
            text = descr or name or "图片元素"
        elif tag == "graphicFrame":
            nv = child.find("p:nvGraphicFramePr/p:cNvPr", NS)
            name = nv.attrib.get("name", "") if nv is not None else ""
            box = read_xfrm(child.find("p:xfrm", NS))
            is_tbl = child.find(".//a:tbl", NS) is not None
            kind = "表格" if is_tbl else "图表"
            raw_t = get_text(child)
            if raw_t:
                text = " / ".join([ln for ln in raw_t.split("\n")[:6]])
            else:
                text = name or kind
        else:
            continue

        if not box:
            continue

        x, y, cx, cy = parent_map(*box) if parent_map else box
        nx = max(0.0, min(1.0, x / sld_w))
        ny = max(0.0, min(1.0, y / sld_h))
        nw = max(0.0, min(1.0 - nx, cx / sld_w))
        nh = max(0.0, min(1.0 - ny, cy / sld_h))

        # Skip ultra-thin decorative lines / invisible micro accents without text
        if kind == "形状" and (nw < 0.03 or nh < 0.03):
            continue
        # Skip full-canvas blank background rectangles
        if kind == "形状" and nw > 0.94 and nh > 0.90:
            continue
        if nw < 0.015 or nh < 0.015:
            continue

        compact_text = " ".join(text.split())
        if len(compact_text) > 120:
            compact_text = compact_text[:117] + "…"

        out.append({
            "id": len(out) + 1,
            "kind": kind,
            "name": name or f"{kind} {len(out) + 1}",
            "text": compact_text,
            "x": round(nx, 4),
            "y": round(ny, 4),
            "w": round(nw, 4),
            "h": round(nh, 4),
        })


def extract(pptx_path):
    slides_out = []
    with zipfile.ZipFile(pptx_path, "r") as z:
        pres_xml = ET.fromstring(z.read("ppt/presentation.xml"))
        sld_sz = pres_xml.find("p:sldSz", NS)
        sld_w = int(sld_sz.attrib.get("cx", "12192000")) if sld_sz is not None else 12192000
        sld_h = int(sld_sz.attrib.get("cy", "6858000")) if sld_sz is not None else 6858000

        pres_rels = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
        rid_to_target = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in pres_rels.findall("rel:Relationship", NS)
        }
        sld_ids = pres_xml.findall(".//p:sldIdLst/p:sldId", NS)
        for idx, sld_id in enumerate(sld_ids, start=1):
            rid = sld_id.attrib.get(f"{{{NS['r']}}}id", "")
            target = rid_to_target.get(rid, "")
            if not target:
                continue
            slide_path = target if target.startswith("ppt/") else f"ppt/{target.lstrip('/')}"
            slide_title = ""
            notes_text = ""
            elements = []

            if slide_path in z.namelist():
                s_root = ET.fromstring(z.read(slide_path))
                candidates = []
                for sp in s_root.findall(".//p:sp", NS):
                    txt = get_text(sp)
                    if txt:
                        first_line = txt.split("\n")[0].strip()
                        if len(first_line) >= 2:
                            candidates.append(first_line)
                if candidates:
                    slide_title = candidates[0]
                    if len(slide_title) <= 6 and len(candidates) > 1 and len(candidates[1]) > len(slide_title):
                        slide_title = candidates[1]
                    slide_title = slide_title[:60]

                sp_tree = s_root.find(".//p:cSld/p:spTree", NS)
                if sp_tree is not None:
                    collect_elements(sp_tree, sld_w, sld_h, elements)

            slide_name = slide_path.split("/")[-1]
            rels_path = f"ppt/slides/_rels/{slide_name}.rels"
            if rels_path in z.namelist():
                s_rels = ET.fromstring(z.read(rels_path))
                for rel in s_rels.findall("rel:Relationship", NS):
                    if "notesSlide" in rel.attrib.get("Type", ""):
                        nt = rel.attrib["Target"].replace("../", "ppt/")
                        if not nt.startswith("ppt/"):
                            nt = f"ppt/slides/{nt}"
                        if nt in z.namelist():
                            n_root = ET.fromstring(z.read(nt))
                            note_chunks = []
                            for sp in n_root.findall(".//p:sp", NS):
                                ph = sp.find(".//p:nvPr/p:ph", NS)
                                if ph is not None and ph.attrib.get("type") == "sldNum":
                                    continue
                                t = get_text(sp)
                                if t and not t.isdigit():
                                    note_chunks.append(t)
                            notes_text = "\n".join(note_chunks).strip()
                        break

            slides_out.append({
                "index": idx,
                "title": slide_title or f"第 {idx} 页",
                "notes": notes_text,
                "elements": elements,
            })
    return slides_out


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("[]")
        sys.exit(0)
    try:
        print(json.dumps(extract(sys.argv[1]), ensure_ascii=False))
    except Exception as e:
        sys.stderr.write(f"extract_meta error: {e}\n")
        print("[]")
