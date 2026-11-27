#!/usr/bin/env python3
"""
High-speed PPTX inspection, canonical per-slide dependency hashing,
subset slicing, PyMuPDF rasterization, and incremental PDF merging.
"""
import argparse
import hashlib
import json
import os
import posixpath
import shutil
import subprocess
import sys
import zipfile
from typing import Dict, List, Optional, Set, Tuple

try:
    from lxml import etree as LET
    HAS_LXML = True
except ImportError:
    import xml.etree.ElementTree as ET
    LET = None
    HAS_LXML = False

import xml.etree.ElementTree as ET_STD

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}

NS_A = NS["a"]
NS_P = NS["p"]
NS_R = NS["r"]
NS_REL = NS["rel"]
NS_CT = NS["ct"]


# ---------------------------------------------------------------------------
# Metadata Extraction Helpers (mirrors extract_meta.py cleanly)
# ---------------------------------------------------------------------------
def _get_text(elem) -> str:
    parts = []
    for p in elem.findall(f".//{{{NS_A}}}p"):
        runs = [t.text for t in p.findall(f".//{{{NS_A}}}t") if t.text]
        if runs:
            parts.append("".join(runs).strip())
    return "\n".join([x for x in parts if x])


def _read_xfrm(xfrm_elem):
    if xfrm_elem is None:
        return None
    off = xfrm_elem.find(f"{{{NS_A}}}off")
    ext = xfrm_elem.find(f"{{{NS_A}}}ext")
    if off is None or ext is None:
        return None
    try:
        return (
            int(off.attrib.get("x", "0")),
            int(off.attrib.get("y", "0")),
            int(ext.attrib.get("cx", "0")),
            int(ext.attrib.get("cy", "0")),
        )
    except ValueError:
        return None


def _collect_elements(container, sld_w: int, sld_h: int, out: list, parent_map=None):
    for child in list(container):
        tag = child.tag.split("}")[-1]
        if tag == "grpSp":
            grp_pr = child.find(f"{{{NS_P}}}grpSpPr")
            xfrm = grp_pr.find(f"{{{NS_A}}}xfrm") if grp_pr is not None else None
            box = _read_xfrm(xfrm)
            ch_off = xfrm.find(f"{{{NS_A}}}chOff") if xfrm is not None else None
            ch_ext = xfrm.find(f"{{{NS_A}}}chExt") if xfrm is not None else None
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

                _collect_elements(child, sld_w, sld_h, out, map_fn)
            else:
                _collect_elements(child, sld_w, sld_h, out, parent_map)
            continue

        kind = None
        name = ""
        text = ""
        box = None

        if tag == "sp":
            nv = child.find(f"{{{NS_P}}}nvSpPr/{{{NS_P}}}cNvPr")
            name = nv.attrib.get("name", "") if nv is not None else ""
            sp_pr = child.find(f"{{{NS_P}}}spPr")
            box = _read_xfrm(sp_pr.find(f"{{{NS_A}}}xfrm") if sp_pr is not None else None)
            text = _get_text(child)
            kind = "文本" if text else "形状"
        elif tag == "pic":
            nv = child.find(f"{{{NS_P}}}nvPicPr/{{{NS_P}}}cNvPr")
            name = nv.attrib.get("name", "") if nv is not None else ""
            descr = nv.attrib.get("descr", "") if nv is not None else ""
            sp_pr = child.find(f"{{{NS_P}}}spPr")
            box = _read_xfrm(sp_pr.find(f"{{{NS_A}}}xfrm") if sp_pr is not None else None)
            kind = "图片"
            text = descr or name or "图片元素"
        elif tag == "graphicFrame":
            nv = child.find(f"{{{NS_P}}}nvGraphicFramePr/{{{NS_P}}}cNvPr")
            name = nv.attrib.get("name", "") if nv is not None else ""
            box = _read_xfrm(child.find(f"{{{NS_P}}}xfrm"))
            is_tbl = child.find(f".//{{{NS_A}}}tbl") is not None
            kind = "表格" if is_tbl else "图表"
            raw_t = _get_text(child)
            text = " / ".join([ln for ln in raw_t.split("\n")[:6]]) if raw_t else (name or kind)
        else:
            continue

        if not box:
            continue

        x, y, cx, cy = parent_map(*box) if parent_map else box
        nx = max(0.0, min(1.0, x / sld_w))
        ny = max(0.0, min(1.0, y / sld_h))
        nw = max(0.0, min(1.0 - nx, cx / sld_w))
        nh = max(0.0, min(1.0 - ny, cy / sld_h))

        if kind == "形状" and (nw < 0.03 or nh < 0.03):
            continue
        if kind == "形状" and nw > 0.94 and nh > 0.90:
            continue
        if nw < 0.015 or nh < 0.015:
            continue

        compact = " ".join(text.split())
        if len(compact) > 120:
            compact = compact[:117] + "…"

        out.append({
            "id": len(out) + 1,
            "kind": kind,
            "name": name or f"{kind} {len(out) + 1}",
            "text": compact,
            "x": round(nx, 4),
            "y": round(ny, 4),
            "w": round(nw, 4),
            "h": round(nh, 4),
        })


# ---------------------------------------------------------------------------
# ZIP / XML Canonicalization & Dependency Closure
# ---------------------------------------------------------------------------
def _norm_part(base_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    base_dir = posixpath.dirname(base_part)
    return posixpath.normpath(posixpath.join(base_dir, target)).lstrip("/")


def _rels_for(part: str) -> str:
    d, b = posixpath.split(part)
    return f"{d}/_rels/{b}.rels" if d else f"_rels/{b}.rels"


def _xml_c14n_digest(raw_bytes: bytes) -> str:
    """Canonicalize XML bytes so WPS / PowerPoint / python-pptx saves match identically when unchanged."""
    try:
        if HAS_LXML:
            root = LET.fromstring(raw_bytes)
            cbytes = LET.tostring(root, method="c14n", exclusive=True)
        else:
            cbytes = ET_STD.canonicalize(raw_bytes.decode("utf-8")).encode("utf-8")
        return hashlib.sha256(cbytes).hexdigest()[:24]
    except Exception:
        return hashlib.sha256(raw_bytes).hexdigest()[:24]


def _part_digest(z: zipfile.ZipFile, info_map: Dict[str, zipfile.ZipInfo], part: str, cache: Dict[str, str]) -> str:
    if part in cache:
        return cache[part]
    if part not in info_map:
        return "missing"
    lower = part.lower()
    if lower.endswith(".xml") or lower.endswith(".rels"):
        d = _xml_c14n_digest(z.read(part))
    else:
        info = info_map[part]
        d = f"{info.CRC:08x}:{info.file_size}"
    cache[part] = d
    return d


def _has_slidenum_bytes(raw: bytes) -> bool:
    low = raw.lower()
    return b'type="slidenum"' in low or b"type='slidenum'" in low


def cmd_inspect(pptx_path: str) -> dict:
    if not zipfile.is_zipfile(pptx_path):
        return {
            "isPptx": False,
            "totalSlides": 0,
            "padWidth": 2,
            "globalHash": "",
            "globalHasSlideNum": False,
            "slideHashes": [],
            "slideHasSlideNum": [],
            "slideWeights": [],
            "slides": [],
        }

    parse_xml = LET.fromstring if HAS_LXML else ET_STD.fromstring
    part_digest_cache: Dict[str, str] = {}

    with zipfile.ZipFile(pptx_path, "r") as z:
        info_map = {item.filename: item for item in z.infolist() if not item.filename.endswith("/")}
        namelist = set(info_map.keys())

        pres_raw = z.read("ppt/presentation.xml")
        pres_root = parse_xml(pres_raw)
        sld_sz = pres_root.find(f"{{{NS_P}}}sldSz")
        sld_w = int(sld_sz.attrib.get("cx", "12192000")) if sld_sz is not None else 12192000
        sld_h = int(sld_sz.attrib.get("cy", "6858000")) if sld_sz is not None else 6858000

        prels_raw = z.read("ppt/_rels/presentation.xml.rels")
        prels_root = parse_xml(prels_raw)
        rid_to_rel: Dict[str, Tuple[str, str]] = {}
        for rel in prels_root.findall(f"{{{NS_REL}}}Relationship"):
            rid_to_rel[rel.attrib["Id"]] = (rel.attrib.get("Type", ""), rel.attrib.get("Target", ""))

        # Compute globalHash (presentation properties + masters + layouts + themes + fonts + tableStyles)
        # Note: exclude sldIdLst and sectionLst so inserting/deleting a slide without touching masters preserves globalHash
        gh = hashlib.sha256()
        pres_norm_chunks = []
        for tag_name in ("sldSz", "notesSz", "defaultTextStyle"):
            el = pres_root.find(f"{{{NS_P}}}{tag_name}")
            if el is not None:
                raw_sub = (LET.tostring(el, method="c14n", exclusive=True) if HAS_LXML else ET_STD.tostring(el))
                pres_norm_chunks.append(raw_sub)
        if "firstSlideNum" in pres_root.attrib:
            pres_norm_chunks.append(f"firstSlideNum={pres_root.attrib['firstSlideNum']}".encode())
        for c in pres_norm_chunks:
            gh.update(c)

        global_parts = sorted(
            fn for fn in namelist
            if (
                fn.startswith("ppt/slideMasters/")
                or fn.startswith("ppt/slideLayouts/")
                or fn.startswith("ppt/theme/")
                or fn.startswith("ppt/fonts/")
                or fn in ("ppt/presProps.xml", "ppt/viewProps.xml", "ppt/tableStyles.xml")
            )
        )

        # Also gather any media referenced by masters/layouts/themes and propagate master slidenum -> layout
        layout_has_slidenum: Dict[str, bool] = {}
        master_has_slidenum: Dict[str, bool] = {}
        global_has_slidenum = False
        extra_global_media: Set[str] = set()
        for gp in global_parts:
            gh.update(gp.encode())
            gh.update(_part_digest(z, info_map, gp, part_digest_cache).encode())
            if gp.endswith(".xml") and gp.startswith("ppt/slideMasters/"):
                has_sn = _has_slidenum_bytes(z.read(gp))
                master_has_slidenum[gp] = has_sn
                if has_sn:
                    global_has_slidenum = True
            elif gp.endswith(".xml") and gp.startswith("ppt/slideLayouts/"):
                has_sn = _has_slidenum_bytes(z.read(gp))
                layout_has_slidenum[gp] = has_sn
                if has_sn:
                    global_has_slidenum = True
            if gp.endswith(".rels"):
                try:
                    rr = parse_xml(z.read(gp))
                    owner_part = gp.replace("/_rels/", "/").removesuffix(".rels")
                    for rel in rr.findall(f"{{{NS_REL}}}Relationship"):
                        if rel.attrib.get("TargetMode") == "External":
                            continue
                        nxt = _norm_part(owner_part, rel.attrib["Target"])
                        if nxt in namelist and not nxt.startswith("ppt/slides/"):
                            extra_global_media.add(nxt)
                except Exception:
                    pass

        for gp in global_parts:
            if gp.startswith("ppt/slideLayouts/_rels/") and gp.endswith(".rels"):
                owner_layout = gp.replace("/_rels/", "/").removesuffix(".rels")
                try:
                    rr = parse_xml(z.read(gp))
                    for rel in rr.findall(f"{{{NS_REL}}}Relationship"):
                        if rel.attrib.get("TargetMode") == "External":
                            continue
                        nxt = _norm_part(owner_layout, rel.attrib["Target"])
                        if master_has_slidenum.get(nxt, False):
                            layout_has_slidenum[owner_layout] = True
                except Exception:
                    pass

        for gm in sorted(extra_global_media):
            gh.update(gm.encode())
            gh.update(_part_digest(z, info_map, gm, part_digest_cache).encode())
        global_hash = gh.hexdigest()[:24]

        # Parse slides in presentation order
        sld_ids = pres_root.findall(f".//{{{NS_P}}}sldIdLst/{{{NS_P}}}sldId")
        slides_meta = []
        slide_hashes: List[str] = []
        slide_has_slidenum: List[bool] = []
        slide_weights: List[int] = []

        for idx, sld_id in enumerate(sld_ids, start=1):
            rid = sld_id.attrib.get(f"{{{NS_R}}}id", "")
            _, target = rid_to_rel.get(rid, ("", ""))
            if not target:
                continue
            slide_path = _norm_part("ppt/presentation.xml", target)
            slide_title = ""
            notes_text = ""
            elements: list = []
            has_sn = False

            sh = hashlib.sha256()
            if slide_path in namelist:
                slide_raw = z.read(slide_path)
                sh.update(_part_digest(z, info_map, slide_path, part_digest_cache).encode())
                if _has_slidenum_bytes(slide_raw):
                    has_sn = True
                s_root = parse_xml(slide_raw)

                candidates = []
                for sp in s_root.findall(f".//{{{NS_P}}}sp"):
                    txt = _get_text(sp)
                    if txt:
                        first_line = txt.split("\n")[0].strip()
                        if len(first_line) >= 2:
                            candidates.append(first_line)
                if candidates:
                    slide_title = candidates[0]
                    if len(slide_title) <= 6 and len(candidates) > 1 and len(candidates[1]) > len(slide_title):
                        slide_title = candidates[1]
                    slide_title = slide_title[:60]

                sp_tree = s_root.find(f".//{{{NS_P}}}cSld/{{{NS_P}}}spTree")
                if sp_tree is not None:
                    _collect_elements(sp_tree, sld_w, sld_h, elements)

            # BFS slide transitive dependencies for deterministic content fingerprint
            # Normalize owner path labels so slide partname renumbering (after insert/delete) preserves hashes!
            visited: Set[str] = {slide_path}
            queue: List[Tuple[str, str]] = [(slide_path, "__SLIDE__")]
            rel_edges: List[Tuple[str, str, str]] = []
            slide_media: Set[str] = set()
            notes_path: Optional[str] = None

            while queue:
                cur, cur_role = queue.pop(0)
                rp = _rels_for(cur)
                if rp not in namelist:
                    continue
                rr = parse_xml(z.read(rp))
                for rel in rr.findall(f"{{{NS_REL}}}Relationship"):
                    rtype = rel.attrib.get("Type", "")
                    if rel.attrib.get("TargetMode") == "External":
                        rel_edges.append((cur_role, rtype, f"ext:{rel.attrib.get('Target', '')}"))
                        continue
                    nxt = _norm_part(cur, rel.attrib["Target"])
                    if "notesSlide" in rtype and nxt in namelist and cur == slide_path:
                        notes_path = nxt
                    if nxt.startswith("ppt/slideLayouts/") or nxt.startswith("ppt/slideMasters/"):
                        if layout_has_slidenum.get(nxt, False):
                            has_sn = True
                        rel_edges.append((cur_role, rtype, _part_digest(z, info_map, nxt, part_digest_cache)))
                        continue
                    if nxt in namelist:
                        nxt_digest = _part_digest(z, info_map, nxt, part_digest_cache)
                        rel_edges.append((cur_role, rtype, nxt_digest))
                        if nxt.startswith("ppt/media/"):
                            slide_media.add(nxt)
                        if nxt not in visited and (nxt.endswith(".xml") or nxt.endswith(".rels")):
                            visited.add(nxt)
                            queue.append((nxt, f"part:{nxt_digest}"))

            for edge in sorted(rel_edges):
                sh.update(f"{edge[0]}|{edge[1]}|{edge[2]}\n".encode())

            if notes_path and notes_path in namelist:
                try:
                    n_root = parse_xml(z.read(notes_path))
                    note_chunks = []
                    for sp in n_root.findall(f".//{{{NS_P}}}sp"):
                        ph = sp.find(f".//{{{NS_P}}}nvPr/{{{NS_P}}}ph")
                        if ph is not None and ph.attrib.get("type") == "sldNum":
                            continue
                        t = _get_text(sp)
                        if t and not t.isdigit():
                            note_chunks.append(t)
                    notes_text = "\n".join(note_chunks).strip()
                except Exception:
                    pass

            media_bytes = sum(info_map[m].file_size for m in slide_media if m in info_map)
            slide_weights.append(max(200_000, media_bytes))
            slide_hashes.append(sh.hexdigest()[:24])
            slide_has_slidenum.append(has_sn)
            slides_meta.append({
                "index": idx,
                "title": slide_title or f"第 {idx} 页",
                "notes": notes_text,
                "elements": elements,
            })

    total = len(slides_meta)
    pad_w = max(2, len(str(total)))
    return {
        "isPptx": True,
        "totalSlides": total,
        "padWidth": pad_w,
        "globalHash": global_hash,
        "globalHasSlideNum": global_has_slidenum,
        "slideHashes": slide_hashes,
        "slideHasSlideNum": slide_has_slidenum,
        "slideWeights": slide_weights,
        "slides": slides_meta,
    }


def cmd_prepare_subset(pptx_path: str, out_path: str, indices_csv: str):
    if not HAS_LXML:
        raise RuntimeError("lxml is required for safe subset slicing")
    keep_indices = sorted({int(x.strip()) for x in indices_csv.split(",") if x.strip()})
    if not keep_indices:
        raise ValueError("No slide indices provided")
    keep_set = set(keep_indices)

    with zipfile.ZipFile(pptx_path, "r") as zin:
        namelist = set(zin.namelist())
        pres_root = LET.fromstring(zin.read("ppt/presentation.xml"))
        prels_root = LET.fromstring(zin.read("ppt/_rels/presentation.xml.rels"))
        ct_root = LET.fromstring(zin.read("[Content_Types].xml"))

        sld_id_lst = pres_root.find(f"{{{NS_P}}}sldIdLst")
        if sld_id_lst is None:
            raise ValueError("Missing sldIdLst in presentation.xml")

        keep_rids: Set[str] = set()
        for idx, sid in enumerate(list(sld_id_lst), start=1):
            rid = sid.attrib.get(f"{{{NS_R}}}id", "")
            if idx in keep_set:
                keep_rids.add(rid)
            else:
                sld_id_lst.remove(sid)

        # Strip extension lists that may hold section slide references to removed slides
        ext_lst = pres_root.find(f"{{{NS_P}}}extLst")
        if ext_lst is not None:
            pres_root.remove(ext_lst)
        cust_show = pres_root.find(f"{{{NS_P}}}custShowLst")
        if cust_show is not None:
            pres_root.remove(cust_show)

        needed: Set[str] = {
            "[Content_Types].xml",
            "_rels/.rels",
            "ppt/presentation.xml",
            "ppt/_rels/presentation.xml.rels",
        }
        queue: List[str] = []

        # Root _rels/.rels entries (docProps/core.xml, app.xml, thumbnail, etc.)
        if "_rels/.rels" in namelist:
            root_rels = LET.fromstring(zin.read("_rels/.rels"))
            for rel in root_rels.findall(f"{{{NS_REL}}}Relationship"):
                if rel.attrib.get("TargetMode") == "External":
                    continue
                tgt = _norm_part("", rel.attrib["Target"])
                if tgt in namelist:
                    queue.append(tgt)

        # Presentation relationships: keep masters, themes, presProps, viewProps, tableStyles, plus kept slides
        for rel in list(prels_root.findall(f"{{{NS_REL}}}Relationship")):
            rtype = rel.attrib.get("Type", "")
            rid = rel.attrib.get("Id", "")
            if rel.attrib.get("TargetMode") == "External":
                continue
            tgt = _norm_part("ppt/presentation.xml", rel.attrib["Target"])
            if rtype.endswith("/slide"):
                if rid in keep_rids:
                    queue.append(tgt)
                else:
                    prels_root.remove(rel)
            else:
                queue.append(tgt)

        # Transitive closure over .rels
        while queue:
            part = queue.pop(0)
            if part in needed or part not in namelist:
                continue
            needed.add(part)
            rp = _rels_for(part)
            if rp in namelist:
                needed.add(rp)
                rr = LET.fromstring(zin.read(rp))
                for rel in rr.findall(f"{{{NS_REL}}}Relationship"):
                    if rel.attrib.get("TargetMode") == "External":
                        continue
                    nxt = _norm_part(part, rel.attrib["Target"])
                    if nxt in namelist and nxt not in needed:
                        queue.append(nxt)

        # Prune Content_Types Overrides pointing to omitted files
        for ov in list(ct_root.findall(f"{{{NS_CT}}}Override")):
            pn = ov.attrib.get("PartName", "").lstrip("/")
            if pn not in needed:
                ct_root.remove(ov)

        tmp_out = out_path + ".tmp"
        with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename.endswith("/"):
                    continue
                if item.filename == "ppt/presentation.xml":
                    zout.writestr(item, LET.tostring(pres_root, encoding="utf-8", xml_declaration=True))
                elif item.filename == "ppt/_rels/presentation.xml.rels":
                    zout.writestr(item, LET.tostring(prels_root, encoding="utf-8", xml_declaration=True))
                elif item.filename == "[Content_Types].xml":
                    zout.writestr(item, LET.tostring(ct_root, encoding="utf-8", xml_declaration=True))
                elif item.filename in needed:
                    zout.writestr(item, zin.read(item.filename))
        os.replace(tmp_out, out_path)


def cmd_rasterize_pdf(
    pdf_path: str,
    out_dir: str,
    hi_dpi: int,
    lo_dpi: int,
    map_indices_csv: Optional[str],
    pad_width: int,
):
    os.makedirs(out_dir, exist_ok=True)
    map_indices: Optional[List[int]] = None
    if map_indices_csv:
        map_indices = [int(x.strip()) for x in map_indices_csv.split(",") if x.strip()]

    try:
        import fitz  # PyMuPDF

        doc = fitz.open(pdf_path)
        page_count = doc.page_count
        if map_indices is not None and len(map_indices) != page_count:
            raise ValueError(f"Subset PDF page count ({page_count}) != mapped count ({len(map_indices)})")

        eff_pad = max(pad_width, len(str(max(map_indices) if map_indices else page_count)))
        mat_hi = fitz.Matrix(hi_dpi / 72.0, hi_dpi / 72.0)
        mat_lo = fitz.Matrix(lo_dpi / 72.0, lo_dpi / 72.0)

        for i in range(page_count):
            target_idx = map_indices[i] if map_indices is not None else (i + 1)
            page = doc.load_page(i)
            slide_name = f"slide-{target_idx:0{eff_pad}d}.png"
            thumb_name = f"thumb-{target_idx:0{eff_pad}d}.jpg"
            page.get_pixmap(matrix=mat_hi, alpha=False).save(os.path.join(out_dir, slide_name))
            page.get_pixmap(matrix=mat_lo, alpha=False).save(os.path.join(out_dir, thumb_name), jpg_quality=72)
        doc.close()
        return {"engine": "fitz", "pages": page_count}
    except ImportError:
        # Clean fallback via pdftoppm
        if map_indices is None:
            subprocess.run(["pdftoppm", "-png", "-r", str(hi_dpi), pdf_path, os.path.join(out_dir, "slide")], check=True)
            subprocess.run(["pdftoppm", "-jpeg", "-jpegopt", "quality=72", "-r", str(lo_dpi), pdf_path, os.path.join(out_dir, "thumb")], check=True)
            return {"engine": "pdftoppm", "pages": 0}
        # Map subset pages individually via pdftoppm
        tmp_dir = os.path.join(out_dir, "__ppm_tmp")
        os.makedirs(tmp_dir, exist_ok=True)
        try:
            subprocess.run(["pdftoppm", "-png", "-r", str(hi_dpi), pdf_path, os.path.join(tmp_dir, "s")], check=True)
            subprocess.run(["pdftoppm", "-jpeg", "-jpegopt", "quality=72", "-r", str(lo_dpi), pdf_path, os.path.join(tmp_dir, "t")], check=True)
            s_files = sorted(f for f in os.listdir(tmp_dir) if f.startswith("s-") and f.endswith(".png"))
            t_files = sorted(f for f in os.listdir(tmp_dir) if f.startswith("t-") and f.endswith(".jpg"))
            if len(s_files) != len(map_indices):
                raise ValueError(f"pdftoppm subset count {len(s_files)} != {len(map_indices)}")
            eff_pad = max(pad_width, len(str(max(map_indices))))
            for i, target_idx in enumerate(map_indices):
                shutil.move(os.path.join(tmp_dir, s_files[i]), os.path.join(out_dir, f"slide-{target_idx:0{eff_pad}d}.png"))
                shutil.move(os.path.join(tmp_dir, t_files[i]), os.path.join(out_dir, f"thumb-{target_idx:0{eff_pad}d}.jpg"))
            return {"engine": "pdftoppm", "pages": len(map_indices)}
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)


def cmd_pdf_count(pdf_path: str) -> int:
    try:
        import fitz
        doc = fitz.open(pdf_path)
        n = doc.page_count
        doc.close()
        return n
    except ImportError:
        from pypdf import PdfReader
        return len(PdfReader(pdf_path).pages)


def cmd_merge_pdf(prev_pdf: str, sub_pdf: Optional[str], out_pdf: str, mapping_json_path: str):
    with open(mapping_json_path, "r", encoding="utf-8") as f:
        mapping = json.load(f)

    try:
        import fitz
        out_doc = fitz.open()
        prev_doc = fitz.open(prev_pdf) if prev_pdf and os.path.exists(prev_pdf) else None
        sub_doc = fitz.open(sub_pdf) if sub_pdf and os.path.exists(sub_pdf) else None
        file_docs: Dict[str, "fitz.Document"] = {}
        tmp_pdf = out_pdf + ".tmp"
        try:
            for item in mapping:
                src = item["source"]
                if src == "prev":
                    if prev_doc is None:
                        raise RuntimeError("prev PDF missing")
                    p0 = int(item["prevIndex"]) - 1
                    out_doc.insert_pdf(prev_doc, from_page=p0, to_page=p0)
                elif src == "sub":
                    if sub_doc is None:
                        raise RuntimeError("sub PDF missing")
                    p0 = int(item["subIndex"]) - 1
                    out_doc.insert_pdf(sub_doc, from_page=p0, to_page=p0)
                elif src == "file":
                    fpath = item["file"]
                    if fpath not in file_docs:
                        if not os.path.exists(fpath):
                            raise RuntimeError(f"chunk PDF missing: {fpath}")
                        file_docs[fpath] = fitz.open(fpath)
                    p0 = int(item["page"]) - 1
                    out_doc.insert_pdf(file_docs[fpath], from_page=p0, to_page=p0)
                else:
                    raise ValueError(f"Unknown mapping source: {src}")

            if out_doc.page_count != len(mapping):
                raise RuntimeError(f"Merged page count {out_doc.page_count} != {len(mapping)}")
            out_doc.save(tmp_pdf, garbage=2, deflate=True)
        finally:
            if prev_doc:
                prev_doc.close()
            if sub_doc:
                sub_doc.close()
            for d in file_docs.values():
                d.close()
            out_doc.close()
        os.replace(tmp_pdf, out_pdf)
        return {"engine": "fitz", "pages": len(mapping)}
    except ImportError:
        from pypdf import PdfReader, PdfWriter
        writer = PdfWriter()
        prev_r = PdfReader(prev_pdf) if prev_pdf and os.path.exists(prev_pdf) else None
        sub_r = PdfReader(sub_pdf) if sub_pdf and os.path.exists(sub_pdf) else None
        file_rs = {}
        for item in mapping:
            src = item["source"]
            if src == "prev":
                writer.add_page(prev_r.pages[int(item["prevIndex"]) - 1])
            elif src == "sub":
                writer.add_page(sub_r.pages[int(item["subIndex"]) - 1])
            elif src == "file":
                fpath = item["file"]
                if fpath not in file_rs:
                    file_rs[fpath] = PdfReader(fpath)
                writer.add_page(file_rs[fpath].pages[int(item["page"]) - 1])
            else:
                raise ValueError(f"Unknown mapping source: {src}")
        if len(writer.pages) != len(mapping):
            raise RuntimeError("Merged PDF count mismatch")
        tmp_pdf = out_pdf + ".tmp"
        with open(tmp_pdf, "wb") as fp:
            writer.write(fp)
        os.replace(tmp_pdf, out_pdf)
        return {"engine": "pypdf", "pages": len(mapping)}


def main():
    parser = argparse.ArgumentParser()
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_ins = sub.add_parser("inspect")
    p_ins.add_argument("pptx")

    p_sub = sub.add_parser("prepare_subset")
    p_sub.add_argument("pptx")
    p_sub.add_argument("out_pptx")
    p_sub.add_argument("indices_csv")

    p_ras = sub.add_parser("rasterize_pdf")
    p_ras.add_argument("pdf")
    p_ras.add_argument("out_dir")
    p_ras.add_argument("hi_dpi", type=int)
    p_ras.add_argument("lo_dpi", type=int)
    p_ras.add_argument("--map-indices", default=None)
    p_ras.add_argument("--pad", type=int, default=2)

    p_cnt = sub.add_parser("pdf_count")
    p_cnt.add_argument("pdf")

    p_mrg = sub.add_parser("merge_pdf")
    p_mrg.add_argument("prev_pdf")
    p_mrg.add_argument("sub_pdf")
    p_mrg.add_argument("out_pdf")
    p_mrg.add_argument("mapping_json")

    args = parser.parse_args()
    if args.cmd == "inspect":
        print(json.dumps(cmd_inspect(args.pptx), ensure_ascii=False))
    elif args.cmd == "prepare_subset":
        cmd_prepare_subset(args.pptx, args.out_pptx, args.indices_csv)
        print(json.dumps({"ok": True}))
    elif args.cmd == "rasterize_pdf":
        res = cmd_rasterize_pdf(args.pdf, args.out_dir, args.hi_dpi, args.lo_dpi, args.map_indices, args.pad)
        print(json.dumps(res))
    elif args.cmd == "pdf_count":
        print(json.dumps({"pages": cmd_pdf_count(args.pdf)}))
    elif args.cmd == "merge_pdf":
        res = cmd_merge_pdf(args.prev_pdf, args.sub_pdf or None, args.out_pdf, args.mapping_json)
        print(json.dumps(res))


if __name__ == "__main__":
    main()
