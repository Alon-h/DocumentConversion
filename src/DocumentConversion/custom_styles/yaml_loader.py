"""
Declarative Custom YAML Styles for DocumentConversion.

Allows users to add a new simple document style (LaTeX package + matching .docx
template with Word Table/Paragraph Styles) via a lightweight `.yaml` file in
`styles/` (or `DOCCONV_STYLES_DIR`), with zero Python code changes.
"""

from dataclasses import dataclass, field
import os
import re
from typing import Dict, List, Optional, Tuple

import yaml
from lxml import etree

from ..config import STYLES_DIR, RTL_LANGUAGES, W
from ..core.docx_utils import parse_xml, serialize_xml
from ..core.tex_utils import parse_latex_command_args


MARKER_CBOX_START = "CBOXSTART"
MARKER_CBOX_BODY = "CBOXBODY"
MARKER_CBOX_END = "CBOXEND"
MARKER_CPARA_START = "CPARASTART"
MARKER_CPARA_END = "CPARAEND"
MARKER_CPARA_CMD = "CPARACMD"


@dataclass
class CustomBoxSpec:
    latex_env: str
    word_table_style: str
    has_title: bool = True
    numbered: bool = False
    within_section: bool = False
    title_prefix_en: str = ""
    title_prefix_he: str = ""
    fallback_border: str = "1D4ED8"
    fallback_title_bg: str = "1D4ED8"
    fallback_body_bg: str = "EBF3FF"
    fallback_title_text: str = "FFFFFF"


@dataclass
class CustomParaSpec:
    word_style: str
    latex_env: Optional[str] = None
    latex_cmd: Optional[str] = None


@dataclass
class CustomStyleSpec:
    name: str
    latex_package: str = ""
    template: str = ""
    source_path: str = ""
    boxes: List[CustomBoxSpec] = field(default_factory=list)
    paragraphs: List[CustomParaSpec] = field(default_factory=list)


def _get_search_dirs(extra_dirs: Optional[List[str]] = None) -> List[str]:
    dirs: List[str] = []
    if extra_dirs:
        dirs.extend(d for d in extra_dirs if d)
    env_dir = os.environ.get("DOCCONV_STYLES_DIR")
    if env_dir:
        for part in env_dir.split(os.pathsep):
            if part.strip():
                dirs.append(part.strip())
    dirs.append(STYLES_DIR)
    # Deduplicate preserving order
    seen = set()
    out = []
    for d in dirs:
        nd = os.path.abspath(d)
        if nd not in seen:
            seen.add(nd)
            out.append(nd)
    return out


def _load_yaml_spec(path: str) -> Optional[CustomStyleSpec]:
    try:
        with open(path, "r", encoding="utf-8") as f:
            raw = yaml.safe_load(f)
    except Exception as exc:
        print(f"  Warning: failed to load custom style YAML '{path}': {exc}")
        return None
    if not isinstance(raw, dict):
        return None

    stem = os.path.splitext(os.path.basename(path))[0]
    name = str(raw.get("name") or stem).strip().lower()
    if not name or name in ("auto", "general", "ipho", "review"):
        return None

    boxes: List[CustomBoxSpec] = []
    for b in (raw.get("boxes") or []):
        if isinstance(b, dict) and b.get("latex_env") and b.get("word_table_style"):
            boxes.append(CustomBoxSpec(
                latex_env=str(b["latex_env"]).strip(),
                word_table_style=str(b["word_table_style"]).strip(),
                has_title=bool(b.get("has_title", True)),
                numbered=bool(b.get("numbered", False)),
                within_section=bool(b.get("within_section", False)),
                title_prefix_en=str(b.get("title_prefix_en") or ""),
                title_prefix_he=str(b.get("title_prefix_he") or ""),
                fallback_border=str(b.get("fallback_border") or "1D4ED8").lstrip("#"),
                fallback_title_bg=str(b.get("fallback_title_bg") or "1D4ED8").lstrip("#"),
                fallback_body_bg=str(b.get("fallback_body_bg") or "EBF3FF").lstrip("#"),
                fallback_title_text=str(b.get("fallback_title_text") or "FFFFFF").lstrip("#"),
            ))

    paras: List[CustomParaSpec] = []
    for p in (raw.get("paragraphs") or []):
        if isinstance(p, dict) and p.get("word_style") and (p.get("latex_env") or p.get("latex_cmd")):
            paras.append(CustomParaSpec(
                word_style=str(p["word_style"]).strip(),
                latex_env=str(p["latex_env"]).strip() if p.get("latex_env") else None,
                latex_cmd=str(p["latex_cmd"]).strip().lstrip("\\") if p.get("latex_cmd") else None,
            ))

    return CustomStyleSpec(
        name=name,
        latex_package=str(raw.get("latex_package") or "").strip(),
        template=str(raw.get("template") or "").strip(),
        source_path=path,
        boxes=boxes,
        paragraphs=paras,
    )


def discover_custom_styles(extra_dirs: Optional[List[str]] = None) -> Dict[str, CustomStyleSpec]:
    """Scan styles directories for *.yaml / *.yml custom style declarations."""
    found: Dict[str, CustomStyleSpec] = {}
    for d in _get_search_dirs(extra_dirs):
        if not os.path.isdir(d):
            continue
        for fname in sorted(os.listdir(d)):
            low = fname.lower()
            if not (low.endswith(".yaml") or low.endswith(".yml")):
                continue
            spec = _load_yaml_spec(os.path.join(d, fname))
            if spec and spec.name not in found:
                found[spec.name] = spec
    return found


def get_custom_style(name: str, extra_dirs: Optional[List[str]] = None) -> Optional[CustomStyleSpec]:
    """Look up a declared custom style by name (case-insensitive)."""
    if not name:
        return None
    return discover_custom_styles(extra_dirs).get(name.strip().lower())


def detect_custom_style_from_text(content: str, extra_dirs: Optional[List[str]] = None) -> Optional[str]:
    """Detect a custom YAML style in .tex content via package name or declared envs/cmds."""
    if not content:
        return None
    styles = discover_custom_styles(extra_dirs)
    for name, spec in styles.items():
        if spec.latex_package and re.search(rf"\\usepackage(?:\[[^\]]*\])?\{{{re.escape(spec.latex_package)}\}}", content):
            return name
    for name, spec in styles.items():
        for b in spec.boxes:
            if re.search(rf"\\begin\{{{re.escape(b.latex_env)}\}}", content):
                return name
        for p in spec.paragraphs:
            if p.latex_env and re.search(rf"\\begin\{{{re.escape(p.latex_env)}\}}", content):
                return name
            if p.latex_cmd and re.search(rf"\\{re.escape(p.latex_cmd)}\b", content):
                return name
    return None


def detect_custom_style_from_docx_xml(doc_xml: str, extra_dirs: Optional[List[str]] = None) -> Optional[str]:
    """Detect a custom YAML style inside word/document.xml by Word styleId references."""
    if not doc_xml:
        return None
    styles = discover_custom_styles(extra_dirs)
    for name, spec in styles.items():
        for b in spec.boxes:
            if f'w:val="{b.word_table_style}"' in doc_xml:
                return name
        for p in spec.paragraphs:
            if f'w:val="{p.word_style}"' in doc_xml:
                return name
    return None


# ---------------------------------------------------------------------------
# TeX -> Pandoc markers (preprocessing)
# ---------------------------------------------------------------------------

def preprocess_custom_style_tex(tex: str, spec: CustomStyleSpec, lang: str = "english") -> str:
    """Convert custom YAML box environments & paragraph commands/envs into Pandoc markers."""
    is_heb = (lang or "english").lower() in RTL_LANGUAGES

    # 1. Paragraph commands (\cmd{text})
    for pspec in spec.paragraphs:
        if not pspec.latex_cmd:
            continue
        cmd = pspec.latex_cmd
        out: List[str] = []
        i = 0
        pattern = re.compile(rf"\\{re.escape(cmd)}\b")
        while True:
            m = pattern.search(tex, i)
            if not m:
                out.append(tex[i:])
                break
            parsed = parse_latex_command_args(tex, m.end(), num_mandatory=1, allow_optional=True)
            if not parsed:
                out.append(tex[i:m.end()])
                i = m.end()
                continue
            _opt, args, after = parsed
            out.append(tex[i:m.start()])
            out.append(f"\n\n{MARKER_CPARA_CMD}_{pspec.word_style}X {args[0].strip()}\n\n")
            i = after
        tex = "".join(out)

    # 2. Paragraph environments (\begin{env}...\end{env})
    for pspec in spec.paragraphs:
        if not pspec.latex_env:
            continue
        env = pspec.latex_env
        tex = re.sub(
            rf"\\begin\{{{re.escape(env)}\}}([\s\S]*?)\\end\{{{re.escape(env)}\}}",
            lambda m, ws=pspec.word_style: f"\n\n{MARKER_CPARA_START}_{ws}X\n\n{m.group(1).strip()}\n\n{MARKER_CPARA_END}\n\n",
            tex,
        )

    # 3. 2-row box environments (\begin{env}[opt]{Title}...\end{env})
    if spec.boxes:
        box_map = {b.latex_env: b for b in spec.boxes}
        env_alt = "|".join(re.escape(b.latex_env) for b in spec.boxes)
        token_re = re.compile(rf"\\section(?:\[[^\]]*\])?\{{|\\begin\{{({env_alt})\}}")

        sec_num = 0
        counters = {b.latex_env: 0 for b in spec.boxes}
        out_parts: List[str] = []
        i = 0
        while i < len(tex):
            m = token_re.search(tex, i)
            if not m:
                out_parts.append(tex[i:])
                break
            if m.group(1) is None:
                sec_num += 1
                for b in spec.boxes:
                    if b.within_section:
                        counters[b.latex_env] = 0
                out_parts.append(tex[i:m.end()])
                i = m.end()
                continue

            env_name = m.group(1)
            bspec = box_map[env_name]
            num_args = 1 if bspec.has_title else 0
            parsed = parse_latex_command_args(tex, m.end(), num_mandatory=num_args, allow_optional=True)
            end_tag = f"\\end{{{env_name}}}"
            if not parsed:
                out_parts.append(tex[i:m.end()])
                i = m.end()
                continue
            _opt, args, after_args = parsed
            end_idx = tex.find(end_tag, after_args)
            if end_idx == -1:
                out_parts.append(tex[i:m.end()])
                i = m.end()
                continue

            raw_title = args[0].strip() if args else ""
            inner_body = tex[after_args:end_idx].strip()

            prefix = bspec.title_prefix_he if is_heb else bspec.title_prefix_en
            if bspec.numbered:
                counters[env_name] += 1
                num_str = f"{sec_num}.{counters[env_name]}" if (bspec.within_section and sec_num > 0) else str(counters[env_name])
                if prefix and raw_title:
                    full_title = f"{prefix} {num_str}: {raw_title}"
                elif prefix:
                    full_title = f"{prefix} {num_str}"
                else:
                    full_title = raw_title or num_str
            else:
                if prefix and raw_title:
                    full_title = f"{prefix}: {raw_title}"
                else:
                    full_title = raw_title or prefix or env_name

            out_parts.append(tex[i:m.start()])
            out_parts.append(
                f"\n\n{MARKER_CBOX_START}_{env_name}X\n\n"
                f"{full_title}\n\n"
                f"{MARKER_CBOX_BODY}\n\n"
                f"{inner_body}\n\n"
                f"{MARKER_CBOX_END}\n\n"
            )
            i = end_idx + len(end_tag)
        tex = "".join(out_parts)

    return tex


# ---------------------------------------------------------------------------
# DOCX XML postprocessing (uses template styles when present)
# ---------------------------------------------------------------------------

def _ensure_para_bidi(p_elem: etree._Element) -> None:
    ppr = p_elem.find(W("pPr"))
    if ppr is None:
        ppr = etree.Element(W("pPr"))
        p_elem.insert(0, ppr)
    if ppr.find(W("bidi")) is None:
        etree.SubElement(ppr, W("bidi"))


def _apply_para_style(p_elem: etree._Element, style_id: str, apply_rtl: bool) -> None:
    ppr = p_elem.find(W("pPr"))
    if ppr is None:
        ppr = etree.Element(W("pPr"))
        p_elem.insert(0, ppr)
    for tag in (W("pStyle"), W("jc"), W("numPr")):
        for old in ppr.findall(tag):
            ppr.remove(old)
    etree.SubElement(ppr, W("pStyle"), {W("val"): style_id})
    if apply_rtl and ppr.find(W("bidi")) is None:
        etree.SubElement(ppr, W("bidi"))


def _build_custom_box_table(bspec: CustomBoxSpec,
                            title_paras: List[etree._Element],
                            body_paras: List[etree._Element],
                            apply_rtl: bool,
                            use_table_style: bool) -> etree._Element:
    tbl = etree.Element(W("tbl"))
    tblPr = etree.SubElement(tbl, W("tblPr"))
    if use_table_style:
        etree.SubElement(tblPr, W("tblStyle"), {W("val"): bspec.word_table_style})
        etree.SubElement(tblPr, W("tblW"), {W("w"): "5000", W("type"): "pct"})
        etree.SubElement(tblPr, W("jc"), {W("val"): "center"})
        etree.SubElement(tblPr, W("tblLook"), {
            W("val"): "04A0",
            W("firstRow"): "1",
            W("lastRow"): "0",
            W("firstColumn"): "0",
            W("lastColumn"): "0",
            W("noHBand"): "1",
            W("noVBand"): "1",
        })
        if apply_rtl:
            tblPr.append(etree.Element(W("bidiVisual")))
    else:
        etree.SubElement(tblPr, W("jc"), {W("val"): "center"})
        etree.SubElement(tblPr, W("tblW"), {W("w"): "5000", W("type"): "pct"})
        bdrs = etree.SubElement(tblPr, W("tblBorders"))
        for side in ("top", "left", "bottom", "right", "insideH"):
            etree.SubElement(bdrs, W(side), {
                W("val"): "single", W("sz"): "6", W("space"): "0", W("color"): bspec.fallback_border
            })
        etree.SubElement(bdrs, W("insideV"), {W("val"): "none"})
        if apply_rtl:
            tblPr.append(etree.Element(W("bidiVisual")))

    # Row 1: Title
    tr1 = etree.SubElement(tbl, W("tr"))
    if use_table_style:
        etree.SubElement(etree.SubElement(tr1, W("trPr")), W("tblHeader"))
    tc1 = etree.SubElement(tr1, W("tc"))
    tcPr1 = etree.SubElement(tc1, W("tcPr"))
    etree.SubElement(tcPr1, W("tcW"), {W("w"): "5000", W("type"): "pct"})
    if not use_table_style:
        etree.SubElement(tcPr1, W("shd"), {W("val"): "clear", W("color"): "auto", W("fill"): bspec.fallback_title_bg})

    if title_paras:
        for tp in title_paras:
            if apply_rtl and tp.tag == W("p"):
                _ensure_para_bidi(tp)
            if not use_table_style:
                for r_el in tp.iter(W("r")):
                    rpr = r_el.find(W("rPr"))
                    if rpr is None:
                        rpr = etree.Element(W("rPr"))
                        r_el.insert(0, rpr)
                    etree.SubElement(rpr, W("b"))
                    etree.SubElement(rpr, W("bCs"))
                    etree.SubElement(rpr, W("color"), {W("val"): bspec.fallback_title_text})
            tc1.append(tp)
    else:
        etree.SubElement(tc1, W("p"))

    # Row 2: Body
    tr2 = etree.SubElement(tbl, W("tr"))
    tc2 = etree.SubElement(tr2, W("tc"))
    tcPr2 = etree.SubElement(tc2, W("tcPr"))
    etree.SubElement(tcPr2, W("tcW"), {W("w"): "5000", W("type"): "pct"})
    if not use_table_style:
        etree.SubElement(tcPr2, W("shd"), {W("val"): "clear", W("color"): "auto", W("fill"): bspec.fallback_body_bg})

    if body_paras:
        for bp in body_paras:
            if apply_rtl and bp.tag == W("p"):
                _ensure_para_bidi(bp)
            tc2.append(bp)
    else:
        etree.SubElement(tc2, W("p"))

    return tbl


def patch_custom_style_docx_xml(doc_xml: str,
                                spec: CustomStyleSpec,
                                apply_rtl: bool = False,
                                available_styles: Optional[Dict] = None) -> str:
    """Apply custom YAML Word Table Styles and Paragraph Styles to marked elements."""
    root = parse_xml(doc_xml)
    body = root.find(W("body"))
    if body is None:
        return doc_xml

    avail = available_styles or {}
    box_map = {b.latex_env: b for b in spec.boxes}

    new_children: List[etree._Element] = []
    in_box = False
    box_phase = "title"
    cur_box: Optional[CustomBoxSpec] = None
    cur_title: List[etree._Element] = []
    cur_body: List[etree._Element] = []
    active_para_style: Optional[str] = None

    for child in list(body):
        text = "".join((t.text or "") for t in child.iter(W("t")))

        # Inline paragraph command marker
        m_cmd = re.search(rf"{MARKER_CPARA_CMD}_([A-Za-z0-9_]+)X\s*", text)
        if m_cmd and not in_box:
            ws = m_cmd.group(1)
            for t_el in child.iter(W("t")):
                if t_el.text:
                    t_el.text = re.sub(rf"{MARKER_CPARA_CMD}_[A-Za-z0-9_]+X\s*", "", t_el.text)
            if ws in avail:
                _apply_para_style(child, ws, apply_rtl)
            new_children.append(child)
            continue

        # Environment paragraph block markers
        m_ps = re.search(rf"{MARKER_CPARA_START}_([A-Za-z0-9_]+)X", text)
        if m_ps and not in_box:
            active_para_style = m_ps.group(1)
            continue
        if active_para_style is not None:
            if MARKER_CPARA_END in text:
                active_para_style = None
                continue
            if child.tag == W("p") and active_para_style in avail:
                _apply_para_style(child, active_para_style, apply_rtl)
            new_children.append(child)
            continue

        # Box start / body / end
        m_bs = re.search(rf"{MARKER_CBOX_START}_([A-Za-z0-9_]+)X", text)
        if m_bs:
            cur_box = box_map.get(m_bs.group(1))
            if cur_box:
                in_box = True
                box_phase = "title"
                cur_title = []
                cur_body = []
                continue

        if in_box and cur_box is not None:
            if MARKER_CBOX_BODY in text:
                box_phase = "body"
                continue
            if MARKER_CBOX_END in text:
                in_box = False
                use_tbl_style = cur_box.word_table_style in avail
                tbl = _build_custom_box_table(cur_box, cur_title, cur_body, apply_rtl, use_tbl_style)
                new_children.append(tbl)
                cur_box = None
                continue
            if box_phase == "title":
                cur_title.append(child)
            else:
                cur_body.append(child)
            continue

        new_children.append(child)

    body.clear()
    for el in new_children:
        body.append(el)

    return serialize_xml(root).decode("utf-8")


# ---------------------------------------------------------------------------
# DOCX -> TeX reverse reconstruction
# ---------------------------------------------------------------------------

def _ensure_custom_package_preamble(tex: str, spec: CustomStyleSpec, lang: str) -> str:
    if not spec.latex_package or spec.latex_package in tex or r"\begin{document}" not in tex:
        return tex
    is_rtl = (lang or "english").lower() in RTL_LANGUAGES
    pkg_line = f"\\usepackage{{{spec.latex_package}}}"
    preamble, body = tex.split(r"\begin{document}", 1)
    hs_m = re.search(r"^[ \t]*\\usepackage(?:\[[^\]]*\])?\{hebrew_settings\}", preamble, re.MULTILINE)
    if hs_m and is_rtl:
        idx = hs_m.start()
        preamble = preamble[:idx] + pkg_line + "\n" + preamble[idx:]
    else:
        preamble = preamble.rstrip() + "\n" + pkg_line + "\n"
    return preamble + r"\begin{document}" + body


def _clean_box_title(raw_title: str, bspec: CustomBoxSpec) -> str:
    plain = re.sub(r"^\\textbf\{([\s\S]*)\}$", r"\1", raw_title.strip()).strip()
    plain = re.sub(r"\\textenglish\{([^}]*)\}", r"\1", plain).strip()
    for pref in (bspec.title_prefix_en, bspec.title_prefix_he):
        if not pref:
            continue
        m = re.match(rf"^{re.escape(pref)}(?:\s+[\d\.]+)?\s*:\s*(.*)$", plain, re.IGNORECASE)
        if m:
            return m.group(1).strip()
    return plain


def postprocess_custom_tex_from_docx(tex: str,
                                     spec: CustomStyleSpec,
                                     lang: str = "english",
                                     docx_meta: Optional[Dict] = None) -> str:
    """Reconstruct custom YAML LaTeX environments/commands from Pandoc DOCX->TeX output."""
    tex = _ensure_custom_package_preamble(tex, spec, lang)
    meta = docx_meta or {}

    style_to_box = {b.word_table_style: b for b in spec.boxes}
    tbl_styles: List[Tuple[Optional[str], str]] = meta.get("table_styles") or []

    # 1. Reconstruct 2-row box tables by Word tblStyleId (or title prefix fallback)
    def _strip_table_wrappers(block: str) -> Optional[List[str]]:
        body = re.sub(r"^\{\\def\\LTcaptype\{none\}[^\n]*\n?", "", block)
        body = re.sub(r"\}\s*$", "", body) if body.rstrip().endswith("}") and r"\end{longtable}" in body else body
        if r"\endlastfoot" in body:
            if r"\endfirsthead" in body:
                head_part = body.split(r"\endfirsthead", 1)[0]
            elif r"\endhead" in body:
                head_part = body.split(r"\endhead", 1)[0]
            else:
                head_part = ""
            tail_part = body.split(r"\endlastfoot", 1)[1]
            body = (head_part + "\n" + tail_part) if head_part.strip() else tail_part
        elif r"\endhead" in body:
            parts = body.split(r"\endhead", 1)
            head_part = parts[0].split(r"\endfirsthead", 1)[0] if r"\endfirsthead" in parts[0] else parts[0]
            body = head_part + "\n" + parts[1]
        body = re.sub(r"\\begin\{(?:longtable|tabular)\}(?:\[[^\]]*\])?\{[\s\S]*?@\s*\}\}", "", body)
        body = re.sub(r"\\begin\{(?:longtable|tabular)\}(?:\[[^\]]*\])?\{[^\n]*\}", "", body)
        body = re.sub(r"\\end\{(?:longtable|tabular)\}", "", body)
        body = re.sub(r"\\noalign\{\}", "", body)
        body = re.sub(r"\\(?:toprule|midrule|bottomrule|hline|endfoot|endlastfoot|strut)\b", "", body)
        body = re.sub(r"\\begin\{minipage\}\[[^\]]*\]\{\\linewidth\}(?:\\(?:raggedright|raggedleft|centering))?", "", body)
        body = re.sub(r"\\end\{minipage\}", "", body)
        rows = [r.strip() for r in re.split(r"\\tabularnewline|\\\\", body) if r.strip()]
        if len(rows) != 2 or "&" in rows[0] or "&" in rows[1]:
            return None
        return rows

    used_tbl_indices = set()

    def _find_matching_box(row0_tex: str) -> Optional[CustomBoxSpec]:
        plain_r0 = re.sub(r"\\(?:textbf|textenglish|texthebrew|L|R)\{([^{}]*)\}", r"\1", row0_tex)
        plain_r0 = re.sub(r"\s+", " ", plain_r0).strip()
        for idx, (sid, preview) in enumerate(tbl_styles):
            if idx in used_tbl_indices or sid not in style_to_box:
                continue
            if not preview or preview in plain_r0 or plain_r0 in preview:
                used_tbl_indices.add(idx)
                return style_to_box[sid]
        for bspec in spec.boxes:
            for pref in (bspec.title_prefix_en, bspec.title_prefix_he):
                if pref and re.match(rf"^{re.escape(pref)}(?:\s+[\d\.]+)?\s*:", plain_r0, re.IGNORECASE):
                    return bspec
        return None

    def _repl_tbl(m):
        block = m.group(0)
        rows = _strip_table_wrappers(block)
        if not rows:
            return block
        bspec = _find_matching_box(rows[0])
        if not bspec:
            return block
        body_tex = rows[1].strip()
        if bspec.has_title:
            title_clean = _clean_box_title(rows[0], bspec)
            return f"\n\\begin{{{bspec.latex_env}}}{{{title_clean}}}\n{body_tex}\n\\end{{{bspec.latex_env}}}\n"
        return f"\n\\begin{{{bspec.latex_env}}}\n{body_tex}\n\\end{{{bspec.latex_env}}}\n"

    tex = re.sub(
        r"(?:\{\\def\\LTcaptype\{none\}[^\n]*\n\s*)?\\begin\{(?:longtable|tabular)\}[\s\S]*?\\end\{(?:longtable|tabular)\}(?:\s*\})?",
        _repl_tbl,
        tex,
    )

    # 2. Reconstruct custom paragraph styles (from Pandoc custom-style div OR docx_meta custom_para_styles)
    para_map = {p.word_style: p for p in spec.paragraphs}
    custom_para_texts: Dict[str, str] = meta.get("custom_para_styles") or {}
    if custom_para_texts and r"\begin{document}" in tex:
        preamble, body = tex.split(r"\begin{document}", 1)
        out_lines = []
        for line in body.split("\n"):
            st = line.strip()
            plain = re.sub(r"\\[A-Za-z]+\{([^{}]*)\}", r"\1", st)
            plain = re.sub(r"\s+", " ", plain).strip()
            ws = custom_para_texts.get(plain)
            if ws and ws in para_map and st and not st.startswith("\\"):
                pspec = para_map[ws]
                if pspec.latex_cmd:
                    out_lines.append(f"\\{pspec.latex_cmd}{{{st}}}")
                    continue
                if pspec.latex_env:
                    out_lines.append(f"\\begin{{{pspec.latex_env}}}\n{st}\n\\end{{{pspec.latex_env}}}")
                    continue
            out_lines.append(line)
        tex = preamble + r"\begin{document}" + "\n".join(out_lines)

    return tex
