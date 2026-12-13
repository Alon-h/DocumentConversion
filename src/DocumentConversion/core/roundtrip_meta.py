"""
Opt-in round-trip metadata sidecar stored inside DOCX (`docProps/custom.xml`).

When `--save-roundtrip-meta` is enabled during `.tex`/`.lyx`/`.md` -> `.docx`,
this module preserves LaTeX preamble details (custom macros, extra packages,
exact original `\\label{...}` keys, Olympiad header metadata, and `.bib` target)
inside standard OOXML custom properties. By default (`save_roundtrip_meta=False`),
NO extra metadata is written so converted `.docx` outputs remain minimal.
"""

import json
import os
import re
import zipfile
from typing import Dict, List, Optional

from lxml import etree

from ..config import RTL_LANGUAGES
from .tex_utils import extract_balanced_group


CUSTOM_PROPS_PART = "docProps/custom.xml"
CUSTOM_PROPS_CT = "application/vnd.openxmlformats-officedocument.custom-properties+xml"
CUSTOM_PROPS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
CUSTOM_PROPS_NS = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
FMTID_USER_DEFINED = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
PROP_NAME_META = "DocumentConversionMeta"

# Packages docx2tex emits on its own (skip duplicating these in extra_packages)
_STANDARD_AUTO_PACKAGES = {
    "amsmath", "amssymb", "amsfonts", "mathtools", "graphicx", "xcolor",
    "geometry", "hyperref", "ulem", "longtable", "booktabs", "array", "calc",
    "float", "subfig", "subcaption", "caption", "enumitem", "multirow",
    "tikz", "circuitikz", "pgfplots", "inputenc", "fontenc", "babel", "polyglossia",
    "hebrew_settings", "ipho_olympiad_style", "olympiad_review", "physics_macros",
    "russian_problems", "colortbl", "titlesec", "fancyhdr",
}


def extract_roundtrip_meta_from_tex(raw_tex: str,
                                    *,
                                    lang: str,
                                    style: str,
                                    header_meta: Optional[dict] = None) -> Dict[str, object]:
    """Extract lossless LaTeX round-trip metadata (labels, macros, extra packages, metadata)."""
    preamble = raw_tex.split(r"\begin{document}", 1)[0] if r"\begin{document}" in raw_tex else ""
    clean_preamble = re.sub(r"(?<!\\)%[^\n]*", "", preamble)

    # 1. Exact original \label{...} keys mapped from sanitized bookmark/label variants
    label_map: Dict[str, str] = {}
    bare_candidates: Dict[str, List[str]] = {}
    for m in re.finditer(r"\\label\s*\{([^}]+)\}", raw_tex):
        orig = m.group(1).strip()
        if not orig:
            continue
        sanitized = re.sub(r"[^A-Za-z0-9_]", "_", orig)
        colon_guess = orig.replace("-", "_")
        for key in (
            f"BKMK_{sanitized}",
            sanitized,
            sanitized.lower(),
            colon_guess,
        ):
            if key and key != orig:
                label_map.setdefault(key, orig)
        if ":" in orig:
            suffix = orig.split(":", 1)[1].strip()
            if suffix:
                slug = re.sub(r"[^A-Za-z0-9]+", "-", suffix).strip("-").lower()
                for bk in (suffix, slug, suffix.replace("-", "_")):
                    if bk and bk != orig:
                        bare_candidates.setdefault(bk, []).append(orig)
    for bk, origs in bare_candidates.items():
        if len(set(origs)) == 1:
            label_map.setdefault(bk, origs[0])

    # 2. Extra non-standard \usepackage declarations
    extra_packages: List[str] = []
    for pm in re.finditer(r"^[ \t]*(\\usepackage(?:\[[^\]]*\])?\{([^}]+)\})", clean_preamble, re.MULTILINE):
        full_stmt = pm.group(1).strip()
        pkg_names = [p.strip() for p in pm.group(2).split(",")]
        if all(p in _STANDARD_AUTO_PACKAGES for p in pkg_names):
            continue
        if full_stmt not in extra_packages:
            extra_packages.append(full_stmt)

    # 3. Custom preamble macro/operator/color definitions
    custom_macros: List[str] = []
    macro_re = re.compile(
        r"^[ \t]*(\\(?:(?:re|provide)?newcommand\*?|DeclareMathOperator\*?|definecolor)\b)",
        re.MULTILINE,
    )
    pos = 0
    while pos < len(clean_preamble):
        mm = macro_re.search(clean_preamble, pos)
        if not mm:
            break
        line_start = mm.start(1)
        # Collect balanced braces on this declaration
        j = mm.end(1)
        # Walk up to end of statement (consume any consecutive [...] or {...} groups on declaration)
        n = len(clean_preamble)
        while j < n:
            while j < n and clean_preamble[j] in " \t\r\n":
                j += 1
            if j < n and clean_preamble[j] == "[":
                end_br = clean_preamble.find("]", j)
                if end_br == -1:
                    break
                j = end_br + 1
            elif j < n and clean_preamble[j] == "{":
                grp = extract_balanced_group(clean_preamble, j, "{", "}")
                if not grp:
                    break
                j = grp[1]
            elif j < n and clean_preamble[j] == "\\" and j + 1 < n and clean_preamble[j + 1].isalpha():
                m_tok = re.match(r"\\[A-Za-z@]+\*?", clean_preamble[j:])
                j += len(m_tok.group(0))
            else:
                break
        stmt = " ".join(clean_preamble[line_start:j].splitlines()).strip()
        if stmt and "headrulewidth" not in stmt and "footrulewidth" not in stmt:
            if stmt not in custom_macros:
                custom_macros.append(stmt)
        pos = max(j, mm.end(1))

    # 4. Bibliography reference
    bib_ref = None
    bm = re.search(r"\\(?:bibliography|addbibresource)\s*\{([^}]+)\}", raw_tex)
    if bm:
        bib_ref = bm.group(1).strip()

    return {
        "version": "0.6.0",
        "lang": lang,
        "style": style,
        "header_meta": dict(header_meta or {}),
        "label_map": label_map,
        "extra_packages": extra_packages,
        "custom_macros": custom_macros,
        "bibliography": bib_ref,
    }


def write_roundtrip_meta_to_docx(docx_path: str, meta: dict) -> None:
    """Store `meta` JSON inside `docProps/custom.xml` in `docx_path` atomically."""
    payload = json.dumps(meta, ensure_ascii=False, separators=(",", ":"))
    tmp_path = docx_path + ".rtm.tmp.docx"
    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            names = zin.namelist()
            ct_root = etree.fromstring(zin.read("[Content_Types].xml"))
            ct_ns = ct_root.tag.split("}")[0].strip("{")
            if not any(ov.get("PartName") == f"/{CUSTOM_PROPS_PART}" for ov in ct_root.findall(f"{{{ct_ns}}}Override")):
                etree.SubElement(ct_root, f"{{{ct_ns}}}Override", {
                    "PartName": f"/{CUSTOM_PROPS_PART}",
                    "ContentType": CUSTOM_PROPS_CT,
                })
            ct_bytes = etree.tostring(ct_root, xml_declaration=True, encoding="utf-8", standalone=True)

            rels_root = etree.fromstring(zin.read("_rels/.rels"))
            rel_ns = rels_root.tag.split("}")[0].strip("{")
            if not any(r.get("Type") == CUSTOM_PROPS_REL for r in rels_root):
                existing_ids = {r.get("Id") for r in rels_root}
                idx = 1
                while f"rId{idx}" in existing_ids:
                    idx += 1
                etree.SubElement(rels_root, f"{{{rel_ns}}}Relationship", {
                    "Id": f"rId{idx}",
                    "Type": CUSTOM_PROPS_REL,
                    "Target": CUSTOM_PROPS_PART,
                })
            rels_bytes = etree.tostring(rels_root, xml_declaration=True, encoding="utf-8", standalone=True)

            if CUSTOM_PROPS_PART in names:
                croot = etree.fromstring(zin.read(CUSTOM_PROPS_PART))
                max_pid = 1
                for prop in list(croot):
                    try:
                        max_pid = max(max_pid, int(prop.get("pid") or 1))
                    except ValueError:
                        pass
                    if prop.get("name") == PROP_NAME_META:
                        croot.remove(prop)
                next_pid = max_pid + 1
            else:
                croot = etree.Element(
                    f"{{{CUSTOM_PROPS_NS}}}Properties",
                    nsmap={None: CUSTOM_PROPS_NS, "vt": VT_NS},
                )
                next_pid = 2

            prop_el = etree.SubElement(croot, f"{{{CUSTOM_PROPS_NS}}}property", {
                "fmtid": FMTID_USER_DEFINED,
                "pid": str(next_pid),
                "name": PROP_NAME_META,
            })
            lp = etree.SubElement(prop_el, f"{{{VT_NS}}}lpwstr")
            lp.text = payload
            custom_bytes = etree.tostring(croot, xml_declaration=True, encoding="utf-8", standalone=True)

            with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in names:
                    if item == "[Content_Types].xml":
                        zout.writestr(item, ct_bytes)
                    elif item == "_rels/.rels":
                        zout.writestr(item, rels_bytes)
                    elif item == CUSTOM_PROPS_PART:
                        continue
                    else:
                        zout.writestr(item, zin.read(item))
                zout.writestr(CUSTOM_PROPS_PART, custom_bytes)

        os.replace(tmp_path, docx_path)
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.unlink(tmp_path)
            except OSError:
                pass
        raise


def read_roundtrip_meta_from_docx(docx_path: str) -> Optional[Dict[str, object]]:
    """Read `DocumentConversionMeta` from `docProps/custom.xml` if present."""
    if not docx_path or not os.path.isfile(docx_path):
        return None
    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            if CUSTOM_PROPS_PART not in zin.namelist():
                return None
            croot = etree.fromstring(zin.read(CUSTOM_PROPS_PART))
        for prop in croot:
            if prop.get("name") == PROP_NAME_META:
                lp = prop.find(f"{{{VT_NS}}}lpwstr")
                if lp is not None and lp.text:
                    data = json.loads(lp.text)
                    if isinstance(data, dict):
                        return data
    except Exception:
        return None
    return None


def apply_roundtrip_meta_to_tex(tex: str, meta: Optional[Dict[str, object]], lang: str = "english") -> str:
    """Restore original labels, extra packages, custom macros, and metadata into reconstructed `.tex`."""
    if not meta or r"\begin{document}" not in tex:
        return tex

    # 1. Restore exact \label / \ref / \eqref / \pageref / \hyperref keys
    label_map: Dict[str, str] = meta.get("label_map") or {}
    if label_map:
        def _repl_key(m):
            cmd, key = m.group(1), m.group(2).strip()
            restored = label_map.get(key) or label_map.get(key.lower())
            if restored:
                return f"\\{cmd}{{{restored}}}"
            return m.group(0)

        def _repl_hyperref(m):
            key = m.group(1).strip()
            restored = label_map.get(key) or label_map.get(key.lower())
            if restored:
                return f"\\hyperref[{restored}]"
            return m.group(0)

        tex = re.sub(
            r"\\(label|ref|eqref|pageref|autoref)\{([^}]+)\}",
            _repl_key,
            tex,
        )
        tex = re.sub(
            r"\\hyperref\[([^\]]+)\]",
            _repl_hyperref,
            tex,
        )

    preamble, body = tex.split(r"\begin{document}", 1)
    is_rtl = (lang or "english").lower() in RTL_LANGUAGES

    # 2. Restore extra packages (before hebrew_settings if RTL!)
    extra_pkgs = [p for p in (meta.get("extra_packages") or []) if p and p not in preamble]
    extra_macros = [m for m in (meta.get("custom_macros") or []) if m and m not in preamble]

    # 3. Restore Olympiad header metadata if absent
    header_meta = meta.get("header_meta") or {}
    meta_lines: List[str] = []
    style = str(meta.get("style") or "")
    if style == "ipho":
        for k in ("qprefix", "qnumber", "examtype", "olympiadname", "languagever"):
            val = header_meta.get(k)
            if val and not re.search(rf"\\{k}\b", preamble):
                meta_lines.append(f"\\{k}{{{val}}}")
    elif style == "review":
        for k, cmd in (("org", "revieworg"), ("title", "reviewtitle"), ("subtitle", "reviewsubtitle")):
            val = header_meta.get(k)
            if val and not re.search(rf"\\{cmd}\b", preamble):
                meta_lines.append(f"\\{cmd}{{{val}}}")

    additions = extra_pkgs + extra_macros + meta_lines
    if additions:
        block = "\n".join(additions) + "\n"
        hs_m = re.search(r"^[ \t]*\\usepackage(?:\[[^\]]*\])?\{hebrew_settings\}", preamble, re.MULTILINE)
        if hs_m and is_rtl:
            idx = hs_m.start()
            preamble = preamble[:idx] + block + preamble[idx:]
        else:
            preamble = preamble.rstrip() + "\n" + block

    # 4. Restore bibliography command if absent from body
    bib_ref = meta.get("bibliography")
    if bib_ref and r"\bibliography{" not in body and r"\addbibresource{" not in preamble:
        if r"\end{document}" in body:
            body = body.replace(r"\end{document}", f"\\bibliography{{{bib_ref}}}\n\\end{{document}}", 1)

    return preamble + r"\begin{document}" + body
