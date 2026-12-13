"""
Cross-reference and numbering resolution for LaTeX → Word conversion.

Processes all \\label, \\ref, \\eqref, \\caption, etc. commands and injects
marker tokens into the TeX source. These markers are later resolved in the
DOCX post-processing step into proper Word fields (SEQ, REF, PAGEREF).
"""

import re

from ..config import EQMARKER, CAPMARKER, LBLMARKER, REFMARKER, PAGEREFMARKER, UNNUMMARKER
from .tex_utils import replace_latex_command


def resolve_numbering(tex, apply_rtl):
    """Universally process all labels, cross-references, and captions.

    This function:
    1. Maps all \\label{} → safe Word bookmark names (BKMK_...)
    2. Processes tables: injects CAPMARKER tokens into captions
    3. Processes figures: unpacks subfloats, injects CAPMARKER tokens
    4. Processes equations: injects EQMARKER tokens before equation environments
    5. Processes remaining labels: injects LBLMARKER tokens at section labels
    6. Resolves all \\ref variants → REFMARKER/PAGEREFMARKER tokens
    7. Marks unnumbered \\section*{} with UNNUMMARKERX

    Args:
        tex: The LaTeX source string (should already be flattened).
        apply_rtl: If True, use Hebrew prefixes for cross-reference types.

    Returns:
        Modified LaTeX string with marker tokens injected.
    """
    label_map = {}
    unlabeled_counter = [0]

    # 1. Map all labels to safe Word bookmark names
    for m in re.finditer(r'\\label\{([^}]+)\}', tex):
        label = m.group(1)
        if label not in label_map:
            label_map[label] = "BKMK_" + re.sub(r'[^A-Za-z0-9_]', '_', label)

    def get_bkmk_for_body(body):
        lbl_m = re.search(r'\\label\{([^}]+)\}', body)
        if lbl_m:
            return label_map[lbl_m.group(1)], lbl_m.group(0)
        unlabeled_counter[0] += 1
        return f"UNLBL_{unlabeled_counter[0]}", None

    # 2. Process Tables
    def process_table(m):
        body = m.group(0)
        bkmk, lbl_str = get_bkmk_for_body(body)
        if lbl_str:
            body = body.replace(lbl_str, '')
        marker = f"{CAPMARKER}Table{bkmk}X "
        body = re.sub(r'\\caption\s*\{', f'\\\\caption{{{marker}', body, count=1)
        return body

    tex = re.sub(r'\\begin\{table\*?\}.*?\\end\{table\*?\}', process_table, tex, flags=re.DOTALL)

    # 3. Process Figures (includes subfloat unpacker and grid spacing fixes)
    def process_fig(m):
        fig_body = m.group(0)

        def unpack_subfloats(text):
            out = []
            i = 0
            while i < len(text):
                sm = re.search(r'\\subfloat(?:\[([^\]]*)\])?\s*\{', text[i:])
                if not sm:
                    out.append(text[i:])
                    break
                out.append(text[i: i + sm.start()])
                caption = sm.group(1)
                brace_start = i + sm.end() - 1
                depth = 0
                j = brace_start
                while j < len(text):
                    if text[j] == '{':
                        depth += 1
                    elif text[j] == '}':
                        depth -= 1
                    j += 1
                    if depth == 0:
                        break
                content = text[brace_start + 1: j - 1]
                out.append(f'{content}\\textit{{({caption})}}' if caption else content)
                i = j
            return "".join(out)

        fig_body = unpack_subfloats(fig_body)
        fig_body = re.sub(r'\\begin\{(subfigure|minipage)\}(?:\[[^\]]*\])?\{[^\}]+\}', '', fig_body)
        fig_body = re.sub(r'\\end\{(subfigure|minipage)\}', '', fig_body)
        fig_body = re.sub(r'\\begin\{centering\}', '', fig_body)
        fig_body = re.sub(r'\\par\s*\\end\{centering\}', '\n\n', fig_body)
        fig_body = re.sub(r'\\end\{centering\}', '', fig_body)
        fig_body = re.sub(r'\\centering\b', '', fig_body)
        fig_body = re.sub(r'\\par\b', '\n\n', fig_body)

        # Snap side-by-side images together on the same line to avoid unwanted line breaks
        # Note: use [ \t]+ instead of \s+ so that paragraph breaks (\n\n) between rows of image grids are preserved
        fig_body = re.sub(r'(\w+\]?\{[^\}]+\})[ \t]+(\\includegraphics)', r'\1\2', fig_body)
        fig_body = re.sub(r'(\w+\]?\{[^\}]+\})[ \t]+(\\begin\{tikzpicture\})', r'\1\2', fig_body)
        fig_body = re.sub(r'(\\end\{tikzpicture\})[ \t]+(\\includegraphics)', r'\1\2', fig_body)
        fig_body = re.sub(r'(\\end\{tikzpicture\})[ \t]+(\\begin\{tikzpicture\})', r'\1\2', fig_body)

        bkmk, lbl_str = get_bkmk_for_body(fig_body)
        if lbl_str:
            fig_body = fig_body.replace(lbl_str, '')
        marker = f"{CAPMARKER}Figure{bkmk}X "
        fig_body = re.sub(r'\\caption\s*\{', f'\\\\caption{{{marker}', fig_body, count=1)
        return fig_body

    tex = re.sub(r'\\begin\{figure\*?\}.*?\\end\{figure\*?\}', process_fig, tex, flags=re.DOTALL)

    # 4. Process Equations
    eq_counter = [0]
    ENV_NAMES = r'equation|align|eqnarray|gather|multline'

    def process_eq(m):
        env = m.group(1)
        if m.group(2):
            return m.group(0)  # Starred = unnumbered, skip
        body = m.group(3)
        bkmk, lbl_str = get_bkmk_for_body(body)
        if lbl_str:
            body = body.replace(lbl_str, '')
        eq_counter[0] += 1
        marker = f"\n\n{EQMARKER}{eq_counter[0]}BKMK{bkmk}X\n\n"
        return f"{marker}\\begin{{{env}}}{body}\\end{{{env}}}"

    tex = re.sub(
        r'\\begin\{(' + ENV_NAMES + r')\}(\*?)(.*?)\\end\{\1\2\}',
        process_eq, tex, flags=re.DOTALL
    )

    # 5. Process remaining labels (sections, chapters, etc.)
    # First attach \label{...} that immediately follows a sectioning command INSIDE the
    # heading argument so Pandoc places the bookmark on the Heading paragraph itself
    # (not the following FirstParagraph), enabling dynamic Word REF \n section numbers!
    def _pull_section_label_inside(source_tex: str) -> str:
        from .tex_utils import parse_latex_command_args
        sec_pat = re.compile(r"\\(part|chapter|section|subsection|subsubsection)(\*?)(?![A-Za-z@])")
        out = []
        i = 0
        n = len(source_tex)
        while i < n:
            m = sec_pat.search(source_tex, i)
            if not m:
                out.append(source_tex[i:])
                break
            parsed = parse_latex_command_args(source_tex, m.end(), num_mandatory=1, allow_optional=True)
            if not parsed:
                out.append(source_tex[i:m.end()])
                i = m.end()
                continue
            opt, args, after_sec = parsed
            lbl_m = re.match(r"(\s*)\\label\{([^}]+)\}", source_tex[after_sec:])
            if lbl_m and lbl_m.group(2) in label_map:
                bkmk = label_map[lbl_m.group(2)]
                opt_str = f"[{opt}]" if opt is not None else ""
                out.append(source_tex[i:m.start()])
                out.append(f"\\{m.group(1)}{m.group(2)}{opt_str}{{{args[0]} {LBLMARKER}{bkmk}X}}")
                i = after_sec + lbl_m.end()
                continue
            out.append(source_tex[i:after_sec])
            i = after_sec
        return "".join(out)

    tex = _pull_section_label_inside(tex)

    def process_rem_label(m):
        bkmk = label_map.get(m.group(1))
        return f" {LBLMARKER}{bkmk}X " if bkmk else ""

    tex = re.sub(r'\\label\{([^}]+)\}', process_rem_label, tex)

    # 6. Process all cross-references uniformly
    def process_ref(m):
        cmd = m.group(1)
        raw_labels = m.group(2).split(',')

        is_page_ref = cmd in ["pageref", "vpageref"]

        # SMART GUESSER: Handles LyX's invisible prefixes
        def resolve_label(lbl, command):
            if lbl in label_map:
                return lbl

            prefixes = []
            if command == "eqref":
                prefixes = ["eq:"]
            elif command == "figref":
                prefixes = ["fig:"]
            elif command == "tabref":
                prefixes = ["tab:"]
            elif command in ["secref", "subsecref", "chapref"]:
                prefixes = ["sec:", "subsec:", "chap:"]
            elif command == "thmref":
                prefixes = ["thm:"]
            elif command == "lemref":
                prefixes = ["lem:"]

            for pfx in prefixes:
                if (pfx + lbl) in label_map:
                    return pfx + lbl
            return None

        markers = []
        for raw_lbl in raw_labels:
            lbl = raw_lbl.strip()
            resolved_lbl = resolve_label(lbl, cmd)

            if resolved_lbl:
                bkmk = label_map[resolved_lbl]
                if is_page_ref:
                    markers.append(f"{PAGEREFMARKER}{bkmk}X")
                else:
                    markers.append(f"{REFMARKER}{bkmk}X")
            else:
                markers.append(f"[{lbl}]")

        joined_markers = ", ".join(markers)

        prefixes_dict = {
            "figref": ("Figure ", "איור "),
            "tabref": ("Table ", "טבלה "),
            "secref": ("Section ", "סעיף "),
            "subsecref": ("Subsection ", "תת-סעיף "),
            "chapref": ("Chapter ", "פרק "),
            "thmref": ("Theorem ", "משפט "),
            "lemref": ("Lemma ", "למה "),
            "Cref": ("Section ", "סעיף ")
        }

        if cmd == "eqref":
            return f"({joined_markers})"
        elif cmd == "vpageref":
            page_text = " בעמוד " if apply_rtl else " on page "
            return f"{page_text}{joined_markers}"
        elif cmd in prefixes_dict:
            prefix = prefixes_dict[cmd][1] if apply_rtl else prefixes_dict[cmd][0]
            return f"{prefix}{joined_markers}"
        elif cmd == "vref":
            page_text = " בעמוד " if apply_rtl else " on page "
            page_markers = joined_markers.replace(REFMARKER, PAGEREFMARKER)
            return f"{joined_markers}{page_text}{page_markers}"

        return joined_markers

    tex = re.sub(
        r'\\(ref|eqref|autoref|cref|Cref|figref|tabref|secref|subsecref|chapref|thmref|lemref|nameref|pageref|vpageref|vref)\{([^}]+)\}',
        process_ref, tex)

    # 7. Mark unnumbered sections (explicitly starred OR level > secnumdepth)
    #    to strip Word's auto-numbering later (balanced-brace safe!)
    secnumdepth = 3
    for sm in re.finditer(r"\\setcounter\{secnumdepth\}\{\s*(-?\d+)\s*\}", tex):
        secnumdepth = int(sm.group(1))

    sec_levels = {
        "part": -1,
        "chapter": 0,
        "section": 1,
        "subsection": 2,
        "subsubsection": 3,
    }
    for base_cmd, lvl in sec_levels.items():
        for sec_cmd in (f"{base_cmd}*",) + ((base_cmd,) if lvl > secnumdepth else ()):
            tex = replace_latex_command(
                tex,
                sec_cmd,
                lambda _opt, args, cmd=sec_cmd: f"\\{cmd}{{{args[0]} {UNNUMMARKER}}}",
                num_mandatory=1,
            )

    return tex
