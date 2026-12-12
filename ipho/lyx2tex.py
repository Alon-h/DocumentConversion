"""
IPhO LyX -> LaTeX transformation cleanups (v1.1).

Cleans up LyX's native export of ipho_styling.module layouts:
- Ensures ipho_olympiad_style loads BEFORE hebrew_settings
- Strips extraneous LyX bidi wrappers (\\L{}, \\R{}, \\textenglish{}, \\texthebrew{})
  leaking into numeric points / custom label arguments
- Normalizes LyX's \\iphomarkrow{pts}{criterion} -> canonical \\iphomarkitem{criterion}{pts}
"""

import re
from ..common.tex_utils import replace_latex_command


def clean_ipho_lyx_exported_tex(tex: str) -> str:
    """Post-process LaTeX exported from a LyX document with ipho_styling.module."""
    # Ensure ipho_olympiad_style is loaded in preamble (BEFORE hebrew_settings)
    if r"\usepackage{ipho_olympiad_style}" not in tex and r"\RequirePackage{ipho_olympiad_style}" not in tex:
        if r"\begin{document}" in tex:
            hs_m = re.search(r"^[ \t]*\\usepackage(?:\[[^\]]*\])?\{hebrew_settings\}", tex, re.MULTILINE)
            if hs_m:
                idx = hs_m.start()
                tex = tex[:idx] + "\\usepackage{ipho_olympiad_style}\n" + tex[idx:]
            else:
                tex = tex.replace(r"\begin{document}", "\\usepackage{ipho_olympiad_style}\n\\begin{document}", 1)

    # Clean LyX argument leaking around numeric points or labels
    def clean_args(m):
        cmd = m.group(1)
        arg1 = m.group(2) or ""
        arg2 = m.group(3) or ""
        arg1_clean = re.sub(r'\\(?:L|R|textenglish|texthebrew|en|he)\{([^}]+)\}', r'\1', arg1).strip()
        arg2_clean = re.sub(r'\\(?:L|R|textenglish|texthebrew|en|he)\{([^}]+)\}', r'\1', arg2).strip()
        opt = f"[{arg1_clean}]" if arg1_clean else ""
        return f"\\{cmd}{opt}{{{arg2_clean}}}"

    tex = re.sub(r'\\(iphoqbox|begin\{iphoqblock\})(?:\[(.*?)\])?\{([^{}]*)\}', clean_args, tex)

    # Normalize LyX's \iphomarkrow{pts}{criterion} -> canonical \iphomarkitem{criterion}{pts}
    def _norm_markrow(_opt, args):
        pts = re.sub(r'\\(?:L|R|textenglish|texthebrew|en|he)\{([^}]+)\}', r'\1', args[0]).strip()
        crit = args[1].strip()
        return f"\\iphomarkitem{{{crit}}}{{{pts}}}"

    tex = replace_latex_command(tex, "iphomarkrow", _norm_markrow, num_mandatory=2)

    return tex
