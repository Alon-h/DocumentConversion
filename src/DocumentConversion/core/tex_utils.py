"""
LaTeX text manipulation utilities.

Functions for reading, parsing balanced-brace commands, math-only transformations,
flattening, macro expansion, preprocessing, and fixing LaTeX source.
"""

import os
import re
from typing import Callable, List, Optional, Tuple

from .templates import get_twips, extract_margins  # re-exported (single source of truth)
from .images import resolve_image_paths            # re-exported (single source of truth)


# ---------------------------------------------------------------------------
# File I/O
# ---------------------------------------------------------------------------

def read_file_robustly(filepath):
    """Read a file as UTF-8 (handling BOM), falling back to latin-1 if needed."""
    try:
        with open(filepath, 'r', encoding='utf-8-sig') as f:
            return f.read(), 'utf-8'
    except UnicodeDecodeError:
        with open(filepath, 'r', encoding='latin-1') as f:
            return f.read(), 'latin-1'


# ---------------------------------------------------------------------------
# Balanced-brace & bracket LaTeX parsing primitives
# ---------------------------------------------------------------------------

def _is_escaped(text: str, pos: int) -> bool:
    """Return True if the character at `pos` is preceded by an odd number of backslashes."""
    bs = 0
    i = pos - 1
    while i >= 0 and text[i] == "\\":
        bs += 1
        i -= 1
    return (bs % 2) == 1


def extract_balanced_group(text: str, open_pos: int, open_ch: str = "{", close_ch: str = "}") -> Optional[Tuple[str, int]]:
    """Extract content inside a balanced delimiter pair starting at `open_pos`.

    Args:
        text: Source string.
        open_pos: Index of the opening delimiter (`open_ch`).
        open_ch: Opening delimiter character ('{' or '[').
        close_ch: Closing delimiter character ('}' or ']').

    Returns:
        (inner_content, end_pos_exclusive) or None if unbalanced.
    """
    if open_pos >= len(text) or text[open_pos] != open_ch:
        return None
    depth = 1
    i = open_pos + 1
    n = len(text)
    while i < n and depth > 0:
        ch = text[i]
        if ch == open_ch and not _is_escaped(text, i):
            depth += 1
        elif ch == close_ch and not _is_escaped(text, i):
            depth -= 1
        i += 1
    if depth != 0:
        return None
    return text[open_pos + 1: i - 1], i


def parse_latex_command_args(text: str, pos_after_name: int, *,
                             num_mandatory: int = 1,
                             allow_optional: bool = False) -> Optional[Tuple[Optional[str], List[str], int]]:
    """Parse optional `[...]` and `num_mandatory` `{...}` arguments starting at `pos_after_name`.

    Returns:
        (optional_arg_or_None, list_of_mandatory_args, end_pos_exclusive) or None if parsing fails.
    """
    i = pos_after_name
    n = len(text)

    def skip_ws(idx: int) -> int:
        while idx < n and text[idx] in " \t\r\n":
            idx += 1
        return idx

    opt_arg: Optional[str] = None
    if allow_optional:
        j = skip_ws(i)
        if j < n and text[j] == "[":
            res = extract_balanced_group(text, j, "[", "]")
            if res is None:
                return None
            opt_arg, i = res

    mand_args: List[str] = []
    for _ in range(num_mandatory):
        j = skip_ws(i)
        if j >= n or text[j] != "{":
            return None
        res = extract_balanced_group(text, j, "{", "}")
        if res is None:
            return None
        arg_text, i = res
        mand_args.append(arg_text)

    return opt_arg, mand_args, i


def replace_latex_command(text: str,
                          cmd_name: str,
                          repl_fn: Callable[[Optional[str], List[str]], str],
                          *,
                          num_mandatory: int = 1,
                          allow_optional: bool = False) -> str:
    """Find every `\\cmd_name` (word boundary) and replace it using balanced-brace parsing."""
    pattern = re.compile(r"\\" + re.escape(cmd_name) + r"(?![A-Za-z@])")
    out: List[str] = []
    i = 0
    n = len(text)
    while i < n:
        m = pattern.search(text, i)
        if not m:
            out.append(text[i:])
            break
        # Ensure the backslash itself isn't escaped (\\cmd)
        if _is_escaped(text, m.start()):
            out.append(text[i: m.end()])
            i = m.end()
            continue

        parsed = parse_latex_command_args(
            text, m.end(), num_mandatory=num_mandatory, allow_optional=allow_optional
        )
        if parsed is None:
            out.append(text[i: m.end()])
            i = m.end()
            continue

        opt_arg, mand_args, end_pos = parsed
        out.append(text[i: m.start()])
        out.append(repl_fn(opt_arg, mand_args))
        i = end_pos

    return "".join(out)


# ---------------------------------------------------------------------------
# Math-mode tokenizer (transforms ONLY inside math spans, never plain text)
# ---------------------------------------------------------------------------

_MATH_ENV_NAMES = (
    r"equation\*?|align\*?|alignat\*?|flalign\*?|gather\*?|multline\*?|"
    r"eqnarray\*?|math|displaymath"
)

_MATH_TOKEN_RE = re.compile(
    r"(?P<comment>(?<!\\)%[^\n]*)"
    r"|(?P<env>\\begin\{(?P<envname>" + _MATH_ENV_NAMES + r")\}[\s\S]*?\\end\{(?P=envname)\})"
    r"|(?P<ddollar>(?<!\\)\$\$[\s\S]*?(?<!\\)\$\$)"
    r"|(?P<bracket>\\\[[\s\S]*?\\\])"
    r"|(?P<paren>\\\([\s\S]*?\\\))"
    r"|(?P<sdollar>(?<!\\)\$(?!\$)(?:\\.|[^$\\])*(?<!\\)\$)"
)


def transform_math_only(tex: str, transform_fn: Callable[[str], str]) -> str:
    """Apply `transform_fn` exclusively to math regions in `tex`, leaving prose and comments intact."""
    def _repl(m: re.Match) -> str:
        if m.group("comment") is not None:
            return m.group(0)
        return transform_fn(m.group(0))

    return _MATH_TOKEN_RE.sub(_repl, tex)


# ---------------------------------------------------------------------------
# Flattening (\input / \include inlining)
# ---------------------------------------------------------------------------

def flatten_latex(tex, base_dir, seen_files=None):
    r"""Recursively scan for \input{} and \include{} commands and inline their content."""
    if seen_files is None:
        seen_files = set()

    def repl(m):
        raw_path = m.group(1).strip()
        clean_path = re.sub(r'\\(?:string"|textquotedbl(?:\{\})?|string\b)', '', raw_path)
        clean_path = clean_path.replace('"', '').replace("'", "").strip()
        if not clean_path.endswith('.tex'):
            clean_path += '.tex'

        full_path = os.path.abspath(os.path.join(base_dir, clean_path))

        if full_path in seen_files:
            print(f"  Warning: Recursive input detected for '{clean_path}', skipping.")
            return ""

        if os.path.exists(full_path):
            seen_files.add(full_path)
            print(f"  [ Flattener ] Inlining: {clean_path}")
            sub_content, _ = read_file_robustly(full_path)
            sub_dir = os.path.dirname(full_path)
            return flatten_latex(sub_content, sub_dir, seen_files)
        else:
            print(f"  Warning: Could not find inputted file '{clean_path}'.")
            return m.group(0)

    return re.sub(r'\\(?:input|include)\{([^}]+)\}', repl, tex)


# ---------------------------------------------------------------------------
# LyX macro fixes
# ---------------------------------------------------------------------------

def fix_lyx_macros(tex):
    r"""Convert LyX's TeX-primitive macros to standard LaTeX and strip preamble noise.

    1. Strip \providecommand{\name}[N]{...} from the PREAMBLE ONLY (except our own
       \oiint / \cancelto / \iphomarkrow helpers if already injected).
    2. Convert \global\long\def\name#1#2 -> \newcommand{\name}[2] throughout the file.
    """
    split_token = r'\begin{document}'
    has_document = split_token in tex
    preamble, body = tex.split(split_token, 1) if has_document else (tex, '')

    # Step 1: Strip \providecommand wrappers from the preamble using brace-counting
    result = []
    i = 0
    while i < len(preamble):
        m = re.search(r"\\providecommand\{\\([a-zA-Z0-9@_]+)\}(?:\[[0-9]+\])?\{", preamble[i:])
        if not m:
            result.append(preamble[i:])
            break
        macro_name = m.group(1)
        brace_start = i + m.end() - 1
        grp = extract_balanced_group(preamble, brace_start, "{", "}")
        if grp is None:
            result.append(preamble[i:])
            break
        _, end_pos = grp
        # Preserve iphomarkrow / oiints / cancelto fallbacks
        if macro_name in ("iphomarkrow", "oiint", "cancelto"):
            result.append(preamble[i: end_pos])
        else:
            result.append(preamble[i: i + m.start()])
        i = end_pos
    preamble = "".join(result)

    # Step 2: Convert \global\long\def macros throughout the whole file.
    def repl(m):
        name = m.group(1)
        args = m.group(2)
        num_args = args.count('#')
        return (f"\\newcommand{{\\{name}}}[{num_args}]" if num_args > 0
                else f"\\newcommand{{\\{name}}}")

    full = preamble + (split_token if has_document else '') + body
    full = re.sub(r'\\global\\long\\def\\([a-zA-Z0-9@_]+)((?:#[0-9])*)', repl, full)
    return full


# ---------------------------------------------------------------------------
# LyX symbol replacements
# ---------------------------------------------------------------------------

def clean_path_quotes(tex):
    r"""Strip \string", \textquotedbl{}, and quotes from file path commands."""
    def clean_arg(m):
        cmd = m.group(1)
        arg = m.group(2)
        cleaned = re.sub(r'\\(?:string"|textquotedbl(?:\{\})?|string\b)', '', arg)
        cleaned = cleaned.replace('"', '').replace("'", "").strip()
        return f"{cmd}{{{cleaned}}}"

    tex = re.sub(r'(\\includegraphics(?:\[[^\]]*\])?)\{([^{}]*(?:\{[^{}]*\}[^{}]*)*)\}', clean_arg, tex)
    tex = re.sub(r'(\\(?:input|include|bibliography|addbibresource))\{([^{}]*(?:\{[^{}]*\}[^{}]*)*)\}', clean_arg, tex)
    return tex


def replace_lyx_symbols(tex):
    r"""Replace LyX-specific text-mode symbol commands with Unicode equivalents."""
    tex = clean_path_quotes(tex)

    replacements = [
        (r'\text{\ensuremath{\textdegree}}', '°'),
        (r'\text{\ensuremath{\textcelsius}}', '°C'),
        (r'\text{\ensuremath{\textmu}}', 'μ'),
        (r'\text{\ensuremath{\textpm}}', '±'),
        (r'\text{\ensuremath{\texttimes}}', '×'),
        (r'\text{\ensuremath{\textOmega}}', 'Ω'),
        (r'\textdegree', '°'),
        (r'\textcelsius', '°C'),
        (r'\textmu', 'μ'),
        (r'\textpm', '±'),
        (r'\texttimes', '×'),
        (r'\textOmega', 'Ω'),
        (r'\string"', r'\textquotedbl{}'),
        (r'\textquotedblplain{}', r'\textquotedbl{}'),
        (r'\textquotedblplain ', r'\textquotedbl{}'),
        (r'\textquotedblplain', r'\textquotedbl{}'),
    ]

    split_token = r'\begin{document}'
    has_document = split_token in tex
    if has_document:
        preamble, body = tex.split(split_token, 1)
    else:
        preamble, body = '', tex

    for cmd, uni in replacements:
        body = body.replace(cmd, uni)

    tex = preamble + (split_token if has_document else '') + body
    tex = re.sub(r'\[variant=[^\]]+]', '', tex)
    return tex


# ---------------------------------------------------------------------------
# Physics & Hebrew-shortcut macro expansion (for Pandoc / tex2docx)
# ---------------------------------------------------------------------------

# 0-argument math macros from physics_macros.sty & olympiad_review.sty
_PHYSICS_ZERO_ARG_MACROS = {
    "lra": r"\leftrightarrow",
    "rth": r"\mathbb{R}^3",
    "del": r"\partial",
    "dd": r"\mathrm{d}",
    "dual": r"\ast",
    "Disc": r"\operatorname{Disc}",
    "one": r"\mathbf{I}",
    "two": r"\mathbf{II}",
    "three": r"\mathbf{III}",
    "from": r"\leftarrow",
    "dbar": r"\mathchar'26\mkern-12mu d",
    "reals": r"\mathbb{R}",
    "zee": r"\mathbb{Z}",
    "grad": r"\nabla",
    "curl": r"\nabla \times",
    "div": r"\nabla \cdot",
    "division": r"\div",
    "union": r"\cup",
    "intersect": r"\cap",
    "subgr": r"\subseteq",
    "subr": r"\subseteq",
    "nsubgr": r"\trianglelefteq",
    "dunion": r"\sqcup",
    "incl": r"\iota",
    "sdprod": r"\rtimes",
    "gcf": r"\operatorname{gcf}",
    "lcm": r"\operatorname{lcm}",
    "tr": r"\operatorname{tr}",
    "im": r"\operatorname{im}",
    "id": r"\operatorname{id}",
    "ad": r"\operatorname{ad}",
    "Ad": r"\operatorname{Ad}",
    "diag": r"\operatorname{diag}",
    "adj": r"\operatorname{adj}",
    "sech": r"\operatorname{sech}",
    "sinc": r"\operatorname{sinc}",
    "sign": r"\operatorname{sign}",
    "Res": r"\operatorname{Res}",
    "de": r"\mathcal{D}",
    "op": r"\mathcal{O}",
    "Sun": r"\odot",
    "Earth": r"\oplus",
    "expec": r"\mathbb{E}",
    "prob": r"\mathbb{P}",
    "indic": r"\mathbf{1}",
    "var": r"\operatorname{var}",
    "std": r"\operatorname{std}",
    "erf": r"\operatorname{erf}",
    "Var": r"\operatorname{Var}",
    "cov": r"\operatorname{cov}",
    "argmax": r"\operatorname*{argmax}",
    "argmin": r"\operatorname*{argmin}",
    "eV": r"\text{eV}",
    "keV": r"\text{keV}",
    "MeV": r"\text{MeV}",
    "GeV": r"\text{GeV}",
    "TeV": r"\text{TeV}",
    "meV": r"\text{meV}",
    "mueV": r"\mu\text{eV}",
    "neV": r"\text{n}\text{eV}",
    "peV": r"\text{p}\text{eV}",
    "mytilde": r"\sim",
}


def expand_physics_macros(tex: str) -> str:
    """Expand physics_macros.sty & hebrew_settings.sty shortcuts into standard LaTeX
    before Pandoc conversion so MathML/OMML and formatting render cleanly.

    Only operates on the document body (leaves preamble intact).
    """
    split_token = r'\begin{document}'
    if split_token in tex:
        preamble, body = tex.split(split_token, 1)
    else:
        preamble, body = '', tex

    uses_physics = (
        "physics_macros" in preamble
        or "olympiad_review" in preamble
        or bool(re.search(r"\\(?:pdv|dv|unitv|vvec|incgr|wincgr|hincgr|twovec|braket|bigbraket|subpart|note|thought|highlight)\b", body))
    )

    # Inside math mode, strip \en{...} / \he{...} inside \text{} before prose expansion
    # (Pandoc MathML rejects \text{\textenglish{...}})
    def _clean_lang_in_math(m_str: str) -> str:
        m_str = replace_latex_command(m_str, "en", lambda _o, a: a[0], num_mandatory=1)
        m_str = replace_latex_command(m_str, "he", lambda _o, a: a[0], num_mandatory=1)
        m_str = replace_latex_command(m_str, "textenglish", lambda _o, a: a[0], num_mandatory=1)
        m_str = replace_latex_command(m_str, "texthebrew", lambda _o, a: a[0], num_mandatory=1)
        return m_str

    body = transform_math_only(body, _clean_lang_in_math)

    # Always expand \en{...} and \he{...} shortcuts from hebrew_settings.sty / olympiad_review.sty
    body = replace_latex_command(body, "en", lambda _o, a: f"\\textenglish{{{a[0]}}}", num_mandatory=1)
    body = replace_latex_command(body, "he", lambda _o, a: f"\\texthebrew{{{a[0]}}}", num_mandatory=1)

    if not uses_physics:
        return preamble + (split_token if split_token in tex else '') + body

    # 1. Editorial macros (text mode)
    body = replace_latex_command(body, "note", lambda _o, a: f"\\textcolor{{notered}}{{\\textbf{{({a[0]})}}}}", num_mandatory=1)
    body = replace_latex_command(body, "thought", lambda _o, a: f"\\textcolor{{thoughtblue}}{{\\textbf{{({a[0]})}}}}", num_mandatory=1)
    body = replace_latex_command(body, "highlight", lambda _o, a: f"\\textcolor{{notered}}{{{a[0]}}}", num_mandatory=1)

    # 2. Image helper macros
    body = replace_latex_command(
        body, "incgr", lambda _o, a: f"\n\n\\includegraphics[scale={a[0]}]{{{a[1]}}}\n\n", num_mandatory=2
    )
    body = replace_latex_command(
        body, "wincgr", lambda _o, a: f"\n\n\\includegraphics[width={a[0]}\\textwidth]{{{a[1]}}}\n\n", num_mandatory=2
    )
    body = replace_latex_command(
        body, "hincgr", lambda _o, a: f"\n\n\\includegraphics[height={a[0]}\\textheight]{{{a[1]}}}\n\n", num_mandatory=2
    )

    # 3. Custom subpart list -> enumerate
    body = re.sub(r"\\begin\{subpart\}", r"\\begin{enumerate}[(a)]", body)
    body = re.sub(r"\\end\{subpart\}", r"\\end{enumerate}", body)

    # 4. Expand math macros strictly inside math mode so prose commands (like \v accent in text) stay safe
    def _expand_math(m_str: str) -> str:
        # 2-arg macros
        m_str = replace_latex_command(m_str, "pdv", lambda _o, a: f"\\frac{{\\partial {a[0]}}}{{\\partial {a[1]}}}", num_mandatory=2)
        m_str = replace_latex_command(m_str, "dv", lambda _o, a: f"\\frac{{\\mathrm{{d}}{a[0]}}}{{\\mathrm{{d}}{a[1]}}}", num_mandatory=2)
        m_str = replace_latex_command(m_str, "twovec", lambda _o, a: f"\\begin{{pmatrix}} {a[0]} \\\\ {a[1]} \\end{{pmatrix}}", num_mandatory=2)
        m_str = replace_latex_command(m_str, "braket", lambda _o, a: f"\\langle {a[0]} \\mid {a[1]} \\rangle", num_mandatory=2)
        m_str = replace_latex_command(m_str, "bigbraket", lambda _o, a: f"\\left\\langle {a[0]} \\middle| {a[1]} \\right\\rangle", num_mandatory=2)
        # 1-arg macros
        m_str = replace_latex_command(m_str, "v", lambda _o, a: f"\\mathbf{{{a[0]}}}", num_mandatory=1)
        m_str = replace_latex_command(m_str, "unitv", lambda _o, a: f"\\hat{{\\mathbf{{{a[0]}}}}}", num_mandatory=1)
        m_str = replace_latex_command(m_str, "vvec", lambda _o, a: f"\\mathbf{{{a[0]}}}", num_mandatory=1)
        m_str = replace_latex_command(m_str, "myceil", lambda _o, a: f"\\left\\lceil {a[0]} \\right\\rceil", num_mandatory=1)
        m_str = replace_latex_command(m_str, "myfloor", lambda _o, a: f"\\left\\lfloor {a[0]} \\right\\rfloor", num_mandatory=1)
        m_str = replace_latex_command(m_str, "lie", lambda _o, a: f"\\mathfrak{{{a[0]}}}", num_mandatory=1)
        m_str = replace_latex_command(m_str, "xto", lambda _o, a: f"\\xrightarrow{{{a[0]}}}", num_mandatory=1)
        m_str = replace_latex_command(m_str, "ket", lambda _o, a: f"|{a[0]}\\rangle", num_mandatory=1)
        m_str = replace_latex_command(m_str, "bra", lambda _o, a: f"\\langle {a[0]}|", num_mandatory=1)
        m_str = replace_latex_command(m_str, "sl", lambda _o, a: f"\\not{{{a[0]}}}", num_mandatory=1)
        m_str = replace_latex_command(m_str, "cev", lambda _o, a: f"\\overleftarrow{{{a[0]}}}", num_mandatory=1)
        m_str = replace_latex_command(m_str, "mathbbm", lambda _o, a: f"\\mathbf{{{a[0]}}}", num_mandatory=1)

        # 0-arg macros (word-boundary safe)
        for name, repl in _PHYSICS_ZERO_ARG_MACROS.items():
            m_str = re.sub(r"\\" + re.escape(name) + r"(?![A-Za-z@])", lambda _, r=repl: r, m_str)
        return m_str

    body = transform_math_only(body, _expand_math)

    # Also expand energy units if used in text mode (\eV, \keV, \MeV, \GeV, \TeV)
    for unit_cmd, unit_txt in [("eV", "eV"), ("keV", "keV"), ("MeV", "MeV"), ("GeV", "GeV"), ("TeV", "TeV")]:
        body = re.sub(r"\\" + unit_cmd + r"(?![A-Za-z@])", unit_txt, body)

    return preamble + (split_token if split_token in tex else '') + body


# ---------------------------------------------------------------------------
# Math sanitization
# ---------------------------------------------------------------------------

def _unwrap_mathinner(tex):
    r"""Replace \mathinner{X} with X (pandoc doesn't support it)."""
    return replace_latex_command(tex, "mathinner", lambda _o, a: a[0], num_mandatory=1)


def sanitize_pandoc_unsupported_math(tex):
    r"""Sanitize LaTeX math commands that Pandoc does not natively support.

    Handles: \intop, \mathinner{}, \nicefrac, \cancelto, \bm -> \mathbf
    """
    tex = tex.replace(r"\intop", r"\int")
    tex = _unwrap_mathinner(tex)

    # \nicefrac{a}{b} -> \frac{a}{b} (balanced braces)
    tex = replace_latex_command(tex, "nicefrac", lambda _o, a: f"\\frac{{{a[0]}}}{{{a[1]}}}", num_mandatory=2)

    # \unit[val]{dim} from units package -> val\,dim (balanced)
    def _repl_unit(opt, args):
        if opt:
            return f"{opt}\\,\\mathrm{{{args[0]}}}"
        return f"\\mathrm{{{args[0]}}}"
    tex = replace_latex_command(tex, "unit", _repl_unit, num_mandatory=1, allow_optional=True)

    # Handle \cancelto{target}{expr} (balanced braces, recursive for nested)
    def _repl_cancelto(_opt, args):
        target = args[0].strip()
        expr = args[1].strip()
        if target == "0":
            return f" \\cancel{{{expr}}} "
        print(f"  Warning: Dropped \\cancelto with non-zero target '{target}' for expression '{expr}'.")
        return f" {expr} "

    for _ in range(5):
        if r"\cancelto" not in tex:
            break
        new_tex = replace_latex_command(tex, "cancelto", _repl_cancelto, num_mandatory=2)
        if new_tex == tex:
            break
        tex = new_tex

    cancelto_fallback = "\n\\providecommand{\\cancelto}[2]{\\cancel{#2}}\n"
    if r"\begin{document}" in tex and r"\providecommand{\cancelto}" not in tex:
        tex = tex.replace(r"\begin{document}", cancelto_fallback + r"\begin{document}", 1)

    return tex


def fix_latex(tex):
    """Fix non-standard LaTeX commands and ensure Pandoc compatibility."""
    tex = sanitize_pandoc_unsupported_math(tex)

    # Disable esint package in preamble to prevent xdvipdfmx fatal font errors (esint10)
    tex = re.sub(r'\\usepackage(?:\[[^\]]*\])?\{esint\}', r'% \\usepackage{esint}', tex)
    # Pandoc MathML doesn't support \oiint or \mkern — map \oiint -> \iint cleanly for Pandoc
    tex = re.sub(r'\\oiint(?![A-Za-z@])', r'\\iint', tex)

    # Fix LyX's broken hyperref/bidi export: \texorpdfstring{\textenglish}{}{Word} -> \textenglish{Word}
    tex = re.sub(
        r'\\texorpdfstring\{(\\text(?:english|hebrew|foreignlanguage\{[^}]+\}))\}\{\}\{([^}]+)\}',
        r'\1{\2}',
        tex,
    )
    # Simplify standard \texorpdfstring{TeX}{PDF} -> TeX (balanced braces)
    tex = replace_latex_command(tex, "texorpdfstring", lambda _o, a: a[0], num_mandatory=2)

    # Handle bare \color{...} commands
    tex = re.sub(r"\{\\color\{[^}]+\}", "{", tex)
    tex = re.sub(r"\\color\{[^}]+\}", "", tex)
    if "xcolor" not in tex and r"\begin{document}" in tex:
        tex = tex.replace(r"\begin{document}", "\\usepackage{xcolor}\n\\begin{document}", 1)
    return tex


# ---------------------------------------------------------------------------
# Color extraction
# ---------------------------------------------------------------------------

def extract_textcolor_spans(tex):
    r"""Replace \textcolor{COLOR}{TEXT} with plain TEXT, return (tex, spans).

    Uses balanced-brace parsing so nested formatting (\textbf{...}, etc.) is preserved.
    Also extracts custom \definecolor{name}{RGB/rgb/HTML}{...} definitions from preamble.
    """
    spans = []

    def _repl(_opt, args):
        color = args[0].strip().lower()
        inner = args[1]
        # Strip simple inner formatting commands when recording plain search text for Word XML matching
        plain_text = re.sub(r"\\(?:textbf|textit|emph|uline|underline|textenglish|texthebrew|en|he)\{([^{}]*)\}", r"\1", inner)
        spans.append((color, plain_text))
        return inner

    cleaned = replace_latex_command(tex, "textcolor", _repl, num_mandatory=2)
    return cleaned, spans


# ---------------------------------------------------------------------------
# Relative widths
# ---------------------------------------------------------------------------

def resolve_relative_widths(tex, text_width_pt):
    r"""Replace \textwidth / \linewidth / \columnwidth with exact point values."""
    def replace(m):
        factor = float(m.group(1)) if m.group(1) else 1.0
        return f"{factor * text_width_pt:.1f}pt"

    return re.sub(r'([0-9.]+)?\s*\\(?:textwidth|linewidth|columnwidth)\b', replace, tex)
