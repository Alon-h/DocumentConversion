"""
IPhO LaTeX -> LyX postprocessor (v1.1).

Converts ERT (raw LaTeX) insets produced by tex2lyx into native LyX layouts
defined in `ipho_styling.module`:
- \\iphoTitle -> Style IPhO_Title
- \\iphoPart -> Style IPhO_Part
- \\iphoqbox -> Style Question_Box
- \\begin{iphoqblock} -> Style Question_Block
- \\begin{iphoSolution} -> Style IPhO_Solution
- \\begin{iphomarkingscheme} -> Flex IPhO_Marking_Scheme (space, per LyX 2.4!)
  - \\iphomarksection -> Style Mark_Section
  - \\iphomarkitem / \\iphomarkrow -> Style Mark_Item
- Injects `\\begin_modules\\nipho_styling\\n\\end_modules` into the LyX header.
"""

import re
from .styles import (
    LYX_MODULE_NAME,
    LYX_STYLE_TITLE,
    LYX_STYLE_PART,
    LYX_STYLE_QBOX,
    LYX_STYLE_QBLOCK,
    LYX_STYLE_SOLUTION,
    LYX_INSET_MARKING,
    LYX_STYLE_MARK_ITEM,
    LYX_STYLE_MARK_SECTION,
)

ERT_BLOCK_START = r'\\begin_inset ERT\s+status\s+(?:open|collapsed)\s*\\begin_layout Plain Layout\s*'
ERT_BLOCK_END = r'\s*\\end_layout\s*\\end_inset'


def _ert_cmd(cmd: str) -> str:
    return ERT_BLOCK_START + r'(?:\\backslash\s*|\\)' + re.escape(cmd) + ERT_BLOCK_END


def _ert_char(ch: str) -> str:
    return ERT_BLOCK_START + re.escape(ch) + ERT_BLOCK_END


_OPEN_BRACE_ERT_RE = re.compile(r"\s*" + _ert_char("{"))
_CLOSE_BRACE_ERT_RE = re.compile(r"\s*" + _ert_char("}"))
_ANY_ERT_START_RE = re.compile(r"\\begin_inset\b")
_ANY_ERT_END_RE = re.compile(r"\\end_inset\b")


def _consume_lyx_ert_brace_group(text: str, pos: int):
    """Consume a LyX `{ ... }` group delimited by ERT(`{`) and matching ERT(`}`),
    respecting nested `\\begin_inset ... \\end_inset` (such as math Formula insets)
    and nested ERT `{`/`}` pairs.

    Returns (inner_content, next_pos) or None.
    """
    m_open = _OPEN_BRACE_ERT_RE.match(text, pos)
    if not m_open:
        return None
    i = m_open.end()
    content_start = i
    brace_depth = 1
    n = len(text)

    while i < n:
        # Check for nested ERT `{` or `}` at current position
        mo = _OPEN_BRACE_ERT_RE.match(text, i)
        if mo:
            brace_depth += 1
            i = mo.end()
            continue
        mc = _CLOSE_BRACE_ERT_RE.match(text, i)
        if mc:
            brace_depth -= 1
            if brace_depth == 0:
                return text[content_start:i].strip(), mc.end()
            i = mc.end()
            continue

        # Skip any other inset (\begin_inset Formula ... \end_inset, etc.) atomically
        if text.startswith("\\begin_inset", i):
            inset_depth = 1
            j = i + len("\\begin_inset")
            while j < n and inset_depth > 0:
                nb = text.find("\\begin_inset", j)
                ne = text.find("\\end_inset", j)
                if ne == -1:
                    j = n
                    break
                if nb != -1 and nb < ne:
                    inset_depth += 1
                    j = nb + len("\\begin_inset")
                else:
                    inset_depth -= 1
                    j = ne + len("\\end_inset")
            i = j
            continue

        i += 1
    return None


def _clean_lyx_marking_arg(s: str) -> str:
    """Clean stray layout tags or whitespace inside a marking scheme argument."""
    s = re.sub(r"\\begin_layout\s+Standard\s*", "", s)
    s = re.sub(r"\\end_layout\s*", "", s)
    return s.strip()


def _convert_marking_scheme_inner(inner: str) -> str:
    """Convert \\iphomarksection and \\iphomarkitem/\\iphomarkrow ERTs inside a marking scheme,
    handling nested Formula insets and guaranteeing every child inside Flex IPhO_Marking_Scheme
    lives inside a valid \\begin_layout ... \\end_layout block.
    """
    # Strip optional leading [title] immediately after \begin{iphomarkingscheme}
    inner = re.sub(r"^\s*(?:\\begin_layout\s+Standard\s*)?\[[^\[\]\n]*\]\s*", "", inner)
    inner = re.sub(
        r"^\s*(?:\\begin_layout\s+Standard\s*)?" + _ert_char("[") + r"[\s\S]*?" + _ert_char("]") + r"\s*",
        "",
        inner,
    )

    # Strip any stray leading/trailing layout wrappers around the whole block
    inner = re.sub(r"^\s*(?:\\end_layout\s*)+", "", inner)
    inner = re.sub(r"(?:\\begin_layout\s+Standard\s*)+\s*$", "", inner)

    def _make_mark_item(crit: str, pts: str) -> str:
        pts_clean = _clean_lyx_marking_arg(pts)
        # Strip \lang tags around numeric points
        pts_clean = re.sub(r"\\lang\s+\w+\s*", "", pts_clean).strip()
        crit_clean = _clean_lyx_marking_arg(crit)
        return (
            f"\\begin_layout {LYX_STYLE_MARK_ITEM}\n"
            f"\\begin_inset Argument 1\nstatus open\n\n"
            f"\\begin_layout Plain Layout\n{pts_clean}\n\\end_layout\n\n"
            f"\\end_inset\n"
            f"{crit_clean}\n"
            f"\\end_layout\n"
        )

    def _make_mark_sec(title: str) -> str:
        return f"\\begin_layout {LYX_STYLE_MARK_SECTION}\n{_clean_lyx_marking_arg(title)}\n\\end_layout\n"

    # 1. Single-ERT forms (never cross \end_layout / \end_inset boundaries!)
    _safe_arg = r"((?:(?!\\end_layout|\\end_inset)[^{}])*)"
    inner = re.sub(
        r'(?:\\begin_layout Standard\s*)?' +
        ERT_BLOCK_START + r'(?:\\backslash\s*|\\)iphomarksection\{' + _safe_arg + r'\}' + ERT_BLOCK_END +
        r'(?:\s*\\end_layout)?',
        lambda m: _make_mark_sec(m.group(1)),
        inner,
        flags=re.DOTALL,
    )
    inner = re.sub(
        r'(?:\\begin_layout Standard\s*)?' +
        ERT_BLOCK_START + r'(?:\\backslash\s*|\\)iphomarkitem\{' + _safe_arg + r'\}\{' + _safe_arg + r'\}' + ERT_BLOCK_END +
        r'(?:\s*\\end_layout)?',
        lambda m: _make_mark_item(m.group(1), m.group(2)),
        inner,
        flags=re.DOTALL,
    )

    # 2. Split-ERT forms with balanced inset/brace parsing (replaced in-place to keep mixed sections/items in order)
    cmd_re = re.compile(_ert_cmd("iphomarksection") + "|" + _ert_cmd("iphomarkitem") + "|" + _ert_cmd("iphomarkrow"))
    out_parts = []
    last_pos = 0
    i = 0
    n = len(inner)
    while i < n:
        m = cmd_re.search(inner, i)
        if not m:
            break
        cmd_txt = m.group(0)
        pos = m.end()
        rep = None
        end_pos = pos
        if "iphomarksection" in cmd_txt:
            g1 = _consume_lyx_ert_brace_group(inner, pos)
            if g1:
                rep = _make_mark_sec(g1[0])
                end_pos = g1[1]
        elif "iphomarkitem" in cmd_txt:
            g1 = _consume_lyx_ert_brace_group(inner, pos)
            if g1:
                g2 = _consume_lyx_ert_brace_group(inner, g1[1])
                if g2:
                    rep = _make_mark_item(g1[0], g2[0])
                    end_pos = g2[1]
        elif "iphomarkrow" in cmd_txt:
            g1 = _consume_lyx_ert_brace_group(inner, pos)
            if g1:
                g2 = _consume_lyx_ert_brace_group(inner, g1[1])
                if g2:
                    rep = _make_mark_item(g2[0], g1[0])
                    end_pos = g2[1]

        if rep is not None:
            # Strip immediately wrapping Standard layout around this split-ERT sequence
            prefix = re.sub(r"\\begin_layout\s+Standard\s*$", "", inner[last_pos:m.start()])
            m_end_l = re.match(r"\s*\\end_layout\b[ \t]*\r?\n?", inner[end_pos:])
            if m_end_l:
                end_pos += m_end_l.end()
            out_parts.append(prefix)
            out_parts.append(rep)
            last_pos = end_pos
            i = end_pos
        else:
            i = m.end()

    out_parts.append(inner[last_pos:])
    result = "".join(out_parts)

    # Clean up empty Standard layouts & stray edge layout tags
    result = re.sub(r"\\begin_layout\s+Standard\s*\\end_layout\s*", "", result)
    result = re.sub(r"^\s*(?:\\end_layout\s*)+", "", result)
    result = re.sub(r"(?:\\begin_layout\s+Standard\s*)+\s*$", "", result)
    result = result.strip()

    # Fallback: wrap remaining plain text in a valid layout so LyX never fails parsing
    if result and not result.startswith("\\begin_layout"):
        return f"\\begin_layout Plain Layout\n{result}\n\\end_layout"
    return result


def postprocess_ipho_lyx(lyx_content: str) -> str:
    """Post-process a .lyx file to use native IPhO v1.1 module layouts instead of ERT."""
    # 1. Inject module in LyX 2.4 \begin_modules ... \end_modules format (NOT \use_module!)
    lyx_content = re.sub(r"^\\use_module\s+ipho_styling\s*\r?\n?", "", lyx_content, flags=re.MULTILINE)
    if f"\n{LYX_MODULE_NAME}\n" not in lyx_content:
        if r"\begin_modules" in lyx_content:
            mod_m = re.search(r"\\begin_modules([\s\S]*?)\\end_modules", lyx_content)
            if mod_m and LYX_MODULE_NAME not in mod_m.group(1):
                lyx_content = lyx_content.replace(r"\end_modules", f"{LYX_MODULE_NAME}\n\\end_modules", 1)
        elif "\\end_header" in lyx_content:
            lyx_content = lyx_content.replace(
                "\\end_header",
                f"\\begin_modules\n{LYX_MODULE_NAME}\n\\end_modules\n\\end_header",
                1,
            )

    # 2. \iphoTitle -> IPhO_Title
    p_title_split = re.compile(
        r'(?:\\begin_layout Standard\s*)?' +
        _ert_cmd('iphoTitle') + r'\s*' +
        _ert_char('{') + r'\s*(.*?)\s*' + _ert_char('}') +
        r'(?:\s*\\end_layout)?',
        re.DOTALL,
    )
    lyx_content = p_title_split.sub(
        lambda m: f"\\begin_layout {LYX_STYLE_TITLE}\n{m.group(1).strip()}\n\\end_layout",
        lyx_content,
    )
    pattern_title_ert = re.compile(
        r'(?:\\begin_layout Standard\s*)?' +
        ERT_BLOCK_START + r'(?:\\backslash\s*|\\)iphoTitle(?:\[(.*?)\])?\{([^{}]*)\}' + ERT_BLOCK_END +
        r'(?:\s*\\end_layout)?',
        re.DOTALL,
    )
    lyx_content = pattern_title_ert.sub(
        lambda m: f"\\begin_layout {LYX_STYLE_TITLE}\n{m.group(2).strip()}\n\\end_layout",
        lyx_content,
    )

    # 3. \iphoPart -> IPhO_Part
    p_part_split = re.compile(
        r'(?:\\begin_layout Standard\s*)?' +
        _ert_cmd('iphoPart') + r'\s*' +
        _ert_char('{') + r'\s*(.*?)\s*' + _ert_char('}') +
        r'(?:\s*\\end_layout)?',
        re.DOTALL,
    )
    lyx_content = p_part_split.sub(
        lambda m: f"\\begin_layout {LYX_STYLE_PART}\n{m.group(1).strip()}\n\\end_layout",
        lyx_content,
    )
    pattern_part_ert = re.compile(
        r'(?:\\begin_layout Standard\s*)?' +
        ERT_BLOCK_START + r'(?:\\backslash\s*|\\)iphoPart\{([^{}]*)\}' + ERT_BLOCK_END +
        r'(?:\s*\\end_layout)?',
        re.DOTALL,
    )
    lyx_content = pattern_part_ert.sub(
        lambda m: f"\\begin_layout {LYX_STYLE_PART}\n{m.group(1).strip()}\n\\end_layout",
        lyx_content,
    )

    # 4. \iphoqbox -> Question_Box
    def repl_qbox(opt, pts, body):
        opt = opt.strip() if opt else ""
        pts = pts.strip() if pts else ""
        body = body.strip() if body else ""
        arg1_block = (
            f"\\begin_inset Argument 1\nstatus open\n\n\\begin_layout Plain Layout\n{opt}\n\\end_layout\n\n\\end_inset\n"
            if opt else ""
        )
        arg2_block = (
            f"\\begin_inset Argument 2\nstatus open\n\n\\begin_layout Plain Layout\n{pts}\n\\end_layout\n\n\\end_inset\n"
        )
        return f"\\begin_layout {LYX_STYLE_QBOX}\n{arg1_block}{arg2_block}{body}\n\\end_layout"

    p_qbox_split = re.compile(
        r'(?:\\begin_layout Standard\s*)?' +
        _ert_cmd('iphoqbox') +
        r'(?:\s*' + _ert_char('[') + r'\s*(.*?)\s*' + _ert_char(']') + r')?' +
        r'\s*' + _ert_char('{') + r'\s*(.*?)\s*' + _ert_char('}') +
        r'\s*' + _ert_char('{') + r'\s*(.*?)\s*' + _ert_char('}') +
        r'(?:\s*\\end_layout)?',
        re.DOTALL,
    )
    lyx_content = p_qbox_split.sub(lambda m: repl_qbox(m.group(1), m.group(2), m.group(3)), lyx_content)

    pattern_qbox_ert = re.compile(
        r'(?:\\begin_layout Standard\s*)?' +
        ERT_BLOCK_START + r'(?:\\backslash\s*|\\)iphoqbox(?:\[(.*?)\])?\{([^{}]*)\}\{([^{}]*)\}' + ERT_BLOCK_END +
        r'(?:\s*\\end_layout)?',
        re.DOTALL,
    )
    lyx_content = pattern_qbox_ert.sub(lambda m: repl_qbox(m.group(1), m.group(2), m.group(3)), lyx_content)

    # 5. \begin{iphoqblock} -> Question_Block
    def repl_qblock(opt, pts, body):
        opt = opt.strip() if opt else ""
        pts = pts.strip() if pts else ""
        body = (body or "").strip()
        # Strip stray boundary layout tags left between ERT wrappers
        body = re.sub(r"^\s*(?:\\end_layout\s*)+", "", body)
        body = re.sub(r"(?:\s*\\begin_layout\s+Standard)+\s*$", "", body)
        body = body.strip()
        # Consecutive top-level Standard paragraphs inside Question_Block stay in the same environment layout
        # (use a callable replacement so \b in \begin_layout is never parsed as a backspace!)
        # Preserve Standard/Plain Layout inside Argument insets.
        lines_qb = body.splitlines()
        new_qb_lines = []
        in_arg_inset = False
        for ln in lines_qb:
            if re.match(r"\\begin_inset\s+Argument\b", ln.strip()):
                in_arg_inset = True
            elif ln.strip() == "\\end_inset" and in_arg_inset:
                in_arg_inset = False
            if not in_arg_inset and re.match(r"\\begin_layout\s+Standard\b", ln):
                ln = re.sub(r"\\begin_layout\s+Standard\b", lambda _: f"\\begin_layout {LYX_STYLE_QBLOCK}", ln)
            new_qb_lines.append(ln)
        body = "\n".join(new_qb_lines)

        # Wrap any Enumerate / Itemize paragraphs inside Question_Block in \begin_deeper ... \end_deeper
        # (LyX places \begin_deeper AFTER the parent paragraph's \end_layout, not inside it!)
        # Track inset_depth so inner inset layouts (e.g. Argument item:1) never trigger deeper/end_deeper!
        if re.search(r"\\begin_layout\s+(?:Enumerate|Itemize)\b", body):
            lines = body.splitlines()
            out_lines = []
            in_list = False
            inset_depth = 0
            for line in lines:
                s = line.strip()
                if s.startswith("\\begin_inset"):
                    inset_depth += 1
                elif s == "\\end_inset":
                    inset_depth = max(0, inset_depth - 1)
                if inset_depth == 0:
                    if re.match(r"\\begin_layout\s+(?:Enumerate|Itemize)\b", line):
                        if not in_list:
                            out_lines.append("\\begin_deeper")
                            in_list = True
                    elif re.match(r"\\begin_layout\s+", line) and in_list:
                        out_lines.append("\\end_deeper")
                        in_list = False
                out_lines.append(line)
            if in_list:
                last_nonempty = next((ln.strip() for ln in reversed(out_lines) if ln.strip()), "")
                if last_nonempty != "\\end_layout":
                    out_lines.append("\\end_layout")
                out_lines.append("\\end_deeper")
            body = "\n".join(out_lines)

        if body.startswith(f"\\begin_layout {LYX_STYLE_QBLOCK}"):
            body = body[len(f"\\begin_layout {LYX_STYLE_QBLOCK}"):].lstrip("\r\n")

        arg1_block = (
            f"\\begin_inset Argument 1\nstatus open\n\n\\begin_layout Plain Layout\n{opt}\n\\end_layout\n\n\\end_inset\n"
            if opt else ""
        )
        arg2_block = (
            f"\\begin_inset Argument 2\nstatus open\n\n\\begin_layout Plain Layout\n{pts}\n\\end_layout\n\n\\end_inset\n"
        )
        if body.endswith("\\end_deeper"):
            return f"\\begin_layout {LYX_STYLE_QBLOCK}\n{arg1_block}{arg2_block}{body}"
        if body.endswith("\\end_layout"):
            return f"\\begin_layout {LYX_STYLE_QBLOCK}\n{arg1_block}{arg2_block}{body}"
        return f"\\begin_layout {LYX_STYLE_QBLOCK}\n{arg1_block}{arg2_block}{body}\n\\end_layout"

    p_qblock_split = re.compile(
        r'(?:\\begin_layout Standard\s*)?' +
        _ert_cmd('begin{iphoqblock}') +
        r'(?:\s*' + _ert_char('[') + r'\s*(.*?)\s*' + _ert_char(']') + r')?' +
        r'\s*' + _ert_char('{') + r'\s*(.*?)\s*' + _ert_char('}') +
        r'(.*?)' +
        _ert_cmd('end{iphoqblock}') +
        r'(?:\s*\\end_layout)?',
        re.DOTALL,
    )
    lyx_content = p_qblock_split.sub(lambda m: repl_qblock(m.group(1), m.group(2), m.group(3)), lyx_content)

    pattern_qblock = re.compile(
        r'(?:\\begin_layout Standard\s*)?' +
        ERT_BLOCK_START + r'(?:\\backslash\s*|\\)begin\{iphoqblock\}(?:\[(.*?)\])?\{([^{}]*)\}' + ERT_BLOCK_END +
        r'(.*?)' +
        ERT_BLOCK_START + r'(?:\\backslash\s*|\\)end\{iphoqblock\}' + ERT_BLOCK_END +
        r'(?:\s*\\end_layout)?',
        re.DOTALL,
    )
    lyx_content = pattern_qblock.sub(lambda m: repl_qblock(m.group(1), m.group(2), m.group(3)), lyx_content)

    # 6. \begin{iphoSolution} -> IPhO_Solution
    pattern_solution = re.compile(
        r'(?:\\begin_layout Standard\s*)?' +
        ERT_BLOCK_START + r'(?:\\backslash\s*|\\)begin\{iphoSolution\}' + ERT_BLOCK_END +
        r'(.*?)' +
        ERT_BLOCK_START + r'(?:\\backslash\s*|\\)end\{iphoSolution\}' + ERT_BLOCK_END +
        r'(?:\s*\\end_layout)?',
        re.DOTALL,
    )
    lyx_content = pattern_solution.sub(
        lambda m: f"\\begin_layout {LYX_STYLE_SOLUTION}\n{m.group(1).strip()}\n\\end_layout",
        lyx_content,
    )

    # 7. \begin{iphomarkingscheme} -> Flex IPhO_Marking_Scheme (SPACE, not colon!)
    pattern_marking = re.compile(
        r'(?:\\begin_layout Standard\s*)?' +
        ERT_BLOCK_START + r'(?:\\backslash\s*|\\)begin\{iphomarkingscheme\}(?:\[[^\]]*\])?' + ERT_BLOCK_END +
        r'(.*?)' +
        ERT_BLOCK_START + r'(?:\\backslash\s*|\\)end\{iphomarkingscheme\}' + ERT_BLOCK_END +
        r'(?:\s*\\end_layout)?',
        re.DOTALL,
    )

    def _repl_marking(m):
        converted_inner = _convert_marking_scheme_inner(m.group(1))
        return (
            f"\\begin_layout Standard\n"
            f"\\begin_inset {LYX_INSET_MARKING}\n"
            f"status open\n\n"
            f"{converted_inner}\n"
            f"\\end_inset\n\n"
            f"\\end_layout"
        )

    lyx_content = pattern_marking.sub(_repl_marking, lyx_content)

    # Clean up empty standard layouts left behind
    lyx_content = re.sub(r'\\begin_layout Standard\s*\\end_layout\s*', '', lyx_content)

    return lyx_content
