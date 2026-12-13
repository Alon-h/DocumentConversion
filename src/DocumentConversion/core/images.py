"""
Image handling utilities for document conversion.

Provides functions to resolve LaTeX \\includegraphics paths, search for
image file candidates across supported extensions and media/figures folders,
and extract images from Word (.docx) files.
"""

import os
import re
import shutil
import zipfile
from typing import Optional, List

from ..config import IMAGE_EXTENSIONS


def find_image_candidate(base_dir: str, img_name: str) -> Optional[str]:
    """Search for an image file by name, trying known image extensions and subfolders.

    Searches base_dir directly and media/, images/, figures/ subdirectories.
    """
    if not base_dir or not os.path.isdir(base_dir):
        return None

    base_name = os.path.basename(img_name)
    names_to_try = [img_name]
    if base_name and base_name != img_name:
        names_to_try.append(base_name)

    for name in names_to_try:
        # 1. Direct check in base_dir
        candidate = os.path.join(base_dir, name)
        if os.path.isfile(candidate):
            return candidate

        # 2. Try extensions in base_dir
        for ext in IMAGE_EXTENSIONS:
            candidate_with_ext = os.path.join(base_dir, name + ext)
            if os.path.isfile(candidate_with_ext):
                return candidate_with_ext

        # 3. Check media/, images/, figures/ subdirectories
        for subdir in ("media", "images", "figures"):
            sub_dir = os.path.join(base_dir, subdir)
            if os.path.isdir(sub_dir):
                cand_sub = os.path.join(sub_dir, name)
                if os.path.isfile(cand_sub):
                    return cand_sub
                for ext in IMAGE_EXTENSIONS:
                    cand_sub_ext = os.path.join(sub_dir, name + ext)
                    if os.path.isfile(cand_sub_ext):
                        return cand_sub_ext

    return None


def resolve_image_paths(tex: str, tex_dir: str, *, prefer_relative: bool = False,
                        extra_search_dirs: Optional[List[str]] = None) -> str:
    r"""Resolve \includegraphics paths, preferring local copies over stale absolute paths.

    Args:
        tex: LaTeX source string.
        tex_dir: Directory containing the .tex file.
        prefer_relative: If True (recommended for lyx2tex / standalone .tex), emit
            portable relative forward-slash paths whenever the file is inside tex_dir.
            If False (recommended for Pandoc), emit absolute forward-slash paths.
        extra_search_dirs: Optional additional directories to search for images.
    """
    abs_tex_dir = os.path.abspath(tex_dir) if tex_dir else ""
    search_dirs = [abs_tex_dir] if abs_tex_dir else []
    if extra_search_dirs:
        for d in extra_search_dirs:
            if d and os.path.isdir(d) and os.path.abspath(d) not in search_dirs:
                search_dirs.append(os.path.abspath(d))
    if abs_tex_dir:
        parent_dir = os.path.dirname(abs_tex_dir)
        if parent_dir and os.path.isdir(parent_dir) and parent_dir not in search_dirs:
            search_dirs.append(parent_dir)

    def _format_path(found_path: str) -> str:
        abs_found = os.path.abspath(found_path)
        # Handle misnamed PDF files with .png/.jpg extensions (XeLaTeX rejects %PDF- under .png!)
        ext_low = os.path.splitext(abs_found)[1].lower()
        if prefer_relative and ext_low in (".png", ".jpg", ".jpeg"):
            try:
                with open(abs_found, "rb") as f:
                    magic = f.read(5)
                if magic == b"%PDF-":
                    pdf_sibling = os.path.splitext(abs_found)[0] + ".pdf"
                    if not os.path.exists(pdf_sibling):
                        shutil.copy2(abs_found, pdf_sibling)
                    abs_found = pdf_sibling
            except OSError:
                pass
        if prefer_relative and abs_tex_dir:
            try:
                rel = os.path.relpath(abs_found, abs_tex_dir)
                if not rel.startswith(".."):
                    return rel.replace("\\", "/")
            except ValueError:
                pass
        return abs_found.replace("\\", "/")

    def resolve(m):
        opts = m.group(1) or ""
        raw_img = m.group(2)
        img = re.sub(r'\\(?:string"|textquotedbl(?:\{\})?|string\b)', '', raw_img)
        img = img.replace('"', '').replace("'", "").strip()

        base_name = os.path.basename(img)

        # 1. Local search priority (handles stale OneDrive/absolute paths when local copies exist)
        found = None
        for sdir in search_dirs:
            found = find_image_candidate(sdir, img)
            if not found and base_name and base_name != img:
                found = find_image_candidate(sdir, base_name)
            if found:
                break

        if found:
            return f"\\includegraphics{opts}{{{_format_path(found)}}}"

        # 2. Direct absolute check if it exists on filesystem
        try:
            if os.path.isabs(img) and os.path.isfile(img):
                return f"\\includegraphics{opts}{{{_format_path(img)}}}"
        except OSError:
            pass

        # 3. Absolute without extension
        if os.path.isabs(img):
            for ext in IMAGE_EXTENSIONS:
                try:
                    candidate = img + ext
                    if os.path.isfile(candidate):
                        return f"\\includegraphics{opts}{{{_format_path(candidate)}}}"
                except OSError:
                    pass

        print(f"  Warning: image not found: '{img}'")
        clean_img = img.replace("\\", "/")
        return f"\\includegraphics{opts}{{{clean_img}}}"

    return re.sub(
        r"\\includegraphics(\[[^\]]*\])?\{([^{}]*(?:\{[^{}]*\}[^{}]*)*)\}",
        resolve,
        tex,
    )


def extract_docx_images(docx_path: str, output_dir: str) -> List[str]:
    """Extract all embedded images from a .docx file into output_dir."""
    extracted_files = []
    os.makedirs(output_dir, exist_ok=True)

    with zipfile.ZipFile(docx_path, "r") as zin:
        for item in zin.namelist():
            if item.startswith("word/media/"):
                filename = os.path.basename(item)
                if not filename:
                    continue
                dest = os.path.join(output_dir, filename)
                with open(dest, "wb") as f:
                    f.write(zin.read(item))
                extracted_files.append(dest)

    return extracted_files
