"""Text auto-fit: choose a point size that fits a box, without XML guessing.

Agents should never have to pick font sizes. This module estimates how much
space a list of paragraphs needs at a given point size (average glyph width
~0.52 em for the sans families we ship, line height ~1.28 em) and walks down
from a maximum until the text fits the box. When even the minimum overflows
we return the minimum and let the box clip rather than produce a 6pt slide.
"""

from __future__ import annotations



CHAR_W_EM = 0.52   # average glyph width as a fraction of the point size
LINE_H_EM = 1.28   # line height as a fraction of the point size


def _wrapped_lines(text: str, chars_per_line: int) -> int:
    if not text:
        return 1
    words, lines, cur = text.split(), 0, 0
    for w in words:
        add = len(w) + (1 if cur else 0)
        if cur and cur + add > chars_per_line:
            lines += 1
            cur = len(w)
        else:
            cur += add
    return max(1, lines + (1 if cur else 0))


def needed_height_in(
    paragraphs: list[str | tuple[str, int]],
    size_pt: float,
    box_w_in: float,
    para_gap_pt: float = 6.0,
    char_w_em: float = CHAR_W_EM,
) -> float:
    """Estimated height, in inches, the paragraphs need at *size_pt*."""
    total_pt = 0.0
    for item in paragraphs:
        text, level = item if isinstance(item, tuple) else (item, 0)
        indent = level * 0.28  # indent in inches
        eff_w = max(0.8, box_w_in - indent)
        eff_cpl = max(8, int((eff_w * 72.0) / (size_pt * char_w_em)))
        n = _wrapped_lines(str(text), eff_cpl)
        total_pt += n * size_pt * LINE_H_EM + para_gap_pt
    return total_pt / 72.0 + 0.06


def fit_size(
    paragraphs: list[str | tuple[str, int]],
    box_w_in: float,
    box_h_in: float,
    max_pt: float,
    min_pt: float = 11.0,
    para_gap_pt: float = 6.0,
    char_w_em: float = CHAR_W_EM,
) -> float:
    """Largest size from max_pt down to min_pt (in 1pt steps) that fits."""
    size = float(max_pt)
    while size > min_pt:
        if needed_height_in(paragraphs, size, box_w_in, para_gap_pt,
                            char_w_em=char_w_em) <= box_h_in:
            return size
        size -= 1.0
    return float(min_pt)
