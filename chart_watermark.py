# -*- coding: utf-8 -*-
"""Shared chart watermark + seasonal year styles.

Recreated 2026-12-14 from the rendered basis_daily/index.html so the daily
view can be rebuilt from a fresh clone (the original module lived only in
the author's local excel_s folder and was never committed). The CSS, div
and year colours/widths below reproduce the previously published page.
"""
from __future__ import annotations

_WATERMARK_CSS = (
    ".wm-overlay{pointer-events:none;position:fixed;inset:-18%;z-index:9998;"
    "background-image:url('data:image/svg+xml;charset=utf-8,"
    "%3Csvg%20xmlns%3D%22http%3A//www.w3.org/2000/svg%22%20width%3D%22720%22%20height%3D%22420%22%3E"
    "%3Ctext%20x%3D%2228%22%20y%3D%22190%22%20fill%3D%22%23c5d0dc%22%20fill-opacity%3D%220.22%22"
    "%20font-size%3D%2218%22%20font-family%3D%22Microsoft%20YaHei%2CPingFang%20SC%2Csans-serif%22"
    "%20font-weight%3D%22600%22%20transform%3D%22rotate%28-28%2028%20190%29%22%3E"
    "shengbanghengchang_carina%3C/text%3E"
    "%3Ctext%20x%3D%22390%22%20y%3D%22360%22%20fill%3D%22%23c5d0dc%22%20fill-opacity%3D%220.1716%22"
    "%20font-size%3D%2212%22%20font-family%3D%22Microsoft%20YaHei%2CPingFang%20SC%2Csans-serif%22"
    "%20transform%3D%22rotate%28-32%20390%20360%29%22%3E"
    "shengbanghengchang_carina%3C/text%3E%3C/svg%3E'),"
    "url('data:image/svg+xml;charset=utf-8,"
    "%3Csvg%20xmlns%3D%22http%3A//www.w3.org/2000/svg%22%20width%3D%22360%22%20height%3D%22210%22%3E"
    "%3Ctext%20x%3D%2214%22%20y%3D%2288%22%20fill%3D%22%23c5d0dc%22%20fill-opacity%3D%220.18%22"
    "%20font-size%3D%2211%22%20font-family%3D%22Microsoft%20YaHei%2CPingFang%20SC%2Csans-serif%22"
    "%20font-weight%3D%22600%22%20transform%3D%22rotate%28-30%2014%2088%29%22%3E"
    "shengbanghengchang_carina%3C/text%3E"
    "%3Ctext%20x%3D%22175%22%20y%3D%22175%22%20fill%3D%22%23c5d0dc%22%20fill-opacity%3D%220.1404%22"
    "%20font-size%3D%229%22%20font-family%3D%22Microsoft%20YaHei%2CPingFang%20SC%2Csans-serif%22"
    "%20transform%3D%22rotate%28-26%20175%20175%29%22%3E"
    "shengbanghengchang_carina%3C/text%3E%3C/svg%3E');"
    "background-repeat:repeat;background-size:720px 420px,360px 210px;"
    "transform:rotate(-2deg);opacity:1;}\n"
)


def html_watermark_css() -> str:
    return _WATERMARK_CSS


def html_watermark_div() -> str:
    return '<div class="wm-overlay" aria-hidden="true"></div>'


# Most recent year first: red/bold, then purple, yellow, green, blue,
# and light grey for anything older (matches the seasonal legend text).
_YEAR_STYLES_FROM_LATEST = [
    {"color": "#E10600", "width": 2.6},
    {"color": "#7A3E9D", "width": 2.2},
    {"color": "#E0A800", "width": 2.2},
    {"color": "#2E9B3A", "width": 2.2},
    {"color": "#2F6FED", "width": 2.2},
    {"color": "#9AA6B2", "width": 1.1},
]


def seasonal_year_styles(labels: list[str]) -> dict[str, dict]:
    """Map year labels (ascending) to line colour/width by recency."""
    styles: dict[str, dict] = {}
    for i, label in enumerate(reversed(labels)):
        idx = min(i, len(_YEAR_STYLES_FROM_LATEST) - 1)
        styles[str(label)] = dict(_YEAR_STYLES_FROM_LATEST[idx])
    return styles
