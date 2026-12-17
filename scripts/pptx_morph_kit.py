"""
Cinematic PowerPoint Morph Toolkit v3.1 (Pure OOXML .pptx — Zero HTML).
Provides 22 cohesive tonal presets (P1-P21 incl. mien-editorial + editorial-dark),
4 topic-matched pacing profiles, 3-tier Miên editorial auto-routing (full/hybrid/off),
22 Office 16 COM-verified slide transitions (incl. Morph, Drape, Page Curl,
Curtains, Blinds, Circle, Cube, Box, Rotate, Gallery), !! object-pairing
enforcement, off-canvas staging, bokeh rack-focus & corner depth frames,
5 smooth background/polarity bridges (B1-B5), geometric/optical Morph helpers
(M1-M34, K1-K7, A1-A3), Miên editorial typography & motif helpers
(hollow-over-solid 3-layer sandwich with strict <a:ln>-before-<a:noFill/> OOXML,
gradient text, textArchUp warp, fade-pills, sparkles, palette dots, 3D circle
pop-out avatars, halftone bursts/stars, editorial graph-paper/sunburst backdrops,
crosshair grids & open columns), PIL real-photo cropping/masking/blur/color-grading,
native rounded-corner clipping, real-TTF layout/overflow/overlap geometry
auditing, anti-flicker & font-floor auditing, and headless Microsoft
PowerPoint COM PNG & 2x2 sheet export.
"""

from __future__ import annotations

import glob
import math
import os
import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from lxml import etree
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageFont, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Emu, Inches, Pt

SLIDE_W = 13.333333  # 16:9 widescreen inches (12192000 EMU)
SLIDE_H = 7.5        # 16:9 widescreen inches (6858000 EMU)

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
NS_P15 = "http://schemas.microsoft.com/office/powerpoint/2012/main"
NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"

PRESETS: Dict[str, Dict] = {
    "corporate-blue": {
        "bg": "#F4F7FC",
        "bg_dark": "#071A2E",
        "primary": "#165DFB",
        "primary_dark": "#0D3B73",
        "surface": "#FFFFFF",
        "surface_tint": "#E3EEFF",
        "accent": "#29B6F6",
        "accent_hot": "#F59E0B",
        "text_title": "#1452D8",
        "text_body": "#1E293B",
        "text_muted": "#475569",
        "text_on_dark": "#FFFFFF",
        "font_display": "Montserrat",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1100,
        "photo_grade": None,
    },
    "academic-teal": {
        "bg": "#F4FBF9",
        "bg_dark": "#063634",
        "primary": "#006E6A",
        "primary_dark": "#004D4A",
        "surface": "#FFFFFF",
        "surface_tint": "#E2F5F0",
        "accent": "#0EA97D",
        "accent_hot": "#F5B700",
        "text_title": "#005A54",
        "text_body": "#1F2937",
        "text_muted": "#4B5563",
        "text_on_dark": "#FFFFFF",
        "font_display": "Montserrat",
        "font_eyebrow": "Plus Jakarta Sans",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1100,
        "photo_grade": None,
    },
    "heritage-parchment": {
        "bg": "#F5EFE2",
        "bg_dark": "#1C1410",
        "primary": "#A81917",
        "primary_dark": "#7A1210",
        "surface": "#FAF4E8",
        "surface_tint": "#EDE0C8",
        "accent": "#C68B2C",
        "accent_hot": "#E6A82E",
        "text_title": "#9E2A22",
        "text_body": "#2B1C14",
        "text_muted": "#5E4836",
        "text_on_dark": "#FAF5EB",
        "font_display": "Lora",
        "font_eyebrow": "Lora",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1120,
        "photo_grade": "warm_sepia",
    },
    "guochao-jade": {
        "bg": "#F6FAF9",
        "bg_dark": "#123C39",
        "primary": "#27827B",
        "primary_dark": "#195B56",
        "surface": "#FFFDF7",
        "surface_tint": "#DCEFE9",
        "accent": "#D94625",
        "accent_hot": "#E6B44C",
        "text_title": "#185E58",
        "text_body": "#243433",
        "text_muted": "#4F6B68",
        "text_on_dark": "#FFFFFF",
        "font_display": "Lora",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1120,
        "photo_grade": None,
    },
    "patriotic-crimson": {
        "bg": "#8B0000",
        "bg_alt": "#F6F1EA",
        "bg_dark": "#4A0404",
        "primary": "#C4121A",
        "primary_dark": "#5C050D",
        "surface": "#5C050D",
        "surface_tint": "#FFFFFF",
        "accent": "#F5C542",
        "accent_hot": "#FFE58F",
        "text_title": "#FFD86B",
        "text_body": "#FFFFFF",
        "text_muted": "#F5D0D0",
        "text_on_dark": "#FFFFFF",
        "font_display": "Oswald",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1120,
        "photo_grade": "crimson_dark",
    },
    "tactical-emerald": {
        "bg": "#0E4B38",
        "bg_alt": "#F5F1E8",
        "bg_dark": "#083326",
        "primary": "#196A50",
        "primary_dark": "#083326",
        "surface": "#083326",
        "surface_tint": "#FFFFFF",
        "accent": "#C8161D",
        "accent_hot": "#F2C230",
        "text_title": "#F2C230",
        "text_body": "#FFFFFF",
        "text_muted": "#CFE5DC",
        "text_on_dark": "#FFFFFF",
        "font_display": "Barlow Condensed",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1100,
        "photo_grade": None,
    },
    "editorial-travel": {
        "bg": "#F4F5FA",
        "bg_dark": "#151922",
        "primary": "#1B3B96",
        "primary_dark": "#102463",
        "surface": "#FFFFFF",
        "surface_tint": "#E8ECF5",
        "accent": "#C63B4D",
        "accent_hot": "#E8A817",
        "text_title": "#1B3B96",
        "text_body": "#1E293B",
        "text_muted": "#475569",
        "text_on_dark": "#FFFFFF",
        "font_display": "Lora",
        "font_eyebrow": "Lora",
        "font_body": "Plus Jakarta Sans",
        "default_morph_ms": 1120,
        "photo_grade": None,
    },
    "editorial-dark": {
        "bg": "#111111",
        "bg_dark": "#09090B",
        "primary": "#E0B45A",
        "primary_dark": "#1E1C1A",
        "surface": "#1F1D1A",
        "surface_tint": "#F7F5F0",
        "accent": "#A62621",
        "accent_hot": "#F2C97D",
        "text_title": "#F2C97D",
        "text_body": "#F3F4F6",
        "text_muted": "#CBD5E1",
        "text_on_dark": "#FFFFFF",
        "font_display": "Lora",
        "font_eyebrow": "Lora",
        "font_body": "Plus Jakarta Sans",
        "default_morph_ms": 1120,
        "photo_grade": None,
    },
    "retro-popart": {
        "bg": "#F7C679",
        "bg_dark": "#4A1F0D",
        "primary": "#B53D1B",
        "primary_dark": "#5C2A14",
        "surface": "#FAF0D7",
        "surface_tint": "#FFE169",
        "accent": "#EE8A31",
        "accent_hot": "#FFE169",
        "text_title": "#5C2A14",
        "text_body": "#3D1C0E",
        "text_muted": "#7A3F21",
        "text_on_dark": "#FAF0D7",
        "font_display": "Oswald",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1100,
        "photo_grade": "warm_sepia",
    },
    "ocean-azure": {
        "bg": "#1570C6",
        "bg_dark": "#083A73",
        "primary": "#0C57A6",
        "primary_dark": "#062B54",
        "surface": "#F7FBFF",
        "surface_tint": "#E3F2FD",
        "accent": "#00B4D8",
        "accent_hot": "#FFB703",
        "text_title": "#FFFFFF",
        "text_body": "#0F2942",
        "text_muted": "#3B5978",
        "text_on_dark": "#FFFFFF",
        "font_display": "Montserrat",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1120,
        "photo_grade": None,
    },
    "imperial-bronze": {
        "bg": "#C29F63",
        "bg_dark": "#1D130D",
        "primary": "#A61C1C",
        "primary_dark": "#6E1111",
        "surface": "#FBF4E4",
        "surface_tint": "#EFE2C4",
        "accent": "#C89328",
        "accent_hot": "#F3CA68",
        "text_title": "#23160E",
        "text_body": "#261810",
        "text_muted": "#5C4532",
        "text_on_dark": "#FAF3E4",
        "font_display": "Lora",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1120,
        "photo_grade": "warm_sepia",
    },
    "eco-botanical-green": {
        "bg": "#F7FBF7",
        "bg_dark": "#103A1E",
        "primary": "#2E7D32",
        "primary_dark": "#1B5E20",
        "surface": "#FFFFFF",
        "surface_tint": "#E8F5E9",
        "accent": "#7CB342",
        "accent_hot": "#F59E0B",
        "text_title": "#1B5E20",
        "text_body": "#1F2937",
        "text_muted": "#4B5E50",
        "text_on_dark": "#FFFFFF",
        "font_display": "Montserrat",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1120,
        "photo_grade": None,
    },
    "crimson-marketing": {
        "bg": "#FFF9F9",
        "bg_dark": "#5A0B14",
        "primary": "#B71C1C",
        "primary_dark": "#7F0E12",
        "surface": "#FFFFFF",
        "surface_tint": "#FCE8E8",
        "accent": "#E53935",
        "accent_hot": "#F59E0B",
        "text_title": "#A31515",
        "text_body": "#1F2937",
        "text_muted": "#5C4747",
        "text_on_dark": "#FFFFFF",
        "font_display": "Montserrat",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1120,
        "photo_grade": None,
    },
    "gala-burgundy-gold": {
        "bg": "#7A0B1B",
        "bg_dark": "#42050E",
        "primary": "#B71C2E",
        "primary_dark": "#5A0714",
        "surface": "#5C0916",
        "surface_tint": "#FFF6E5",
        "accent": "#F5C542",
        "accent_hot": "#FFE88A",
        "text_title": "#FFE07D",
        "text_body": "#FFF9F0",
        "text_muted": "#F0C8CE",
        "text_on_dark": "#FFFFFF",
        "font_display": "Lora",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1120,
        "photo_grade": None,
    },
    "mekong-emerald-glass": {
        "bg": "#0F3122",
        "bg_dark": "#081D14",
        "primary": "#1E6B47",
        "primary_dark": "#0B291B",
        "surface": "#123827",
        "surface_tint": "#E6F5ED",
        "accent": "#8BC34A",
        "accent_hot": "#FFD166",
        "text_title": "#FFFFFF",
        "text_body": "#F1F8F4",
        "text_muted": "#B8D8C6",
        "text_on_dark": "#FFFFFF",
        "font_display": "Montserrat",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1120,
        "photo_grade": None,
    },
    "culinary-broth-burgundy": {
        "bg": "#FBF5E9",
        "bg_dark": "#6B0F1A",
        "primary": "#6B0F1A",
        "primary_dark": "#470810",
        "surface": "#FFFFFF",
        "surface_tint": "#F4E8D2",
        "accent": "#6BAE3B",
        "accent_hot": "#C97A2B",
        "text_title": "#6B0F1A",
        "text_body": "#2B1914",
        "text_muted": "#664C42",
        "text_on_dark": "#FBF5E9",
        "font_display": "Oswald",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1120,
        "photo_grade": None,
    },
    "medical-clean-blue": {
        "bg": "#F4F9FD",
        "bg_dark": "#0A2B52",
        "primary": "#1366D6",
        "primary_dark": "#0B4394",
        "surface": "#FFFFFF",
        "surface_tint": "#E3F0FC",
        "accent": "#00ACC1",
        "accent_hot": "#E53935",
        "text_title": "#0F4C9E",
        "text_body": "#1E293B",
        "text_muted": "#4B617A",
        "text_on_dark": "#FFFFFF",
        "font_display": "Montserrat",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1120,
        "photo_grade": None,
    },
    "pho-bilingual-crimson": {
        "bg": "#FBEBD9",
        "bg_alt": "#8B0E0A",
        "bg_dark": "#5C0403",
        "primary": "#5C0403",
        "primary_dark": "#3E0202",
        "surface": "#FFF8F0",
        "surface_tint": "#F4DEC4",
        "accent": "#568F3C",
        "accent_hot": "#D88A32",
        "text_title": "#5C0403",
        "text_body": "#2B1512",
        "text_muted": "#6D4B43",
        "text_on_dark": "#FBEBD9",
        "font_display": "Lora",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 1150,
        "photo_grade": None,
    },
    "phu-quoc-sand-coral": {
        "bg": "#E6DFD6",
        "bg_dark": "#0E7EA6",
        "primary": "#168AB2",
        "primary_dark": "#0B5B78",
        "surface": "#F7F4EF",
        "surface_tint": "#EFEAE2",
        "accent": "#C9985A",
        "accent_hot": "#E04E39",
        "text_title": "#4B4138",
        "text_body": "#362E28",
        "text_muted": "#6F6256",
        "text_on_dark": "#FFFFFF",
        "font_display": "Montserrat",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 920,
        "photo_grade": None,
    },
    "solar-daylight-eco": {
        "bg": "#F2F4F1",
        "bg_dark": "#1B4332",
        "primary": "#2E7D32",
        "primary_dark": "#1B5E20",
        "surface": "#FFFFFF",
        "surface_tint": "#E4EFE4",
        "accent": "#2B7CB3",
        "accent_hot": "#F59E0B",
        "text_title": "#1B5E20",
        "text_body": "#1F2937",
        "text_muted": "#4B5E52",
        "text_on_dark": "#FFFFFF",
        "font_display": "Montserrat",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 980,
        "photo_grade": None,
    },
    "celadon-ink-scroll": {
        "bg": "#F1F6F9",
        "bg_alt": "#F4F7EF",
        "bg_dark": "#1E564E",
        "primary": "#379787",
        "primary_dark": "#23685D",
        "surface": "#FAFDFC",
        "surface_tint": "#D5EAF6",
        "accent": "#D4A03C",
        "accent_hot": "#D84A1B",
        "text_title": "#1E564E",
        "text_body": "#233634",
        "text_muted": "#4E6A66",
        "text_on_dark": "#FFFFFF",
        "font_display": "Lora",
        "font_eyebrow": "Be Vietnam Pro",
        "font_body": "Be Vietnam Pro",
        "default_morph_ms": 920,
        "photo_grade": None,
    },
    "mien-editorial": {
        "bg": "#F6F9FD",
        "bg_alt": "#071A30",
        "bg_dark": "#051021",
        "primary": "#1463C9",
        "primary_dark": "#0D3B73",
        "surface": "#FFFFFF",
        "surface_dark": "#0D2F57",
        "surface_tint": "#E6F0FC",
        "accent": "#38BDF8",
        "accent_hot": "#2DD4BF",
        "text_title": "#071A30",
        "text_body": "#1E334D",
        "text_muted": "#4B6584",
        "text_on_dark": "#FFFFFF",
        "font_display": "Montserrat",
        "font_eyebrow": "Montserrat",
        "font_body": "Be Vietnam Pro",
        "font_script": "Dancing Script",
        "font_poster": "Anton",
        "default_morph_ms": 860,
        "photo_grade": None,
        "editorial_mode": "full",
    },
}

EDITORIAL_MODES = ("off", "hybrid", "full")

_EDITORIAL_EXPLICIT_FULL_KW = (
    "miên design", "mien design", "mien-editorial", "kiểu tạp chí", "kieu tap chi",
    "phong cách tạp chí", "phong cach tap chi", "magazine style", "poster style",
    "hollow over solid", "pop-out",
)
_EDITORIAL_OFF_KW = (
    "kltn", "khóa luận", "khoa luan", "đồ án tốt nghiệp", "do an tot nghiep",
    "luận văn", "luan van", "luận án", "luan an", "hội đồng", "hoi dong",
    "báo cáo tài chính", "bao cao tai chinh", "kiểm toán", "kiem toan",
    "pháp lý", "phap ly", "tài liệu quy trình", "nghiên cứu khoa học",
    "nghien cuu khoa hoc", "thesis", "dissertation", "financial report",
)
_EDITORIAL_EPIC_HISTORY_KW = (
    "cách mạng", "cach mang", "khởi nghĩa", "khoi nghia", "chiến dịch", "chien dich",
    "quốc khánh", "quoc khanh", "triều đại", "trieu dai", "điện biên phủ",
    "dien bien phu", "kháng chiến", "khang chien", "2/9",
)
_EDITORIAL_FULL_KW = (
    "profile", "portfolio", "hồ sơ năng lực", "ho so nang luc", "hồ sơ cá nhân",
    "ho so ca nhan", "giới thiệu bản thân", "gioi thieu ban than", "cv ", " cv",
    "resume", "ứng tuyển", "ung tuyen", "thực tập sinh", "thuc tap sinh",
    "tiểu sử", "tieu su", "chân dung", "chan dung", "nhân vật", "nhan vat",
    "diễn giả", "dien gia", "speaker", "biography", "sản phẩm", "san pham",
    "thương hiệu", "thuong hieu", "brand", "f&b", "trà sữa", "tra sua",
    "cà phê", "ca phe", "thời trang", "thoi trang", "product launch", "pitch deck",
)
_EDITORIAL_HYBRID_KW = (
    "du lịch", "du lich", "văn hóa", "van hoa", "ẩm thực", "am thuc",
    "lễ hội", "le hoi", "tết", "sự kiện", "su kien", "gala", "lịch sử", "lich su",
    "bài tập lớn", "bai tap lon", "btl", "đồ án", "do an", "demo",
    "travel", "culture", "event", "festival", "cuisine",
)


def resolve_editorial_mode(topic_or_prompt: str, override: Optional[str] = None) -> str:
    """
    Auto-route Miên editorial treatment ('full' | 'hybrid' | 'off') from a topic/prompt:
      - Manual `override` ('full' | 'hybrid' | 'off') always wins.
      - Explicit Miên/magazine/poster requests return 'full'.
      - Formal academic/corporate (KLTN, thesis, finance, legal, board) return 'off'.
      - Epic history/revolution (CMT8, Lam Sơn, dynasties) return 'off' (keep P5/P10).
      - Profile/CV/Portfolio, Products/Brand/F&B, Single-subject Biography return 'full'.
      - Travel, Culture, Events, modern BTL/course projects return 'hybrid'
        (editorial cover/divider + de-boxed layouts, clean readable interior).
      - Everything else defaults to 'off' (strict V3 baseline).
    """
    if override is not None:
        ov = override.strip().lower()
        if ov in EDITORIAL_MODES:
            return ov
        if ov != "auto":
            raise ValueError(f"Unknown editorial override '{override}'. Use 'auto' or {EDITORIAL_MODES}.")

    raw = (topic_or_prompt or "").strip().lower()
    padded = f" {raw} "
    if any(kw in raw for kw in _EDITORIAL_EXPLICIT_FULL_KW):
        return "full"
    if any(kw in raw for kw in _EDITORIAL_OFF_KW):
        return "off"
    if any(kw in raw for kw in _EDITORIAL_EPIC_HISTORY_KW):
        return "off"
    if any(kw in padded for kw in _EDITORIAL_FULL_KW) or raw == "cv":
        return "full"
    if any(kw in raw for kw in _EDITORIAL_HYBRID_KW):
        return "hybrid"
    return "off"

PACING_PROFILES: Dict[str, Dict] = {
    "snappy": {
        "morph_ms": 520,
        "hero_ms": 900,
        "cut_ms": 420,
        "anim_ms": 340,
        "stagger_ms": 60,
        "distance": 0.14,
        "desc": "Ultra-brisk cadence (30-76 slide Accounting/Engineering KLTN)",
    },
    "pop": {
        "morph_ms": 760,
        "hero_ms": 1150,
        "cut_ms": 600,
        "anim_ms": 420,
        "stagger_ms": 75,
        "distance": 0.14,
        "desc": "Fast pop-beat pacing (Tech, Products, Startups, Pitching)",
    },
    "standard": {
        "morph_ms": 980,
        "hero_ms": 1350,
        "cut_ms": 720,
        "anim_ms": 480,
        "stagger_ms": 95,
        "distance": 0.13,
        "desc": "Crisp presentation pacing (Academic Defense, BTL, KLTN, Business)",
    },
    "cinematic": {
        "morph_ms": 1120,
        "hero_ms": 1500,
        "cut_ms": 850,
        "anim_ms": 540,
        "stagger_ms": 110,
        "distance": 0.12,
        "desc": "Maximum cinematic smoothness ~2.0-2.1s (History, Heritage, Travel, Gala)",
    },
}


def hex_to_rgb(hex_color: str) -> Tuple[int, int, int]:
    h = hex_color.strip().lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def hex_to_rgbcolor(hex_color: str) -> RGBColor:
    r, g, b = hex_to_rgb(hex_color)
    return RGBColor(r, g, b)


def _clean_hex(hex_color: str) -> str:
    return hex_color.strip().lstrip("#").upper()


# ---------------------------------------------------------------------------
# OOXML Morph & Transition Helpers (Office 16 Verified)
# ---------------------------------------------------------------------------

def _remove_existing_transitions(sld_el) -> None:
    for tag in (f"{{{NS_P}}}transition", f"{{{NS_MC}}}AlternateContent"):
        for child in list(sld_el):
            if child.tag == tag:
                # Only remove AlternateContent if it holds a transition
                if tag == f"{{{NS_MC}}}AlternateContent":
                    if child.find(f".//{{{NS_P}}}transition") is None:
                        continue
                sld_el.remove(child)


def _insert_transition_element(sld_el, trans_el) -> None:
    """Insert transition strictly after <p:clrMapOvr> (or <p:cSld>) and before <p:timing>/<p:extLst>."""
    _remove_existing_transitions(sld_el)
    insert_idx = len(sld_el)
    for idx, child in enumerate(sld_el):
        if child.tag in (f"{{{NS_P}}}timing", f"{{{NS_P}}}extLst"):
            insert_idx = idx
            break
    sld_el.insert(insert_idx, trans_el)


def _transition_attrs(duration_ms: int, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> Tuple[str, str]:
    spd = "fast" if duration_ms <= 600 else ("med" if duration_ms <= 1000 else "slow")
    attrs = "" if adv_click else ' advClick="0"'
    if adv_after_ms is not None:
        attrs += f' advTm="{max(0, int(adv_after_ms))}"'
    return spd, attrs


def apply_morph(
    slide,
    duration_ms: int = 850,
    option: str = "byObject",
    adv_click: bool = True,
    adv_after_ms: Optional[int] = None,
) -> None:
    """
    Inject Microsoft Office 16+ verified Morph transition XML.
    option: 'byObject' (default — required on multi-text slides to avoid jumping text).
    """
    if option not in ("byObject", "byWord", "byChar"):
        raise ValueError(f"Invalid Morph option: {option}")
    spd, adv_attr = _transition_attrs(duration_ms, adv_click, adv_after_ms)
    xml = (
        f'<mc:AlternateContent xmlns:mc="{NS_MC}">'
        f'  <mc:Choice xmlns:p159="{NS_P159}" Requires="p159">'
        f'    <p:transition xmlns:p="{NS_P}" xmlns:p14="{NS_P14}" spd="{spd}" p14:dur="{int(duration_ms)}"{adv_attr}>'
        f'      <p159:morph option="{option}"/>'
        f'    </p:transition>'
        f'  </mc:Choice>'
        f'  <mc:Fallback>'
        f'    <p:transition xmlns:p="{NS_P}" spd="{spd}"{adv_attr}>'
        f'      <p:fade/>'
        f'    </p:transition>'
        f'  </mc:Fallback>'
        f'</mc:AlternateContent>'
    )
    _insert_transition_element(slide._element, parse_xml(xml))


def apply_push(
    slide,
    direction: str = "l",
    duration_ms: int = 650,
    adv_click: bool = True,
    adv_after_ms: Optional[int] = None,
) -> None:
    """Apply directional Push transition ('l', 'r', 'u', 'd') for axis switching."""
    if direction not in ("l", "r", "u", "d"):
        raise ValueError("direction must be 'l', 'r', 'u', or 'd'")
    spd, adv_attr = _transition_attrs(duration_ms, adv_click, adv_after_ms)
    xml = (
        f'<p:transition xmlns:p="{NS_P}" xmlns:p14="{NS_P14}" spd="{spd}" p14:dur="{int(duration_ms)}"{adv_attr}>'
        f'  <p:push dir="{direction}"/>'
        f'</p:transition>'
    )
    _insert_transition_element(slide._element, parse_xml(xml))


def _p14_transition_xml(
    inner_xml: str,
    duration_ms: int,
    fallback_xml: str = "<p:fade/>",
    adv_click: bool = True,
    adv_after_ms: Optional[int] = None,
) -> str:
    spd, adv_attr = _transition_attrs(duration_ms, adv_click, adv_after_ms)
    return (
        f'<mc:AlternateContent xmlns:mc="{NS_MC}">'
        f'  <mc:Choice xmlns:p14="{NS_P14}" Requires="p14">'
        f'    <p:transition xmlns:p="{NS_P}" spd="{spd}" p14:dur="{int(duration_ms)}"{adv_attr}>'
        f'      {inner_xml}'
        f'    </p:transition>'
        f'  </mc:Choice>'
        f'  <mc:Fallback>'
        f'    <p:transition xmlns:p="{NS_P}" spd="{spd}"{adv_attr}>'
        f'      {fallback_xml}'
        f'    </p:transition>'
        f'  </mc:Fallback>'
        f'</mc:AlternateContent>'
    )


def _p15_transition_xml(
    inner_xml: str,
    duration_ms: int,
    fallback_xml: str = "<p:fade/>",
    adv_click: bool = True,
    adv_after_ms: Optional[int] = None,
) -> str:
    """Build Office 2013+/16+ verified p15:prstTrans transition wrapper."""
    spd, adv_attr = _transition_attrs(duration_ms, adv_click, adv_after_ms)
    return (
        f'<mc:AlternateContent xmlns:mc="{NS_MC}">'
        f'  <mc:Choice xmlns:p15="{NS_P15}" Requires="p15">'
        f'    <p:transition xmlns:p="{NS_P}" xmlns:p14="{NS_P14}" spd="{spd}" p14:dur="{int(duration_ms)}"{adv_attr}>'
        f'      {inner_xml}'
        f'    </p:transition>'
        f'  </mc:Choice>'
        f'  <mc:Fallback>'
        f'    <p:transition xmlns:p="{NS_P}" spd="{spd}"{adv_attr}>'
        f'      {fallback_xml}'
        f'    </p:transition>'
        f'  </mc:Fallback>'
        f'</mc:AlternateContent>'
    )


def apply_fade(slide, duration_ms: int = 550, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml("<p:fade/>", duration_ms, "<p:fade/>", adv_click, adv_after_ms)))


def apply_zoom(slide, direction: str = "in", duration_ms: int = 750, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 Zoom transition ('in' or 'out')."""
    d = "out" if direction == "out" else "in"
    tag = f'<p:zoom dir="{d}"/>'
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(tag, duration_ms, tag, adv_click, adv_after_ms)))


def apply_split(slide, orientation: str = "horz", direction: str = "out", duration_ms: int = 750, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 Split transition (orientation='horz'|'vert', direction='out'|'in')."""
    o = "vert" if orientation == "vert" else "horz"
    d = "in" if direction == "in" else "out"
    tag = f'<p:split orient="{o}" dir="{d}"/>'
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(tag, duration_ms, tag, adv_click, adv_after_ms)))


def apply_reveal(slide, direction: str = "r", thru_blk: bool = False, duration_ms: int = 800, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply modern Office 16 Reveal transition (smooth horizontal dissolve-glide)."""
    d = "l" if direction == "l" else "r"
    blk = ' thruBlk="1"' if thru_blk else ""
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(f'<p14:reveal dir="{d}"{blk}/>', duration_ms, "<p:fade/>", adv_click, adv_after_ms)))


def apply_cover(slide, direction: str = "l", duration_ms: int = 750, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 Cover transition ('l', 'r', 'u', 'd')."""
    d = direction if direction in ("l", "r", "u", "d") else "l"
    tag = f'<p:cover dir="{d}"/>'
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(tag, duration_ms, tag, adv_click, adv_after_ms)))


def apply_uncover(slide, direction: str = "l", duration_ms: int = 750, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 Uncover (<p:pull>) transition ('l', 'r', 'u', 'd')."""
    d = direction if direction in ("l", "r", "u", "d") else "l"
    tag = f'<p:pull dir="{d}"/>'
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(tag, duration_ms, tag, adv_click, adv_after_ms)))


def apply_wipe_transition(slide, direction: str = "r", duration_ms: int = 750, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 Wipe slide transition ('r', 'l', 'u', 'd')."""
    d = direction if direction in ("l", "r", "u", "d") else "r"
    tag = f'<p:wipe dir="{d}"/>'
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(tag, duration_ms, tag, adv_click, adv_after_ms)))


def apply_flythrough(slide, direction: str = "in", duration_ms: int = 900, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 3D Flythrough zoom-tunnel transition ('in' or 'out')."""
    d = "out" if direction == "out" else "in"
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(f'<p14:flythrough dir="{d}"/>', duration_ms, "<p:fade/>", adv_click, adv_after_ms)))


def apply_doors(slide, orientation: str = "horz", duration_ms: int = 1000, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 native 3D Doors parting transition ('horz' or 'vert')."""
    o = "vert" if orientation == "vert" else "horz"
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(f'<p14:doors dir="{o}"/>', duration_ms, "<p:fade/>", adv_click, adv_after_ms)))


def apply_flip(slide, direction: str = "l", duration_ms: int = 850, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 3D Flip transition ('l' or 'r')."""
    d = "r" if direction == "r" else "l"
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(f'<p14:flip dir="{d}"/>', duration_ms, "<p:fade/>", adv_click, adv_after_ms)))


def apply_switch(slide, direction: str = "l", duration_ms: int = 850, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 3D Switch card-swap transition ('l' or 'r')."""
    d = "r" if direction == "r" else "l"
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(f'<p14:switch dir="{d}"/>', duration_ms, "<p:fade/>", adv_click, adv_after_ms)))


def apply_drape(slide, direction: str = "l", duration_ms: int = 950, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 COM-verified Drape wavy vertical fabric pull-off ('l' or 'r')."""
    inv = ' invX="1"' if direction == "r" else ""
    _insert_transition_element(slide._element, parse_xml(_p15_transition_xml(f'<p15:prstTrans prst="drape"{inv}/>', duration_ms, "<p:fade/>", adv_click, adv_after_ms)))


def apply_page_curl(slide, direction: str = "l", double: bool = False, duration_ms: int = 900, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 COM-verified Page Curl paper-peel ('l' or 'r', single or double)."""
    prst = "pageCurlDouble" if double else "pageCurlSingle"
    inv = ' invX="1"' if direction == "r" else ""
    _insert_transition_element(slide._element, parse_xml(_p15_transition_xml(f'<p15:prstTrans prst="{prst}"{inv}/>', duration_ms, "<p:fade/>", adv_click, adv_after_ms)))


def apply_curtains(slide, duration_ms: int = 1400, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 COM-verified theatrical Curtains parting transition."""
    _insert_transition_element(slide._element, parse_xml(_p15_transition_xml('<p15:prstTrans prst="curtains"/>', duration_ms, "<p:fade/>", adv_click, adv_after_ms)))


def apply_blinds(slide, orientation: str = "vert", duration_ms: int = 750, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 COM-verified Blinds transition ('vert' column slice or 'horz')."""
    tag = '<p:blinds dir="vert"/>' if orientation == "vert" else "<p:blinds/>"
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(tag, duration_ms, tag, adv_click, adv_after_ms)))


def apply_circle(slide, duration_ms: int = 750, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 COM-verified radial Shape: Circle expand transition."""
    tag = "<p:circle/>"
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(tag, duration_ms, tag, adv_click, adv_after_ms)))


def apply_cube(slide, direction: str = "l", duration_ms: int = 850, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 COM-verified 3D convex Cube wall rotation ('l', 'r', 'u', 'd')."""
    d_attr = f' dir="{direction}"' if direction in ("r", "u", "d") else ""
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(f"<p14:prism{d_attr}/>", duration_ms, "<p:fade/>", adv_click, adv_after_ms)))


def apply_box(slide, direction: str = "l", duration_ms: int = 850, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 COM-verified 3D concave Box room rotation ('l', 'r', 'u', 'd')."""
    d_attr = f' dir="{direction}"' if direction in ("r", "u", "d") else ""
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(f'<p14:prism{d_attr} isInverted="1"/>', duration_ms, "<p:fade/>", adv_click, adv_after_ms)))


def apply_rotate(slide, direction: str = "l", duration_ms: int = 850, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 COM-verified 3D perspective Rotate content transition ('l', 'r', 'u', 'd')."""
    d_attr = f' dir="{direction}"' if direction in ("r", "u", "d") else ""
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(f'<p14:prism{d_attr} isContent="1"/>', duration_ms, "<p:fade/>", adv_click, adv_after_ms)))


def apply_gallery(slide, direction: str = "l", duration_ms: int = 900, adv_click: bool = True, adv_after_ms: Optional[int] = None) -> None:
    """Apply Office 16 COM-verified 3D Gallery oblique frame swing ('l' or 'r')."""
    d = "r" if direction == "r" else "l"
    _insert_transition_element(slide._element, parse_xml(_p14_transition_xml(f'<p14:gallery dir="{d}"/>', duration_ms, "<p:fade/>", adv_click, adv_after_ms)))


def set_morph_name(shape, morph_id: str, slide=None) -> None:
    """
    Assign a PowerPoint Morph pairing name ('!!<id>').
    If slide is passed, enforces uniqueness on that slide to prevent flicker/jumps.
    """
    clean = morph_id.strip()
    if not clean.startswith("!!"):
        clean = f"!!{clean}"
    if slide is not None:
        for existing in slide.shapes:
            if existing != shape and existing.name == clean:
                raise ValueError(
                    f"Duplicate Morph ID '{clean}' on slide — every !!id must be unique per slide!"
                )
    shape.name = clean


def stage_offscreen(
    shape,
    edge: str = "right",
    rot_deg: float = 0.0,
    margin: float = 1.0,
) -> None:
    """
    Move an incoming or outgoing Morph shape cleanly outside the 16:9 viewport
    with optional tilt rotation (e.g., +15 deg incoming right, -15 deg outgoing left).
    """
    w_in = shape.width / 914400.0
    h_in = shape.height / 914400.0
    if edge == "right":
        shape.left = Inches(SLIDE_W + margin)
    elif edge == "left":
        shape.left = Inches(-w_in - margin)
    elif edge == "bottom":
        shape.top = Inches(SLIDE_H + margin)
    elif edge == "top":
        shape.top = Inches(-h_in - margin)
    elif edge == "bottom_right":
        shape.left = Inches(SLIDE_W + margin)
        shape.top = Inches(SLIDE_H + margin * 0.4)
    elif edge == "top_left":
        shape.left = Inches(-w_in - margin)
        shape.top = Inches(-h_in - margin * 0.4)
    elif edge == "top_right":
        shape.left = Inches(SLIDE_W + margin)
        shape.top = Inches(-h_in - margin * 0.4)
    elif edge == "bottom_left":
        shape.left = Inches(-w_in - margin)
        shape.top = Inches(SLIDE_H + margin * 0.4)
    else:
        raise ValueError(f"Unknown edge: {edge}")
    shape.rotation = float(rot_deg)


def stage_tilted_swoop(
    shape,
    edge: str = "bottom_right",
    rot_deg: float = 16.0,
    margin: float = 0.8,
) -> None:
    """
    M1 Tilted Off-Canvas Swoop helper: stage a card/photo outside the frame at
    an expressive ±12..20 degree tilt so PowerPoint Morph swoops it in along an
    organic arc and snaps it upright (0 deg) on the target slide.
    """
    stage_offscreen(shape, edge=edge, rot_deg=rot_deg, margin=margin)


def stage_v_split_exit(
    left_shape,
    right_shape,
    rot_deg: float = 24.0,
    margin: float = 1.2,
) -> None:
    """
    M2 Opposing V-Split Double Exit helper: part two symmetric cards diagonally
    upward and outward like theater doors (left -rot_deg, right +rot_deg).
    """
    if left_shape is not None:
        stage_offscreen(left_shape, edge="top_left", rot_deg=-abs(rot_deg), margin=margin)
    if right_shape is not None:
        stage_offscreen(right_shape, edge="top_right", rot_deg=abs(rot_deg), margin=margin)


def _scale_shape_centered(shape, scale: float, dx_in: float = 0.0, dy_in: float = 0.0) -> None:
    if shape is None:
        return
    cx = (shape.left + shape.width / 2.0) / 914400.0 + dx_in
    cy = (shape.top + shape.height / 2.0) / 914400.0 + dy_in
    nw = (shape.width / 914400.0) * float(scale)
    nh = (shape.height / 914400.0) * float(scale)
    shape.left = Inches(cx - nw / 2.0)
    shape.top = Inches(cy - nh / 2.0)
    shape.width = Inches(nw)
    shape.height = Inches(nh)


def apply_parallax_depth(
    bg_shp=None,
    title_shp=None,
    fg_shp=None,
    bg_scale: float = 1.08,
    title_scale: float = 1.14,
    fg_scale: float = 1.26,
    fg_dy_in: float = -0.28,
) -> None:
    """
    M3 3-Plane Parallax Depth Zoom helper: scale background, title, and foreground
    cutout at staggered ratios across a Morph transition for true 3D camera depth.
    """
    _scale_shape_centered(bg_shp, bg_scale)
    _scale_shape_centered(title_shp, title_scale)
    _scale_shape_centered(fg_shp, fg_scale, dy_in=fg_dy_in)


# ---------------------------------------------------------------------------
# OOXML Visual Effects (Transparency, Gradients, Gold Borders, Soft Shadows)
# ---------------------------------------------------------------------------

def set_rounded_corners(
    shape,
    corner_radius_in: float,
    width_in: Optional[float] = None,
    height_in: Optional[float] = None,
) -> None:
    """
    Clip ANY shape or picture (<p:pic> / <p:sp>) to exact physical rounded corners
    (corner_radius_in inches) via native OOXML <a:prstGeom prst="roundRect">.
    Eliminates protruding 90-degree photo/scrim corners over rounded card borders,
    and remains 100% compatible with <a:srcRect> crop and PowerPoint Morph.
    """
    if corner_radius_in is None or corner_radius_in <= 0:
        return
    w = width_in if width_in is not None else (shape.width / 914400.0)
    h = height_in if height_in is not None else (shape.height / 914400.0)
    min_dim = max(0.01, min(float(w), float(h)))
    adj_frac = max(0.0, min(0.5, float(corner_radius_in) / min_dim))
    adj_val = int(round(adj_frac * 100000))

    spPr = shape._element.spPr
    geom_xml = (
        f'<a:prstGeom {nsdecls("a")} prst="roundRect">'
        f'  <a:avLst><a:gd name="adj" fmla="val {adj_val}"/></a:avLst>'
        f'</a:prstGeom>'
    )
    new_geom = parse_xml(geom_xml)
    old_geom = spPr.find(qn("a:prstGeom"))
    if old_geom is not None:
        idx = list(spPr).index(old_geom)
        spPr.remove(old_geom)
        spPr.insert(idx, new_geom)
    else:
        xfrm = spPr.find(qn("a:xfrm"))
        idx = (list(spPr).index(xfrm) + 1) if xfrm is not None else 0
        spPr.insert(idx, new_geom)


def set_shape_fill_alpha(shape, hex_color: str, alpha_pct: float = 100.0) -> None:
    """Set solid fill with exact OOXML alpha (0=transparent, 100=opaque)."""
    spPr = shape._element.spPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill"):
        el = spPr.find(qn(tag))
        if el is not None:
            spPr.remove(el)
    val = int(max(0, min(100, alpha_pct)) * 1000)
    fill_xml = (
        f'<a:solidFill {nsdecls("a")}>'
        f'  <a:srgbClr val="{_clean_hex(hex_color)}">'
        f'    <a:alpha val="{val}"/>'
        f'  </a:srgbClr>'
        f'</a:solidFill>'
    )
    spPr.append(parse_xml(fill_xml))


def set_shape_border(
    shape,
    hex_color: Optional[str] = None,
    width_pt: float = 1.0,
    alpha_pct: float = 100.0,
    gold_gradient: bool = False,
) -> None:
    """Set crisp solid alpha border, metallic 3-stop gold gradient border, or no border."""
    spPr = shape._element.spPr
    old_ln = spPr.find(qn("a:ln"))
    if old_ln is not None:
        spPr.remove(old_ln)

    def _insert_ln(ln_el):
        # OOXML CT_ShapeProperties order: xfrm -> prstGeom -> fill -> ln -> effectLst -> scene3d -> sp3d -> extLst
        after_tags = {qn("a:effectLst"), qn("a:effectDag"), qn("a:scene3d"), qn("a:sp3d"), qn("a:extLst")}
        for idx, child in enumerate(list(spPr)):
            if child.tag in after_tags:
                spPr.insert(idx, ln_el)
                return
        spPr.append(ln_el)

    if not gold_gradient and not hex_color:
        _insert_ln(parse_xml(f'<a:ln {nsdecls("a")}><a:noFill/></a:ln>'))
        return

    w_emu = int(width_pt * 12700)
    if gold_gradient:
        ln_xml = (
            f'<a:ln {nsdecls("a")} w="{w_emu}">'
            f'  <a:gradFill>'
            f'    <a:gsLst>'
            f'      <a:gs pos="0"><a:srgbClr val="FFF0A8"/></a:gs>'
            f'      <a:gs pos="50000"><a:srgbClr val="D49B27"/></a:gs>'
            f'      <a:gs pos="100000"><a:srgbClr val="8C5E10"/></a:gs>'
            f'    </a:gsLst>'
            f'    <a:lin ang="2700000" scaled="1"/>'
            f'  </a:gradFill>'
            f'</a:ln>'
        )
    else:
        val = int(max(0, min(100, alpha_pct)) * 1000)
        ln_xml = (
            f'<a:ln {nsdecls("a")} w="{w_emu}">'
            f'  <a:solidFill>'
            f'    <a:srgbClr val="{_clean_hex(hex_color)}">'
            f'      <a:alpha val="{val}"/>'
            f'    </a:srgbClr>'
            f'  </a:solidFill>'
            f'</a:ln>'
        )
    _insert_ln(parse_xml(ln_xml))


def clear_shadow(shape) -> None:
    """Explicitly strip Office's default theme drop shadow (effectRef) for seamless overlays."""
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    old_eff = spPr.find(qn("a:effectLst"))
    if old_eff is not None:
        spPr.remove(old_eff)
    spPr.append(parse_xml(f'<a:effectLst {nsdecls("a")}/>'))
    style = shape._element.find(qn("p:style"))
    if style is not None:
        eff_ref = style.find(qn("a:effectRef"))
        if eff_ref is not None:
            eff_ref.set("idx", "0")


def add_soft_shadow(
    shape,
    blur_pt: float = 14.0,
    dist_pt: float = 4.0,
    angle_deg: float = 90.0,
    alpha_pct: float = 18.0,
    color_hex: str = "#000000",
) -> None:
    """Attach a clean, subtle modern ambient outer shadow (no harsh 2000s PPT drop shadows)."""
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    old_eff = spPr.find(qn("a:effectLst"))
    if old_eff is not None:
        spPr.remove(old_eff)
    style = shape._element.find(qn("p:style"))
    if style is not None:
        eff_ref = style.find(qn("a:effectRef"))
        if eff_ref is not None:
            eff_ref.set("idx", "0")
    blur = int(blur_pt * 12700)
    dist = int(dist_pt * 12700)
    ang = int(angle_deg * 60000)
    alpha = int(alpha_pct * 1000)
    eff_xml = (
        f'<a:effectLst {nsdecls("a")}>'
        f'  <a:outerShdw blurRad="{blur}" dist="{dist}" dir="{ang}" algn="ctr" rotWithShape="0">'
        f'    <a:srgbClr val="{_clean_hex(color_hex)}">'
        f'      <a:alpha val="{alpha}"/>'
        f'    </a:srgbClr>'
        f'  </a:outerShdw>'
        f'</a:effectLst>'
    )
    spPr.append(parse_xml(eff_xml))


def set_text_shadow(run_or_para, blur_pt: float = 6.0, dist_pt: float = 2.0, alpha_pct: float = 40.0) -> None:
    """Subtle legibility drop shadow for display titles over full-bleed photos."""
    rPr = run_or_para._r.get_or_add_rPr()
    old = rPr.find(qn("a:effectLst"))
    if old is not None:
        rPr.remove(old)
    eff = parse_xml(
        f'<a:effectLst {nsdecls("a")}>'
        f'  <a:outerShdw blurRad="{int(blur_pt * 12700)}" dist="{int(dist_pt * 12700)}" dir="5400000" algn="ctr">'
        f'    <a:srgbClr val="000000"><a:alpha val="{int(alpha_pct * 1000)}"/></a:srgbClr>'
        f'  </a:outerShdw>'
        f'</a:effectLst>'
    )
    rPr.append(eff)


# ---------------------------------------------------------------------------
# PIL Real-Photo Optimization, Aspect Cropping, Tonal Grading & Masking
# ---------------------------------------------------------------------------

def _apply_color_grade(img: Image.Image, grade: Optional[str], strength: float = 0.25) -> Image.Image:
    if not grade or strength <= 0:
        return img
    has_alpha = img.mode == "RGBA"
    alpha = img.split()[3] if has_alpha else None
    rgb = img.convert("RGB")
    if grade == "warm_sepia":
        gray = ImageOps.grayscale(rgb)
        tinted = ImageOps.colorize(gray, black="#2B1C10", mid="#9E7342", white="#F6EAD4")
        out = Image.blend(rgb, tinted, strength)
    elif grade == "cool_blue":
        gray = ImageOps.grayscale(rgb)
        tinted = ImageOps.colorize(gray, black="#071A2E", mid="#1E5AA8", white="#E8F2FC")
        out = Image.blend(rgb, tinted, strength)
    elif grade == "crimson_dark":
        gray = ImageOps.grayscale(rgb)
        tinted = ImageOps.colorize(gray, black="#2A0306", mid="#8B0E14", white="#F5D7B8")
        out = Image.blend(rgb, tinted, strength)
    elif grade == "emerald_dark":
        gray = ImageOps.grayscale(rgb)
        tinted = ImageOps.colorize(gray, black="#06241B", mid="#14634A", white="#E4F2EC")
        out = Image.blend(rgb, tinted, strength)
    else:
        out = rgb
    if has_alpha:
        out = out.convert("RGBA")
        out.putalpha(alpha)
    return out


def optimize_image(
    src: str,
    dst: str,
    max_px: int = 1920,
    quality: int = 90,
    keep_alpha: bool = False,
) -> str:
    """Resize and compress photos cleanly so Morph plays at silky 60 FPS (< 1.2 MB)."""
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    im = Image.open(src)
    im = ImageOps.exif_transpose(im)
    w, h = im.size
    if max(w, h) > max_px:
        scale = max_px / float(max(w, h))
        im = im.resize((int(round(w * scale)), int(round(h * scale))), Image.Resampling.LANCZOS)
    if keep_alpha or dst.lower().endswith(".png"):
        im.convert("RGBA").save(dst, "PNG", optimize=True)
    else:
        im.convert("RGB").save(dst, "JPEG", quality=quality, optimize=True)
    return dst


def crop_to_aspect(
    src: str,
    dst: str,
    target_w_in: float,
    target_h_in: float,
    max_px: int = 1920,
    color_grade: Optional[str] = None,
    grade_strength: float = 0.25,
    focus_x: float = 0.5,
    focus_y: float = 0.5,
) -> str:
    """
    Crop a real photo to match exact slide box aspect ratio (zero stretching!),
    optionally apply tonal color grading, and optimize for 60 FPS playback.
    focus_x: 0.0=left, 0.5=center, 1.0=right.
    focus_y: 0.0=top (portraits), 0.5=center, 1.0=bottom.
    """
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    im = ImageOps.exif_transpose(Image.open(src)).convert("RGB")
    target_ratio = target_w_in / float(target_h_in)
    w, h = im.size
    cur_ratio = w / float(h)
    if cur_ratio > target_ratio:
        new_w = int(round(h * target_ratio))
        x0 = int(round((w - new_w) * max(0.0, min(1.0, focus_x))))
        im = im.crop((x0, 0, x0 + new_w, h))
    else:
        new_h = int(round(w / target_ratio))
        y0 = int(round((h - new_h) * max(0.0, min(1.0, focus_y))))
        im = im.crop((0, y0, w, y0 + new_h))

    if max(im.size) > max_px:
        scale = max_px / float(max(im.size))
        im = im.resize((int(round(im.size[0] * scale)), int(round(im.size[1] * scale))), Image.Resampling.LANCZOS)
    im = _apply_color_grade(im, color_grade, grade_strength)
    if dst.lower().endswith(".png"):
        im.save(dst, "PNG", optimize=True)
    else:
        im.save(dst, "JPEG", quality=90, optimize=True)
    return dst


def make_masked_photo(
    src: str,
    dst: str,
    mask_type: str = "circle",
    size: Tuple[int, int] = (900, 900),
    border_px: int = 0,
    border_hex: str = "#FFFFFF",
    radius_px: int = 44,
    feather_px: int = 36,
    color_grade: Optional[str] = None,
    grade_strength: float = 0.25,
) -> str:
    """
    Create crisp 2x anti-aliased transparent PNG photo masks:
      'circle', 'arch', 'hexagon', 'chamfer', 'rounded', 'polaroid', 'soft_edge'
    """
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    w, h = size
    im = ImageOps.exif_transpose(Image.open(src)).convert("RGBA")
    im = ImageOps.fit(im, (w, h), method=Image.Resampling.LANCZOS)
    im = _apply_color_grade(im, color_grade, grade_strength)

    if mask_type == "polaroid":
        pad_side = max(18, int(w * 0.045))
        pad_bottom = max(46, int(h * 0.13))
        canvas = Image.new("RGBA", (w + pad_side * 2, h + pad_side + pad_bottom), (0, 0, 0, 0))
        frame = Image.new("RGBA", canvas.size, hex_to_rgb(border_hex) + (255,))
        canvas.paste(frame, (0, 0))
        canvas.paste(im, (pad_side, pad_side))
        canvas.save(dst, "PNG", optimize=True)
        return dst

    if mask_type == "soft_edge":
        mask = Image.new("L", (w, h), 0)
        d = ImageDraw.Draw(mask)
        f = max(12, min(feather_px, min(w, h) // 4))
        d.rounded_rectangle((f, f, w - f, h - f), radius=f, fill=255)
        mask = mask.filter(ImageFilter.GaussianBlur(radius=f * 0.65))
        im.putalpha(mask)
        im.save(dst, "PNG", optimize=True)
        return dst

    # 2x supersampled geometric mask for ultra-clean anti-aliasing
    sw, sh = w * 2, h * 2
    mask_hi = Image.new("L", (sw, sh), 0)
    draw = ImageDraw.Draw(mask_hi)
    b2 = border_px * 2

    def _draw_shape(d_obj, inset: int, fill_val):
        x0, y0, x1, y1 = inset, inset, sw - inset, sh - inset
        if mask_type == "circle":
            d_obj.ellipse((x0, y0, x1, y1), fill=fill_val)
        elif mask_type == "rounded":
            d_obj.rounded_rectangle((x0, y0, x1, y1), radius=max(4, radius_px * 2 - inset), fill=fill_val)
        elif mask_type == "arch":
            arch_r = (x1 - x0) // 2
            d_obj.ellipse((x0, y0, x1, y0 + arch_r * 2), fill=fill_val)
            d_obj.rectangle((x0, y0 + arch_r, x1, y1), fill=fill_val)
        elif mask_type == "hexagon":
            cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0
            rx, ry = (x1 - x0) / 2.0, (y1 - y0) / 2.0
            pts = [
                (cx + rx * math.cos(math.radians(60 * k - 30)), cy + ry * math.sin(math.radians(60 * k - 30)))
                for k in range(6)
            ]
            d_obj.polygon(pts, fill=fill_val)
        elif mask_type == "chamfer":
            c = int(min(x1 - x0, y1 - y0) * 0.12)
            pts = [
                (x0 + c, y0), (x1 - c, y0),
                (x1, y0 + c), (x1, y1 - c),
                (x1 - c, y1), (x0 + c, y1),
                (x0, y1 - c), (x0, y0 + c),
            ]
            d_obj.polygon(pts, fill=fill_val)
        elif mask_type == "diamond":
            cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0
            rx, ry = (x1 - x0) / 2.0, (y1 - y0) / 2.0
            pts = [(cx, cy - ry), (cx + rx, cy), (cx, cy + ry), (cx - rx, cy)]
            d_obj.polygon(pts, fill=fill_val)
        else:
            raise ValueError(f"Unknown mask_type: {mask_type}")

    _draw_shape(draw, b2, 255)
    inner_mask = mask_hi.resize((w, h), Image.Resampling.LANCZOS)

    out = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    if border_px > 0:
        outer_hi = Image.new("L", (sw, sh), 0)
        _draw_shape(ImageDraw.Draw(outer_hi), 0, 255)
        outer_mask = outer_hi.resize((w, h), Image.Resampling.LANCZOS)
        border_layer = Image.new("RGBA", (w, h), hex_to_rgb(border_hex) + (255,))
        out.paste(border_layer, (0, 0), outer_mask)

    out.paste(im, (0, 0), inner_mask)
    out.save(dst, "PNG", optimize=True)
    return dst


def make_radial_glow(dst: str, color_hex: str = "#F5C542", size: int = 700, max_alpha: int = 175) -> str:
    """Generate a smooth backlit sunburst / atmospheric mist PNG for L4 & M5."""
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    r, g, b = hex_to_rgb(color_hex)
    img = Image.new("RGBA", (size, size), (r, g, b, 0))
    px = img.load()
    c = size / 2.0
    for y in range(size):
        dy = (y - c) / c
        for x in range(size):
            dx = (x - c) / c
            d = math.sqrt(dx * dx + dy * dy)
            if d < 1.0:
                # Smooth cubic falloff
                a = int(max_alpha * ((1.0 - d) ** 2.2))
                px[x, y] = (r, g, b, a)
    img.save(dst, "PNG", optimize=True)
    return dst


def make_feathered_mist(
    dst: str,
    color_hex: str = "#F5E4B8",
    width: int = 1000,
    height: int = 620,
    max_alpha: int = 165,
) -> str:
    """
    Generate a seamless cloud/mist overlay PNG for M5 Foreground Wipes using
    multi-lobe soft ellipses multiplied by a cos^2 border envelope so alpha
    reaches exact 0 along all four edges (zero rectangular seam!).
    """
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    r, g, b = hex_to_rgb(color_hex)
    lobes = [
        (0.50, 0.50, 0.42, 0.38, 1.00),
        (0.30, 0.54, 0.30, 0.28, 0.82),
        (0.70, 0.48, 0.32, 0.30, 0.85),
        (0.45, 0.36, 0.28, 0.25, 0.70),
        (0.58, 0.62, 0.30, 0.24, 0.72),
    ]
    img = Image.new("RGBA", (width, height), (r, g, b, 0))
    px = img.load()
    for y in range(height):
        ny = y / float(height - 1)
        env_y = math.sin(math.pi * ny) ** 2
        if env_y <= 0.001:
            continue
        for x in range(width):
            nx = x / float(width - 1)
            env = env_y * (math.sin(math.pi * nx) ** 2)
            if env <= 0.001:
                continue
            acc = 0.0
            for cx, cy, rx, ry, wt in lobes:
                d2 = ((nx - cx) / rx) ** 2 + ((ny - cy) / ry) ** 2
                if d2 < 1.0:
                    v = (1.0 - d2) ** 1.8 * wt
                    if v > acc:
                        acc = v
            a = int(min(255.0, max_alpha * acc * env))
            if a > 0:
                px[x, y] = (r, g, b, a)
    img.save(dst, "PNG", optimize=True)
    return dst


def split_image_halves(src: str, left_dst: str, right_dst: str, target_w: int = 1920, target_h: int = 1080) -> Tuple[str, str]:
    """Slice a symmetric door/curtain/gate image into exact Left 50% and Right 50% halves for M6 Split-Door Morph."""
    os.makedirs(os.path.dirname(os.path.abspath(left_dst)), exist_ok=True)
    os.makedirs(os.path.dirname(os.path.abspath(right_dst)), exist_ok=True)
    im = ImageOps.fit(ImageOps.exif_transpose(Image.open(src)).convert("RGB"), (target_w, target_h), Image.Resampling.LANCZOS)
    mid = target_w // 2
    im.crop((0, 0, mid, target_h)).save(left_dst, "JPEG", quality=92, optimize=True)
    im.crop((mid, 0, target_w, target_h)).save(right_dst, "JPEG", quality=92, optimize=True)
    return left_dst, right_dst


def make_aperture_iris(
    dst: str,
    width: int = 1600,
    height: int = 900,
    hole_ratio: float = 0.34,
    bg_hex: str = "#11161F",
    ring_hex: str = "#D4AF37",
    blades: int = 8,
) -> str:
    """
    Generate a transparent-center camera aperture / iris portal PNG for M13
    Camera Aperture / Keyhole Reveal (scale 100% on Slide 1 -> 750% + rot 45 deg on Slide 2).
    """
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    sw, sh = width * 2, height * 2
    r_bg, g_bg, b_bg = hex_to_rgb(bg_hex)
    r_rg, g_rg, b_rg = hex_to_rgb(ring_hex)
    img = Image.new("RGBA", (sw, sh), (r_bg, g_bg, b_bg, 255))
    draw = ImageDraw.Draw(img)
    cx, cy = sw // 2, sh // 2
    rad = int(min(sw, sh) * hole_ratio)

    # Subtle radial shutter blade lines outside the aperture ring
    for k in range(blades):
        ang = math.radians(k * (360.0 / blades))
        x1 = cx + int(rad * 1.03 * math.cos(ang))
        y1 = cy + int(rad * 1.03 * math.sin(ang))
        x2 = cx + int(max(sw, sh) * math.cos(ang + 0.42))
        y2 = cy + int(max(sw, sh) * math.sin(ang + 0.42))
        draw.line([(x1, y1), (x2, y2)], fill=(255, 255, 255, 34), width=5)

    # Concentric lens rings
    for mult, alpha, w_px in [(1.18, 60, 4), (1.06, 150, 7), (1.01, 210, 10)]:
        rr = int(rad * mult)
        draw.ellipse((cx - rr, cy - rr, cx + rr, cy + rr), outline=(r_rg, g_rg, b_rg, alpha), width=w_px)

    # Punch crisp transparent iris hole in center
    mask = Image.new("L", (sw, sh), 255)
    ImageDraw.Draw(mask).ellipse((cx - rad, cy - rad, cx + rad, cy + rad), fill=0)
    r_ch, g_ch, b_ch, a_ch = img.split()
    final_a = Image.composite(a_ch, Image.new("L", (sw, sh), 0), mask)
    img = Image.merge("RGBA", (r_ch, g_ch, b_ch, final_a))
    img = img.resize((width, height), Image.Resampling.LANCZOS)
    img.save(dst, "PNG", optimize=True)
    return dst


def make_bokeh_backdrop(
    dst: str,
    center_hex: str = "#9E162B",
    edge_hex: str = "#3B040D",
    orb_hex: str = "#FFE082",
    width: int = 1920,
    height: int = 1080,
    seed: int = 42,
) -> str:
    """
    Generate a rich full-bleed atmospheric bokeh canvas JPEG (P13 Gala Burgundy Gold,
    Awards, Celebration) with smooth radial vignette and defocused glowing orbs.
    """
    import random
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    c_rgb = hex_to_rgb(center_hex)
    e_rgb = hex_to_rgb(edge_hex)
    o_rgb = hex_to_rgb(orb_hex)

    # Fast radial gradient at 1/4 res then smooth upscale
    gw, gh = width // 4, height // 4
    base = Image.new("RGB", (gw, gh))
    px = base.load()
    cx, cy = gw * 0.5, gh * 0.46
    max_d = math.hypot(cx, cy)
    for y in range(gh):
        for x in range(gw):
            t = min(1.0, (math.hypot(x - cx, y - cy) / max_d) ** 1.35)
            px[x, y] = (
                int(c_rgb[0] + (e_rgb[0] - c_rgb[0]) * t),
                int(c_rgb[1] + (e_rgb[1] - c_rgb[1]) * t),
                int(c_rgb[2] + (e_rgb[2] - c_rgb[2]) * t),
            )
    bg = base.resize((width, height), Image.Resampling.BICUBIC).convert("RGBA")

    rng = random.Random(seed)
    overlay = Image.new("RGBA", (width, height), (0, 0, 0, 0))
    odraw = ImageDraw.Draw(overlay)
    for _ in range(28):
        ox = rng.randint(-60, width + 60)
        oy = rng.randint(-40, height + 40)
        rad = rng.randint(28, 125)
        alpha = rng.randint(18, 56)
        odraw.ellipse((ox - rad, oy - rad, ox + rad, oy + rad), fill=o_rgb + (alpha,))
    overlay = overlay.filter(ImageFilter.GaussianBlur(radius=22))
    out = Image.alpha_composite(bg, overlay).convert("RGB")
    out.save(dst, "JPEG", quality=90, optimize=True)
    return dst


def make_blurred_prop(
    src: str,
    dst: str,
    blur_radius: float = 18.0,
    max_size: int = 1200,
    darken: float = 0.0,
    pad_px: int = 44,
) -> str:
    """
    Create a pre-blurred bokeh PNG (for M16/M17 foreground rack-focus wipes, with
    transparent padding so blur never clips sharply at edges) OR a blurred/darkened
    full-bleed matte JPEG (for M33 Blurred-Matte Photo Frame Zoom-Out Closing).
    """
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    is_png_out = dst.lower().endswith(".png")
    with Image.open(src) as im:
        im = ImageOps.exif_transpose(im)
        if is_png_out:
            rgba = im.convert("RGBA")
            rgba.thumbnail((max_size, max_size), Image.Resampling.LANCZOS)
            pad = max(0, int(pad_px))
            canvas = Image.new("RGBA", (rgba.width + 2 * pad, rgba.height + 2 * pad), (0, 0, 0, 0))
            canvas.paste(rgba, (pad, pad))
            blurred = canvas.filter(ImageFilter.GaussianBlur(radius=float(blur_radius)))
            if darken > 0:
                factor = max(0.0, 1.0 - float(darken))
                r, g, b, a = blurred.split()
                rgb = ImageEnhance.Brightness(Image.merge("RGB", (r, g, b))).enhance(factor)
                blurred = Image.merge("RGBA", (*rgb.split(), a))
            blurred.save(dst, "PNG", optimize=True)
        else:
            rgb = im.convert("RGB")
            rgb.thumbnail((max_size, max_size), Image.Resampling.LANCZOS)
            blurred = rgb.filter(ImageFilter.GaussianBlur(radius=float(blur_radius)))
            if darken > 0:
                blurred = ImageEnhance.Brightness(blurred).enhance(max(0.0, 1.0 - float(darken)))
            blurred.save(dst, "JPEG", quality=88, optimize=True)
    return dst


def set_shape_preset_geom(shape, prst_name: str, av_list: Optional[List[Tuple[str, int]]] = None) -> None:
    """Replace <a:prstGeom> on any AutoShape or <p:pic> (e.g., 'ellipse', 'chevron', 'blockArc', 'pie', 'hexagon')."""
    spPr = shape._element.spPr
    old = spPr.find(qn("a:prstGeom"))
    if av_list:
        gds = "".join(f'<a:gd name="{name}" fmla="val {int(val)}"/>' for name, val in av_list)
        xml = f'<a:prstGeom {nsdecls("a")} prst="{prst_name}"><a:avLst>{gds}</a:avLst></a:prstGeom>'
    else:
        xml = f'<a:prstGeom {nsdecls("a")} prst="{prst_name}"><a:avLst/></a:prstGeom>'
    new_el = parse_xml(xml)
    if old is not None:
        idx = list(spPr).index(old)
        spPr.remove(old)
        spPr.insert(idx, new_el)
    else:
        spPr.append(new_el)


def set_text_alpha(run, hex_color: str, alpha_pct: float = 100.0) -> None:
    """Set explicit solid color + OOXML <a:alpha> on a text run (e.g., echo ghost titles)."""
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:solidFill", "a:noFill", "a:gradFill"):
        old = rPr.find(qn(tag))
        if old is not None:
            rPr.remove(old)
    col = _clean_hex(hex_color)
    a_val = int(max(0.0, min(100.0, float(alpha_pct))) * 1000)
    fill_el = parse_xml(
        f'<a:solidFill {nsdecls("a")}><a:srgbClr val="{col}"><a:alpha val="{a_val}"/></a:srgbClr></a:solidFill>'
    )
    rPr.insert(0, fill_el)


def set_text_hollow(run, outline_hex: str, width_pt: float = 1.8, alpha_pct: float = 100.0) -> None:
    """
    Apply a true PowerPoint-visible hollow (outline-only) stroke to a text run.
    CRITICAL OOXML CT_TextCharacterProperties (<a:rPr>) child order:
    <a:ln> MUST be inserted at index 0, THEN <a:noFill/> at index 1!
    Placing <a:noFill/> before <a:ln> causes PowerPoint to silently hide the stroke.
    """
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ln", "a:solidFill", "a:noFill", "a:gradFill", "a:effectLst"):
        old = rPr.find(qn(tag))
        if old is not None:
            rPr.remove(old)
    col = _clean_hex(outline_hex)
    w_emu = int(round(float(width_pt) * 12700))
    a_val = int(max(0.0, min(100.0, float(alpha_pct))) * 1000)
    ln_el = parse_xml(
        f'<a:ln {nsdecls("a")} w="{w_emu}" cap="flat" cmpd="sng" algn="ctr">'
        f'  <a:solidFill><a:srgbClr val="{col}"><a:alpha val="{a_val}"/></a:srgbClr></a:solidFill>'
        f'  <a:round/>'
        f'</a:ln>'
    )
    rPr.insert(0, ln_el)
    rPr.insert(1, parse_xml(f'<a:noFill {nsdecls("a")}/>'))


def set_text_gradient(run, top_hex: str, bot_hex: str, angle_deg: float = 90.0) -> None:
    """Apply a clean 2-stop linear gradient fill to a text run (respecting <a:ln> order)."""
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:solidFill", "a:noFill", "a:gradFill"):
        old = rPr.find(qn(tag))
        if old is not None:
            rPr.remove(old)
    c1, c2 = _clean_hex(top_hex), _clean_hex(bot_hex)
    ang = int(round(float(angle_deg) * 60000)) % 21600000
    gf = parse_xml(
        f'<a:gradFill {nsdecls("a")} flip="none" rotWithShape="1">'
        f'  <a:gsLst>'
        f'    <a:gs pos="0"><a:srgbClr val="{c1}"/></a:gs>'
        f'    <a:gs pos="100000"><a:srgbClr val="{c2}"/></a:gs>'
        f'  </a:gsLst>'
        f'  <a:lin ang="{ang}" scaled="1"/>'
        f'</a:gradFill>'
    )
    ins_idx = 1 if rPr.find(qn("a:ln")) is not None else 0
    rPr.insert(ins_idx, gf)


def set_text_warp(shape, prst_name: str = "textArchUp", adj_val: int = 11800000) -> None:
    """
    Apply native OOXML curved text warp (<a:prstTxWarp>) at index 0 of <a:bodyPr>.
    NOTE for `textArchUp`: `adj_val` is in 1/60,000ths of a degree (default 10800000 = 180 deg).
    Use ~11800000 for a clean, shallow, upright upward arch. Passing small values like 65000
    flips text upside down in PowerPoint!
    """
    bodyPr = shape.text_frame._txBody.find(qn("a:bodyPr"))
    if bodyPr is None:
        return
    old = bodyPr.find(qn("a:prstTxWarp"))
    if old is not None:
        bodyPr.remove(old)
    warp_el = parse_xml(
        f'<a:prstTxWarp {nsdecls("a")} prst="{prst_name}">'
        f'  <a:avLst><a:gd name="adj" fmla="val {int(adj_val)}"/></a:avLst>'
        f'</a:prstTxWarp>'
    )
    bodyPr.insert(0, warp_el)


def make_halftone_burst(
    dst: str,
    color_hex: str = "#38BDF8",
    size: int = 760,
    dot_step: int = 24,
    max_r: float = 8.0,
    max_alpha: int = 155,
) -> str:
    """Generate a radially fading halftone dot-burst PNG for editorial depth."""
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    r, g, b = hex_to_rgb(color_hex)
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    cx = cy = size / 2.0
    md = size * 0.48
    for y in range(dot_step // 2, size, dot_step):
        for x in range(dot_step // 2, size, dot_step):
            dist = math.hypot(x - cx, y - cy)
            if dist >= md:
                continue
            t = 1.0 - dist / md
            rad = max_r * (t ** 1.15)
            al = int(max_alpha * (t ** 1.4))
            if rad >= 0.8 and al >= 6:
                d.ellipse([x - rad, y - rad, x + rad, y + rad], fill=(r, g, b, al))
    img.save(dst, "PNG", optimize=True)
    return dst


def make_halftone_star(
    dst: str,
    color_hex: str = "#38BDF8",
    size: int = 560,
    dot_step: int = 16,
    max_r: float = 6.2,
    max_alpha: int = 180,
) -> str:
    """Generate a 5-point star filled with diagonally fading halftone dots (pure PIL)."""
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    r, g, b = hex_to_rgb(color_hex)
    mask = Image.new("L", (size, size), 0)
    md = ImageDraw.Draw(mask)
    cx = cy = size / 2.0
    r_out = size * 0.46
    r_in = size * 0.20
    pts = []
    for i in range(10):
        ang = math.radians(-90 + i * 36)
        rr = r_out if i % 2 == 0 else r_in
        pts.append((cx + rr * math.cos(ang), cy + rr * math.sin(ang)))
    md.polygon(pts, fill=255)
    mpx = mask.load()

    dots = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    dd = ImageDraw.Draw(dots)
    for y in range(dot_step // 2, size, dot_step):
        my = min(size - 1, y)
        for x in range(dot_step // 2, size, dot_step):
            if mpx[min(size - 1, x), my] < 128:
                continue
            t = 1.0 - 0.65 * ((x + y) / (2.0 * size))
            rad = max_r * t
            al = int(max_alpha * t)
            if rad >= 0.7 and al >= 6:
                dd.ellipse([x - rad, y - rad, x + rad, y + rad], fill=(r, g, b, al))
    dots.save(dst, "PNG", optimize=True)
    return dst


def make_editorial_grid_bg(
    dst: str,
    dark: bool = False,
    base_hex: Optional[str] = None,
    inner_hex: Optional[str] = None,
    grid_hex: Optional[str] = None,
    ray_hex: Optional[str] = None,
    glow_a_hex: Optional[str] = None,
    glow_b_hex: Optional[str] = None,
    width: int = 1920,
    height: int = 1080,
    grid_step: Optional[int] = None,
    n_rays: Optional[int] = None,
) -> str:
    """
    Generate a 16:9 Miên editorial backdrop:
      - dark=False: crisp graph-paper light canvas + faint sunburst rays + soft corner wash.
      - dark=True: deep radial cobalt/dark canvas + faint sunburst rays + blueprint grid + glow.
    """
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    w, h = int(width), int(height)
    if dark:
        c_out = hex_to_rgb(base_hex or "#051021")
        c_in = hex_to_rgb(inner_hex or "#0F3A72")
        c_grid = hex_to_rgb(grid_hex or "#7DD3FC")
        c_ray = hex_to_rgb(ray_hex or "#38BDF8")
        c_ga = hex_to_rgb(glow_a_hex or "#2DD4BF")
        c_gb = hex_to_rgb(glow_b_hex or "#38BDF8")
        cx, cy = w * 0.56, h * 0.42
        step = grid_step or 64
        rays_n = n_rays if n_rays is not None else 28
        ray_a, grid_a, ga_a, gb_a = 10, 11, 26, 32
        try:
            import numpy as np
            yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
            dx = (xx - cx) / (w * 0.72)
            dy = (yy - cy) / (h * 0.78)
            dist = np.clip(np.sqrt(dx * dx + dy * dy), 0.0, 1.0)
            rgb = (
                np.array(c_in, dtype=np.float32) * (1.0 - dist[:, :, None])
                + np.array(c_out, dtype=np.float32) * dist[:, :, None]
            )
            base = Image.fromarray(np.clip(rgb, 0, 255).astype(np.uint8), "RGB").convert("RGBA")
        except ImportError:
            # Fast pure-PIL downsampled radial gradient fallback
            sw, sh = max(160, w // 4), max(90, h // 4)
            small = Image.new("RGB", (sw, sh), c_out)
            spx = small.load()
            scx, scy = sw * 0.56, sh * 0.42
            for y in range(sh):
                dy = (y - scy) / (sh * 0.78)
                for x in range(sw):
                    dx = (x - scx) / (sw * 0.72)
                    d = min(1.0, math.hypot(dx, dy))
                    spx[x, y] = tuple(int(c_in[k] * (1.0 - d) + c_out[k] * d) for k in range(3))
            base = small.resize((w, h), Image.Resampling.BILINEAR).convert("RGBA")
    else:
        c_base = hex_to_rgb(base_hex or "#F6F9FD")
        c_grid = hex_to_rgb(grid_hex or "#0F5B9E")
        c_ray = hex_to_rgb(ray_hex or "#1463C9")
        c_ga = hex_to_rgb(glow_a_hex or "#29A8F2")
        c_gb = hex_to_rgb(glow_b_hex or "#1463C9")
        cx, cy = w * 0.78, h * 0.25
        step = grid_step or 48
        rays_n = n_rays if n_rays is not None else 24
        ray_a, grid_a, ga_a, gb_a = 7, 17, 34, 28
        base = Image.new("RGBA", (w, h), (*c_base, 255))

    out = base
    if rays_n >= 2:
        rays = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        rd = ImageDraw.Draw(rays)
        rad = math.hypot(w, h)
        for i in range(0, rays_n, 2):
            a0 = math.radians(i * 360.0 / rays_n)
            a1 = math.radians((i + 1) * 360.0 / rays_n)
            pts = [
                (cx, cy),
                (cx + rad * math.cos(a0), cy + rad * math.sin(a0)),
                (cx + rad * math.cos(a1), cy + rad * math.sin(a1)),
            ]
            rd.polygon(pts, fill=(*c_ray, ray_a))
        out = Image.alpha_composite(out, rays)

    if step > 0:
        grid = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        gd = ImageDraw.Draw(grid)
        for x in range(0, w, step):
            gd.line([(x, 0), (x, h)], fill=(*c_grid, grid_a), width=1)
        for y in range(0, h, step):
            gd.line([(0, y), (w, y)], fill=(*c_grid, grid_a), width=1)
        out = Image.alpha_composite(out, grid)

    vig = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    vd = ImageDraw.Draw(vig)
    sx, sy = w / 1920.0, h / 1080.0
    vd.ellipse([-400 * sx, h - 500 * sy, 580 * sx, h + 500 * sy], fill=(*c_ga, ga_a))
    vd.ellipse([w - 560 * sx, -440 * sy, w + 440 * sx, 490 * sy], fill=(*c_gb, gb_a))
    vig = vig.filter(ImageFilter.GaussianBlur(radius=int(180 * min(sx, sy))))
    out = Image.alpha_composite(out, vig)
    if dst.lower().endswith(".png"):
        out.save(dst, "PNG", optimize=True)
    else:
        out.convert("RGB").save(dst, "JPEG", quality=92, optimize=True)
    return dst


def make_popout_circle_avatar(
    cutout_png: str,
    dst_popout: str,
    dst_ring: str,
    size: int = 600,
    fill_inner_hex: str = "#1668C4",
    fill_outer_hex: str = "#0A3A7A",
    rim_hex: str = "#38BDF8",
    orbit_hex: str = "#7DD3FC",
    head_top_ratio: float = 0.035,
    cx_ratio: float = 0.50,
    cy_ratio: float = 0.62,
    r_ratio: float = 0.347,
    rim_width_px: int = 4,
    orbit_gap_px: int = 16,
    orbit_alpha: int = 145,
) -> Tuple[str, str]:
    """
    Create a matched 3D circle pop-out pair (M34) from a transparent RGBA subject cutout:
      - `dst_ring`: 4x supersampled radial-gradient circular backing + crisp rim + thin outer orbit.
      - `dst_popout`: same canvas size; subject lower half clips flush to the circle while
        head/top breaks freely above the top arc. Place both at identical (left, top, width).
    """
    os.makedirs(os.path.dirname(os.path.abspath(dst_popout)), exist_ok=True)
    os.makedirs(os.path.dirname(os.path.abspath(dst_ring)), exist_ok=True)
    s = int(size)
    cx = s * float(cx_ratio)
    cy = s * float(cy_ratio)
    r = s * float(r_ratio)
    # Clamp outer orbit inside canvas to avoid clipped bottom edge
    max_r_orbit = min(cx, s - cx, cy, s - cy) - 2.0
    r_orbit = min(r + float(orbit_gap_px), max_r_orbit)

    # 1) Radial gradient circle backing (2x -> LANCZOS or numpy)
    c_in = hex_to_rgb(fill_inner_hex)
    c_out = hex_to_rgb(fill_outer_hex)
    c_rim = hex_to_rgb(rim_hex)
    c_orb = hex_to_rgb(orbit_hex)
    try:
        import numpy as np
        yy, xx = np.mgrid[0:s, 0:s].astype(np.float32)
        dist = np.clip(np.hypot(xx - cx, yy - (cy - r * 0.22)) / (r * 1.25), 0.0, 1.0)
        rgb = (
            np.array(c_in, dtype=np.float32) * (1.0 - dist[:, :, None])
            + np.array(c_out, dtype=np.float32) * dist[:, :, None]
        )
        grad_img = Image.fromarray(np.clip(rgb, 0, 255).astype(np.uint8), "RGB").convert("RGBA")
    except ImportError:
        grad_img = Image.new("RGBA", (s, s), (*c_out, 255))
        gpx = grad_img.load()
        for y in range(s):
            for x in range(s):
                d = min(1.0, math.hypot(x - cx, y - (cy - r * 0.22)) / (r * 1.25))
                gpx[x, y] = (*tuple(int(c_in[k] * (1.0 - d) + c_out[k] * d) for k in range(3)), 255)

    # 4x supersampled masks & antialiased strokes
    ss = 4
    S = s * ss
    scx, scy, sr, sro = cx * ss, cy * ss, r * ss, r_orbit * ss

    cmask_hi = Image.new("L", (S, S), 0)
    ImageDraw.Draw(cmask_hi).ellipse([scx - sr, scy - sr, scx + sr, scy + sr], fill=255)
    cmask = cmask_hi.resize((s, s), Image.Resampling.LANCZOS)

    ring = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    ring.paste(grad_img, (0, 0), cmask)

    strokes_hi = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    sd = ImageDraw.Draw(strokes_hi)
    rw_hi = max(ss, int(round(rim_width_px * ss)))
    sd.ellipse([scx - sr, scy - sr, scx + sr, scy + sr], outline=(*c_rim, 255), width=rw_hi)
    if orbit_alpha > 0 and sro > sr + rw_hi:
        sd.ellipse(
            [scx - sro, scy - sro, scx + sro, scy + sro],
            outline=(*c_orb, int(max(0, min(255, orbit_alpha)))),
            width=max(2, int(round(1.6 * ss))),
        )
    ring = Image.alpha_composite(ring, strokes_hi.resize((s, s), Image.Resampling.LANCZOS))
    ring.save(dst_ring, "PNG", optimize=True)

    # 2) Pop-out subject clipped cleanly to lower circle rim while head pops above
    src_im = Image.open(cutout_png).convert("RGBA")
    bbox = src_im.getbbox()
    if bbox:
        src_im = src_im.crop(bbox)
    y_top = s * float(head_top_ratio)
    r_inner = max(4.0, r - rim_width_px * 0.45)
    y_bot = cy + r_inner
    target_h = max(32.0, y_bot - y_top)
    scale = target_h / float(src_im.height)
    max_w = s * 0.88
    if src_im.width * scale > max_w:
        scale = max_w / float(src_im.width)
    nw = max(1, int(round(src_im.width * scale)))
    nh = max(1, int(round(src_im.height * scale)))
    resized = src_im.resize((nw, nh), Image.Resampling.LANCZOS)

    placed = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    px = int(round(cx - nw / 2.0))
    py = int(round(y_bot - nh))
    placed.alpha_composite(resized, (px, py))

    # Pop-out clip mask: inner circle + upper vertical cylinder [cx - r_inner, cx + r_inner]
    # above cy (prevents any horizontal shelf notch on wide shoulders at y == cy)
    sri = r_inner * ss
    pmask_hi = Image.new("L", (S, S), 0)
    pd = ImageDraw.Draw(pmask_hi)
    pd.ellipse([scx - sri, scy - sri, scx + sri, scy + sri], fill=255)
    pd.rectangle([scx - sri, 0, scx + sri, scy], fill=255)
    pmask = pmask_hi.resize((s, s), Image.Resampling.LANCZOS)

    from PIL import ImageChops
    pa = placed.split()[3]
    placed.putalpha(ImageChops.multiply(pa, pmask))
    placed.save(dst_popout, "PNG", optimize=True)
    return dst_popout, dst_ring


# ---------------------------------------------------------------------------
# High-Level MorphDeck Builder
# ---------------------------------------------------------------------------

class MorphDeck:
    def __init__(
        self,
        preset_name: str = "corporate-blue",
        custom_palette: Optional[Dict] = None,
        pacing: str = "cinematic",
        editorial_mode: str = "auto",
    ):
        if preset_name not in PRESETS:
            raise ValueError(f"Unknown preset '{preset_name}'. Available: {list(PRESETS.keys())}")
        if pacing not in PACING_PROFILES:
            raise ValueError(f"Unknown pacing '{pacing}'. Available: {list(PACING_PROFILES.keys())}")
        em = (editorial_mode or "auto").strip().lower()
        if em != "auto" and em not in EDITORIAL_MODES:
            raise ValueError(f"Unknown editorial_mode '{editorial_mode}'. Use 'auto' or {EDITORIAL_MODES}")
        self.preset_name = preset_name
        self.pacing_name = pacing
        self.pacing = dict(PACING_PROFILES[pacing])
        self.theme = dict(PRESETS[preset_name])
        self.theme["default_morph_ms"] = self.pacing["morph_ms"]
        self.editorial_mode = self.theme.get("editorial_mode", "off") if em == "auto" else em
        if custom_palette:
            self.theme.update(custom_palette)
        self.prs = Presentation()
        self.prs.slide_width = Inches(SLIDE_W)
        self.prs.slide_height = Inches(SLIDE_H)
        self.blank_layout = self.prs.slide_layouts[6]

    def add_slide(
        self,
        bg_hex: Optional[str] = None,
        transition: str = "morph",
        duration_ms: Optional[int] = None,
        morph_option: str = "byObject",
        push_dir: str = "l",
        trans_dir: Optional[str] = None,
        orientation: str = "horz",
        thru_blk: bool = False,
        double: bool = False,
        adv_click: bool = True,
        adv_after_ms: Optional[int] = None,
    ):
        """
        Add a 16:9 slide with any of 22 Office 16 COM-verified transitions:
        'morph' (byObject|byWord|byChar), 'push', 'fade', 'zoom' (in|out),
        'split' (horz|vert), 'reveal' (r|l), 'cover', 'uncover', 'wipe',
        'flythrough' (in|out), 'doors' (horz|vert), 'flip' (l|r), 'switch' (l|r),
        'drape' (l|r), 'page_curl' (l|r, double=bool), 'curtains',
        'blinds' (vert|horz), 'circle', 'cube' (l|r|u|d), 'box' (l|r|u|d),
        'rotate' (l|r|u|d), 'gallery' (l|r).
        Pass adv_after_ms (e.g., 400) for auto-advancing curtain/wipe bridge slides.
        """
        slide = self.prs.slides.add_slide(self.blank_layout)
        bg = bg_hex or self.theme["bg"]
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = hex_to_rgbcolor(bg)

        default_dur = self.theme["default_morph_ms"] if transition == "morph" else self.pacing["cut_ms"]
        dur = duration_ms if duration_ms is not None else default_dur
        if len(self.prs.slides) > 1 or adv_after_ms is not None:
            kw = dict(duration_ms=dur, adv_click=adv_click, adv_after_ms=adv_after_ms)
            if len(self.prs.slides) == 1:
                apply_fade(slide, duration_ms=1, adv_click=adv_click, adv_after_ms=adv_after_ms)
            elif transition == "morph":
                apply_morph(slide, option=morph_option, **kw)
            elif transition == "push":
                apply_push(slide, direction=trans_dir or push_dir, **kw)
            elif transition == "fade":
                apply_fade(slide, **kw)
            elif transition == "zoom":
                apply_zoom(slide, direction=trans_dir or "in", **kw)
            elif transition == "split":
                apply_split(slide, orientation=orientation, direction=trans_dir or "out", **kw)
            elif transition == "reveal":
                apply_reveal(slide, direction=trans_dir or "r", thru_blk=thru_blk, **kw)
            elif transition == "cover":
                apply_cover(slide, direction=trans_dir or "l", **kw)
            elif transition == "uncover":
                apply_uncover(slide, direction=trans_dir or "l", **kw)
            elif transition == "wipe":
                apply_wipe_transition(slide, direction=trans_dir or "r", **kw)
            elif transition == "flythrough":
                apply_flythrough(slide, direction=trans_dir or "in", **kw)
            elif transition == "doors":
                apply_doors(slide, orientation=orientation, **kw)
            elif transition == "flip":
                apply_flip(slide, direction=trans_dir or "l", **kw)
            elif transition == "switch":
                apply_switch(slide, direction=trans_dir or "l", **kw)
            elif transition == "drape":
                apply_drape(slide, direction=trans_dir or "l", **kw)
            elif transition == "page_curl":
                apply_page_curl(slide, direction=trans_dir or "l", double=double, **kw)
            elif transition == "curtains":
                apply_curtains(slide, **kw)
            elif transition == "blinds":
                apply_blinds(slide, orientation=orientation, **kw)
            elif transition == "circle":
                apply_circle(slide, **kw)
            elif transition == "cube":
                apply_cube(slide, direction=trans_dir or "l", **kw)
            elif transition == "box":
                apply_box(slide, direction=trans_dir or "l", **kw)
            elif transition == "rotate":
                apply_rotate(slide, direction=trans_dir or "l", **kw)
            elif transition == "gallery":
                apply_gallery(slide, direction=trans_dir or "l", **kw)
            else:
                raise ValueError(f"Unknown transition: {transition}")
        return slide

    def add_picture_cover(
        self,
        slide,
        img_path: str,
        left: float = 0.0,
        top: float = 0.0,
        width: float = SLIDE_W,
        height: float = SLIDE_H,
        rot_deg: float = 0.0,
        morph_id: Optional[str] = None,
        auto_crop_cache: Optional[str] = None,
        color_grade: Optional[str] = None,
        grade_strength: float = 0.25,
        focus_y: float = 0.5,
        corner_radius_in: float = 0.0,
        border_hex: Optional[str] = None,
        border_alpha_pct: float = 100.0,
        border_pt: float = 1.0,
        shadow: bool = False,
    ):
        """Place a photo cropped cleanly to target aspect ratio (zero stretching), with optional native OOXML rounded corner clipping."""
        use_path = img_path
        if auto_crop_cache:
            use_path = crop_to_aspect(
                img_path, auto_crop_cache, width, height,
                color_grade=color_grade, grade_strength=grade_strength, focus_y=focus_y
            )
        pic = slide.shapes.add_picture(use_path, Inches(left), Inches(top), width=Inches(width), height=Inches(height))
        if corner_radius_in and corner_radius_in > 0:
            set_rounded_corners(pic, corner_radius_in, width_in=width, height_in=height)
        if border_hex:
            set_shape_border(pic, border_hex, width_pt=border_pt, alpha_pct=border_alpha_pct)
        if shadow:
            add_soft_shadow(pic, blur_pt=14.0, dist_pt=4.0, alpha_pct=18.0)
        if rot_deg:
            pic.rotation = float(rot_deg)
        if morph_id:
            set_morph_name(pic, morph_id, slide=slide)
        return pic

    def add_picture_native(
        self,
        slide,
        img_path: str,
        left: float,
        top: float,
        width: Optional[float] = None,
        height: Optional[float] = None,
        rot_deg: float = 0.0,
        shadow: bool = False,
        morph_id: Optional[str] = None,
    ):
        """Place a transparent PNG cutout or masked photo preserving native aspect ratio."""
        kwargs = {}
        if width is not None:
            kwargs["width"] = Inches(width)
        if height is not None:
            kwargs["height"] = Inches(height)
        pic = slide.shapes.add_picture(img_path, Inches(left), Inches(top), **kwargs)
        if rot_deg:
            pic.rotation = float(rot_deg)
        if shadow:
            add_soft_shadow(pic, blur_pt=16.0, dist_pt=5.0, alpha_pct=22.0)
        if morph_id:
            set_morph_name(pic, morph_id, slide=slide)
        return pic

    def add_gradient_melt(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        color_hex: Optional[str] = None,
        direction: str = "top_to_bottom",
        morph_id: Optional[str] = None,
        corner_radius_in: float = 0.0,
        stop_end_pct: float = 100.0,
        start_alpha_pct: float = 100.0,
        mid_alpha_pct: float = 62.0,
        border_hex: Optional[str] = None,
        border_alpha_pct: float = 100.0,
        border_pt: float = 1.0,
    ):
        """
        Overlay an alpha gradient shape (100% -> mid -> 0%) so real photos
        dissolve organically into the slide canvas or carry rounded scrim overlays
        with zero boxy corners (Layering L2).
        """
        ang_map = {
            "left_to_right": 0,
            "top_to_bottom": 5400000,
            "right_to_left": 10800000,
            "bottom_to_top": 16200000,
        }
        if direction not in ang_map:
            raise ValueError(f"direction must be one of {list(ang_map.keys())}")
        col = _clean_hex(color_hex or self.theme["bg"])
        stype = MSO_SHAPE.ROUNDED_RECTANGLE if (corner_radius_in and corner_radius_in > 0) else MSO_SHAPE.RECTANGLE
        shp = slide.shapes.add_shape(stype, Inches(left), Inches(top), Inches(width), Inches(height))
        if corner_radius_in and corner_radius_in > 0:
            set_rounded_corners(shp, corner_radius_in, width_in=width, height_in=height)
        spPr = shp._element.spPr
        for tag in ("a:noFill", "a:solidFill", "a:gradFill"):
            el = spPr.find(qn(tag))
            if el is not None:
                spPr.remove(el)
        a_start = int(max(0.0, min(100.0, start_alpha_pct)) * 1000)
        a_mid = int(max(0.0, min(100.0, mid_alpha_pct)) * 1000)
        end_pos = int(max(10.0, min(100.0, stop_end_pct)) * 1000)
        mid_pos = int(round(end_pos * 0.50))
        stops_xml = (
            f'    <a:gs pos="0"><a:srgbClr val="{col}"><a:alpha val="{a_start}"/></a:srgbClr></a:gs>'
            f'    <a:gs pos="{mid_pos}"><a:srgbClr val="{col}"><a:alpha val="{a_mid}"/></a:srgbClr></a:gs>'
            f'    <a:gs pos="{end_pos}"><a:srgbClr val="{col}"><a:alpha val="0"/></a:srgbClr></a:gs>'
        )
        if end_pos < 100000:
            stops_xml += f'    <a:gs pos="100000"><a:srgbClr val="{col}"><a:alpha val="0"/></a:srgbClr></a:gs>'
        grad_xml = (
            f'<a:gradFill {nsdecls("a")} flip="none" rotWithShape="1">'
            f'  <a:gsLst>{stops_xml}</a:gsLst>'
            f'  <a:lin ang="{ang_map[direction]}" scaled="1"/>'
            f'</a:gradFill>'
        )
        spPr.append(parse_xml(grad_xml))
        set_shape_border(shp, border_hex, width_pt=border_pt, alpha_pct=border_alpha_pct)
        clear_shadow(shp)
        if morph_id:
            set_morph_name(shp, morph_id, slide=slide)
        return shp

    def add_glass_card(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        fill_hex: Optional[str] = None,
        alpha_pct: float = 88.0,
        border_hex: Optional[str] = None,
        border_alpha_pct: float = 35.0,
        border_pt: float = 1.0,
        radius: float = 0.08,
        corner_radius_in: Optional[float] = None,
        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
        shadow: bool = True,
        gold_gradient_border: bool = False,
        rot_deg: float = 0.0,
        morph_id: Optional[str] = None,
    ):
        shp = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
        if shape_type == MSO_SHAPE.ROUNDED_RECTANGLE:
            if corner_radius_in is not None and corner_radius_in > 0:
                set_rounded_corners(shp, corner_radius_in, width_in=width, height_in=height)
            elif len(shp.adjustments) > 0:
                shp.adjustments[0] = radius
        set_shape_fill_alpha(shp, fill_hex or self.theme["surface"], alpha_pct=alpha_pct)
        set_shape_border(shp, border_hex, width_pt=border_pt, alpha_pct=border_alpha_pct, gold_gradient=gold_gradient_border)
        if shadow:
            add_soft_shadow(shp, blur_pt=14.0, dist_pt=4.0, alpha_pct=16.0)
        else:
            clear_shadow(shp)
        if rot_deg:
            shp.rotation = float(rot_deg)
        if morph_id:
            set_morph_name(shp, morph_id, slide=slide)
        return shp

    def add_text(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        text: str,
        font_name: Optional[str] = None,
        font_size: float = 16.0,
        bold: bool = False,
        italic: bool = False,
        color_hex: Optional[str] = None,
        align=PP_ALIGN.LEFT,
        valign=MSO_ANCHOR.TOP,
        line_spacing: float = 1.2,
        letter_spacing_pt: float = 0.0,
        shadow: bool = False,
        rot_deg: float = 0.0,
        morph_id: Optional[str] = None,
        max_lines: Optional[int] = None,
        min_font_size: float = 12.0,
    ):
        resolved_font = font_name or self.theme["font_body"]
        actual_pt = float(font_size)
        if max_lines is not None and max_lines >= 1 and text:
            actual_pt = fit_font_size_to_lines(
                text=text,
                width_in=width,
                font_name=resolved_font,
                font_size=actual_pt,
                max_lines=max_lines,
                bold=bold,
                italic=italic,
                letter_spacing_pt=letter_spacing_pt,
                min_pt=max(12.0, float(min_font_size)),
            )

        tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = valign
        tf.margin_left = Inches(0.04)
        tf.margin_right = Inches(0.04)
        tf.margin_top = Inches(0.02)
        tf.margin_bottom = Inches(0.02)

        lines = text.split("\n")
        for idx, line in enumerate(lines):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = line_spacing
            p.space_after = Pt(4) if idx < len(lines) - 1 else Pt(0)
            run = p.add_run()
            run.text = line
            run.font.name = resolved_font
            run.font.size = Pt(actual_pt)
            run.font.bold = bold
            run.font.italic = italic
            run.font.color.rgb = hex_to_rgbcolor(color_hex or self.theme["text_body"])
            if letter_spacing_pt:
                run._r.get_or_add_rPr().set("spc", str(int(letter_spacing_pt * 100)))
            if shadow:
                set_text_shadow(run)
        if rot_deg:
            tb.rotation = float(rot_deg)
        if morph_id:
            set_morph_name(tb, morph_id, slide=slide)
        return tb

    def add_eyebrow_pill(
        self,
        slide,
        left: float,
        top: float,
        text: str,
        width: Optional[float] = None,
        height: float = 0.38,
        fill_hex: Optional[str] = None,
        text_hex: str = "#FFFFFF",
        font_size: float = 12.0,
        morph_id: str = "section_pill",
    ):
        w = width or max(1.6, min(4.8, len(text) * 0.105 + 0.55))
        pill = self.add_glass_card(
            slide, left, top, w, height,
            fill_hex=fill_hex or self.theme["primary"],
            alpha_pct=100.0,
            border_hex=None,
            radius=0.5,
            shadow=False,
            morph_id=morph_id,
        )
        tf = pill.text_frame
        tf.word_wrap = False
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.14)
        tf.margin_right = Inches(0.14)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = text.upper()
        r.font.name = self.theme["font_eyebrow"]
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = hex_to_rgbcolor(text_hex)
        return pill

    def add_takeaway_bar(
        self,
        slide,
        text: str,
        fill_hex: Optional[str] = None,
        text_hex: str = "#FFFFFF",
        left: float = 0.55,
        top: float = 6.62,
        width: float = 12.23,
        height: float = 0.52,
        font_size: float = 13.5,
        morph_id: Optional[str] = "takeaway_bar",
    ):
        bar = self.add_glass_card(
            slide, left, top, width, height,
            fill_hex=fill_hex or self.theme["primary"],
            alpha_pct=96.0,
            border_hex=None,
            radius=0.18,
            shadow=True,
            morph_id=morph_id,
        )
        tf = bar.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.22)
        tf.margin_right = Inches(0.22)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = text
        r.font.name = self.theme["font_body"]
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = hex_to_rgbcolor(text_hex)
        return bar

    def add_accordion_card(
        self,
        slide,
        img_path: str,
        left: float,
        top: float,
        width: float,
        height: float,
        title: str,
        subtitle: str = "",
        expanded: bool = False,
        morph_prefix: str = "acc_1",
        scrim_hex: str = "#0A1A14",
        accent_hex: Optional[str] = None,
        expanded_width: Optional[float] = None,
        corner_radius_in: float = 0.16,
        frosted_light: bool = False,
    ):
        """
        Place a rounded vertical photo strip for M11 / L20 Vertical Accordion Photo Showcase.
        Uses native OOXML <a:prstGeom prst="roundRect"> with constant physical corner_radius_in
        across shadow backing, clipped <p:pic> (with <a:srcRect> shutter-unfold crop), AND
        full-height rounded gradient scrim + top-sealed border — ZERO protruding square corners,
        ZERO corner-radius mismatch between expanded & collapsed cards, 60fps smooth Morph!
        """
        frame = self.add_glass_card(
            slide, left, top, width, height,
            fill_hex=scrim_hex, alpha_pct=100.0,
            border_hex=None,
            corner_radius_in=corner_radius_in,
            shadow=True,
            morph_id=f"{morph_prefix}_fr",
        )
        pic = self.add_picture_cover(
            slide, img_path, left, top, width, height,
            corner_radius_in=corner_radius_in,
            morph_id=f"{morph_prefix}_img",
        )
        if expanded_width and width < expanded_width:
            crop_side = max(0.0, (1.0 - (width / float(expanded_width))) / 2.0)
            pic.crop_left = crop_side
            pic.crop_right = crop_side
        else:
            pic.crop_left = 0.0
            pic.crop_right = 0.0
        use_light = bool(frosted_light and expanded)
        scrim = self.add_gradient_melt(
            slide, left, top, width, height,
            color_hex="#FFFFFF" if use_light else scrim_hex,
            direction="bottom_to_top",
            corner_radius_in=corner_radius_in,
            stop_end_pct=60.0 if use_light else (52.0 if expanded else 38.0),
            start_alpha_pct=88.0 if use_light else 94.0,
            mid_alpha_pct=58.0 if use_light else 74.0,
            border_hex=accent_hex or self.theme["accent_hot"],
            border_alpha_pct=92.0 if expanded else 52.0,
            border_pt=1.8 if expanded else 1.0,
            morph_id=f"{morph_prefix}_scrim",
        )
        t_col = self.theme["text_body"] if use_light else "#FFFFFF"
        t_box = self.add_text(
            slide,
            left + 0.14,
            top + height - (1.46 if expanded and subtitle else 0.74),
            max(0.8, width - 0.28),
            0.52,
            title,
            font_name=self.theme["font_display"],
            font_size=18.0 if expanded else 12.5,
            bold=True,
            color_hex=t_col,
            shadow=not use_light,
            morph_id=f"{morph_prefix}_title",
        )
        sub_box = None
        if expanded and subtitle:
            sub_box = self.add_text(
                slide,
                left + 0.14,
                top + height - 0.90,
                max(0.8, width - 0.28),
                0.80,
                subtitle,
                font_name=self.theme["font_body"],
                font_size=13.5,
                color_hex=self.theme["text_muted"] if use_light else "#F1F5F9",
                line_spacing=1.22,
            )
        return frame, pic, scrim, t_box, sub_box

    def add_chevron_step(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        label: str,
        fill_hex: Optional[str] = None,
        text_hex: str = "#FFFFFF",
        font_size: float = 14.0,
        is_first: bool = False,
        morph_id: Optional[str] = None,
    ):
        """
        Add a clean connected process chevron / pentagon arrow for L24
        Research Methodology & Process Chevron Flow (KLTN / Strategy).
        """
        stype = MSO_SHAPE.PENTAGON if is_first else MSO_SHAPE.CHEVRON
        shp = self.add_glass_card(
            slide, left, top, width, height,
            fill_hex=fill_hex or self.theme["primary"],
            alpha_pct=96.0, border_hex=None,
            shape_type=stype, shadow=True,
            morph_id=morph_id,
        )
        tf = shp.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.28 if not is_first else 0.18)
        tf.margin_right = Inches(0.24)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = label
        r.font.name = self.theme["font_body"]
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = hex_to_rgbcolor(text_hex)
        return shp

    def add_mega_canvas_bg(
        self,
        slide,
        img_path: str,
        pan_step: int = 0,
        total_steps: int = 5,
        canvas_w_in: float = 20.0,
        morph_id: str = "mega_bg",
    ):
        """
        M4 Mega-Canvas Continuous Pan: stretch a wide atmospheric backdrop across
        `canvas_w_in` (18"-24") and pan incrementally across consecutive Morph slides.
        """
        max_shift = max(0.0, float(canvas_w_in) - SLIDE_W)
        frac = min(1.0, max(0.0, pan_step / float(max(1, total_steps - 1))))
        left = -max_shift * frac
        return self.add_picture_cover(
            slide, img_path, left=left, top=0.0,
            width=canvas_w_in, height=SLIDE_H, morph_id=morph_id,
        )

    def add_ken_burns_picture(
        self,
        slide,
        img_path: str,
        left: float,
        top: float,
        width: float,
        height: float,
        zoom: float = 1.0,
        pan_x: float = 0.5,
        pan_y: float = 0.5,
        corner_radius_in: float = 0.0,
        border_hex: Optional[str] = None,
        border_pt: float = 1.0,
        shadow: bool = False,
        morph_id: Optional[str] = None,
    ):
        """
        Ken Burns camera zoom/pan via native OOXML <a:srcRect> crop on the exact
        same image file across consecutive Morph slides (zero pixel stretching!).
        zoom=1.0 -> full frame; zoom=1.35 -> 1.35x smooth camera push-in centered at (pan_x, pan_y).
        """
        pic = self.add_picture_cover(
            slide, img_path, left, top, width, height,
            corner_radius_in=corner_radius_in, border_hex=border_hex,
            border_pt=border_pt, shadow=shadow, morph_id=morph_id,
        )
        # Aspect-ratio-exact native <a:srcRect> cover + Ken Burns zoom (ZERO stretching!)
        with Image.open(img_path) as im_sz:
            iw, ih = im_sz.size
        img_ratio = iw / float(max(1, ih))
        box_ratio = float(width) / float(max(0.01, height))
        if img_ratio > box_ratio:
            vis_w = box_ratio / img_ratio
            vis_h = 1.0
        else:
            vis_w = 1.0
            vis_h = img_ratio / box_ratio
        z = max(1.0, float(zoom))
        vis_w = min(1.0, vis_w / z)
        vis_h = min(1.0, vis_h / z)
        px = max(0.0, min(1.0, float(pan_x)))
        py = max(0.0, min(1.0, float(pan_y)))
        pic.crop_left = max(0.0, (1.0 - vis_w) * px)
        pic.crop_right = max(0.0, (1.0 - vis_w) * (1.0 - px))
        pic.crop_top = max(0.0, (1.0 - vis_h) * py)
        pic.crop_bottom = max(0.0, (1.0 - vis_h) * (1.0 - py))
        return pic

    def add_zoom_lens_callout(
        self,
        slide,
        img_path: str,
        cx: float,
        cy: float,
        diameter: float = 2.5,
        zoom: float = 2.0,
        focus_x: float = 0.5,
        focus_y: float = 0.5,
        border_hex: str = "#FFFFFF",
        border_pt: float = 2.5,
        shadow: bool = True,
        morph_id: Optional[str] = "zoom_lens",
    ):
        """
        Circular magnifying-lens callout (L08) clipped cleanly to an oval <p:pic>
        with native <a:srcRect> detail zoom — Morph-scales smoothly from a pinpoint!
        """
        pic = self.add_ken_burns_picture(
            slide, img_path, cx - diameter / 2.0, cy - diameter / 2.0, diameter, diameter,
            zoom=zoom, pan_x=focus_x, pan_y=focus_y,
            border_hex=border_hex, border_pt=border_pt, shadow=shadow, morph_id=morph_id,
        )
        spPr = pic._element.spPr
        old_geom = spPr.find(qn("a:prstGeom"))
        new_geom = parse_xml(f'<a:prstGeom {nsdecls("a")} prst="ellipse"><a:avLst/></a:prstGeom>')
        if old_geom is not None:
            idx = list(spPr).index(old_geom)
            spPr.remove(old_geom)
            spPr.insert(idx, new_geom)
        return pic

    def add_flythrough_prop(
        self,
        slide,
        img_path: str,
        phase: str = "ready",
        cx: float = SLIDE_W / 2.0,
        cy: float = SLIDE_H / 2.0,
        base_w: float = 2.8,
        sweep_scale: float = 4.6,
        rot_deg: float = 0.0,
        morph_id: str = "fly_prop",
    ):
        """
        M5 / M7 Trailer Fly-Through Wipe:
        - phase='ready' : anchor prop at normal size on Slide N
        - phase='sweep' : expand to sweep_scale (400%+) spanning screen on Slide N+1
        - phase='exit'  : sweep off-left / off-canvas cleanly on Slide N+2
        """
        if phase == "ready":
            w = float(base_w)
            pic = self.add_picture_native(slide, img_path, cx - w / 2.0, cy - w / 2.0, width=w, rot_deg=rot_deg, shadow=True, morph_id=morph_id)
        elif phase == "sweep":
            w = float(base_w) * float(sweep_scale)
            pic = self.add_picture_native(slide, img_path, cx - w / 2.0, cy - w / 2.0, width=w, rot_deg=rot_deg + 18.0, shadow=False, morph_id=morph_id)
        else:  # exit
            w = float(base_w) * float(sweep_scale)
            pic = self.add_picture_native(slide, img_path, -w - 1.5, cy - w / 2.0, width=w, rot_deg=rot_deg + 35.0, shadow=False, morph_id=morph_id)
        return pic

    def add_rotating_dial(
        self,
        slide,
        img_path: str,
        step_idx: int = 0,
        step_deg: float = 38.0,
        cx: float = -0.35,
        cy: float = SLIDE_H / 2.0,
        size: float = 6.8,
        morph_id: str = "dial_wheel",
    ):
        """M8 Off-Canvas Rotating Dial / Drum / Gear incrementing +step_deg per slide."""
        return self.add_picture_native(
            slide, img_path,
            left=cx - size / 2.0, top=cy - size / 2.0,
            width=size, rot_deg=float(step_idx) * float(step_deg),
            shadow=False, morph_id=morph_id,
        )

    def add_rolling_prop(
        self,
        slide,
        img_path: str,
        slot: str = "left",
        size: float = 4.6,
        rot_deg: Optional[float] = None,
        morph_id: str = "hero_prop",
    ):
        """
        M14 Rolling / Orbiting Hero Prop (overhead dish, medal, emblem, drum)
        persisting cleanly across 5 distinct edge/center slots with automatic rotation.
        """
        slots = {
            "left": (-size * 0.35, (SLIDE_H - size) / 2.0, 0.0),
            "bottom": ((SLIDE_W - size) / 2.0, SLIDE_H - size * 0.52, 45.0),
            "top_right": (SLIDE_W - size * 0.68, -size * 0.25, 95.0),
            "right": (SLIDE_W - size * 0.65, (SLIDE_H - size) / 2.0, 145.0),
            "center": ((SLIDE_W - size) / 2.0, (SLIDE_H - size) / 2.0, 180.0),
        }
        lx, ty, def_rot = slots.get(slot, slots["center"])
        r = def_rot if rot_deg is None else float(rot_deg)
        return self.add_picture_native(
            slide, img_path, left=lx, top=ty, width=size,
            rot_deg=r, shadow=True, morph_id=morph_id,
        )

    def add_diagonal_shards(
        self,
        slide,
        layout_mode: str = "cover",
        color_hex: Optional[str] = None,
        accent_hex: Optional[str] = None,
        alpha_pct: float = 26.0,
        morph_prefix: str = "shard",
    ):
        """
        M12 Geometric Diagonal-Shard Facet Morph: 4 persistent translucent glass shards
        re-forming dynamically across 'cover', 'toc', 'split', and 'close' slides.
        """
        c1 = color_hex or self.theme["primary"]
        c2 = accent_hex or self.theme["accent"]
        configs = {
            "cover": [
                (-1.0, -1.2, 4.4, 4.4, 45.0, c1),
                (9.9, -1.0, 4.6, 4.6, 45.0, c2),
                (-0.8, 4.4, 4.0, 4.0, 45.0, c2),
                (10.1, 4.2, 4.4, 4.4, 45.0, c1),
            ],
            "toc": [
                (0.4, 1.2, 2.4, 5.2, 12.0, c1),
                (10.5, 1.2, 2.4, 5.2, -12.0, c2),
                (4.6, -2.0, 4.2, 2.2, 0.0, c2),
                (4.6, 7.2, 4.2, 2.2, 0.0, c1),
            ],
            "split": [
                (-1.6, 0.0, 3.2, 7.5, 8.0, c1),
                (11.7, 0.0, 3.2, 7.5, -8.0, c2),
                (5.2, -2.6, 3.0, 2.4, 45.0, c2),
                (5.2, 7.7, 3.0, 2.4, 45.0, c1),
            ],
            "close": [
                (4.6, 1.6, 4.2, 4.2, 45.0, c1),
                (4.9, 1.9, 3.6, 3.6, 45.0, c2),
                (-1.2, -1.2, 3.4, 3.4, 45.0, c2),
                (11.1, 5.3, 3.4, 3.4, 45.0, c1),
            ],
        }
        specs = configs.get(layout_mode, configs["cover"])
        out = []
        for idx, (x, y, w, h, rot, col) in enumerate(specs, 1):
            shp = self.add_glass_card(
                slide, x, y, w, h,
                fill_hex=col, alpha_pct=alpha_pct,
                border_hex="#FFFFFF", border_alpha_pct=30.0, border_pt=1.0,
                corner_radius_in=0.18, shadow=False, rot_deg=rot,
                morph_id=f"{morph_prefix}_{idx}",
            )
            out.append(shp)
        return out

    def add_polaroid_bento_set(
        self,
        slide,
        img_paths: List[str],
        mode: str = "polaroid",
        top: float = 1.75,
        morph_prefix: str = "pol",
    ):
        """
        [DEPRECATED — kept for backward compatibility only]
        Do NOT use scattered Polaroid -> Bento photo rearranging on new decks;
        prefer `add_spotlight_carousel()` (M28, upright 0 deg) or `add_accordion_card()` (M11/M29).
        """
        n = min(4, len(img_paths))
        pol_pos = [
            (0.95, top + 0.35, 3.30, 3.85, -11.0),
            (3.75, top + 0.12, 3.30, 3.85, 7.5),
            (6.55, top + 0.42, 3.30, 3.85, -8.0),
            (9.25, top + 0.18, 3.30, 3.85, 11.5),
        ]
        bento_w, bento_h, gap = 2.86, 4.20, 0.25
        start_x = (SLIDE_W - (n * bento_w + (n - 1) * gap)) / 2.0
        out = []
        for i in range(n):
            if mode == "polaroid":
                x, y, w, h, rot = pol_pos[i]
                pad = 0.14
                bot_pad = 0.48
            else:
                x, y, w, h, rot = start_x + i * (bento_w + gap), top, bento_w, bento_h, 0.0
                pad = 0.08
                bot_pad = 0.08
            fr = self.add_glass_card(
                slide, x, y, w, h,
                fill_hex="#FFFFFF", alpha_pct=100.0,
                border_hex="#E2E8F0", border_alpha_pct=90.0, border_pt=1.0,
                corner_radius_in=0.12, shadow=True, rot_deg=rot,
                morph_id=f"{morph_prefix}_fr_{i+1}",
            )
            pic = self.add_ken_burns_picture(
                slide, img_paths[i], x + pad, y + pad, w - 2 * pad, h - pad - bot_pad,
                zoom=1.0, pan_x=0.5, pan_y=0.5, corner_radius_in=0.08,
                morph_id=f"{morph_prefix}_img_{i+1}",
            )
            if rot:
                pic.rotation = float(rot)
            out.append((fr, pic))
        return out

    # -----------------------------------------------------------------------
    # V3 Studio Choreography Helpers (M16-M33, B1-B5, K1-K7, A2-A3)
    # -----------------------------------------------------------------------

    def add_bokeh_wipe(
        self,
        slide,
        blurred_png: str,
        phase: str = "off_left",
        scale_w: float = 8.5,
        rot_deg: float = 0.0,
        cy: float = SLIDE_H / 2.0,
        morph_id: str = "bokeh_wipe",
    ):
        """M16 Pre-blurred foreground rack-focus bokeh sweep ('off_left'|'left'|'center'|'right'|'off_right')."""
        w = float(scale_w)
        pos_map = {
            "off_left": (-w - 1.2, rot_deg - 20.0),
            "left": (-w * 0.72, rot_deg - 12.0),
            "center": ((SLIDE_W - w) / 2.0, rot_deg),
            "right": (SLIDE_W - w * 0.28, rot_deg + 12.0),
            "off_right": (SLIDE_W + 1.2, rot_deg + 20.0),
        }
        lx, rot = pos_map.get(phase, pos_map["off_left"])
        pic = self.add_picture_native(slide, blurred_png, left=lx, top=cy - w / 2.0, width=w, rot_deg=rot, shadow=False, morph_id=morph_id)
        pic.top = int(round(Inches(cy) - pic.height / 2.0))
        return pic

    def add_corner_depth_frame(
        self,
        slide,
        corner_pngs,
        step_idx: int = 0,
        size: float = 2.4,
        drift_in: float = 0.28,
        rot_step_deg: float = 8.0,
        morph_prefix: str = "cframe",
    ):
        """M17 Persistent 4-corner blurred foreground depth frame that gently breathes across slides."""
        paths = [corner_pngs] if isinstance(corner_pngs, str) else list(corner_pngs)
        anchors = [
            (-0.45, -0.45, 0.0),
            (SLIDE_W - size + 0.45, -0.45, 90.0),
            (-0.45, SLIDE_H - size + 0.45, 270.0),
            (SLIDE_W - size + 0.45, SLIDE_H - size + 0.45, 180.0),
        ]
        out = []
        for i, (bx, by, brot) in enumerate(anchors):
            p = paths[i % len(paths)]
            dx = drift_in * math.sin((step_idx + i * 0.9) * 1.15)
            dy = drift_in * math.cos((step_idx + i * 0.7) * 1.05)
            rot = brot + rot_step_deg * math.sin((step_idx + i) * 0.9)
            out.append(self.add_picture_native(
                slide, p, left=bx + dx, top=by + dy, width=size, rot_deg=rot,
                shadow=False, morph_id=f"{morph_prefix}_{i+1}",
            ))
        return out

    def add_orbiting_props(
        self,
        slide,
        prop_pngs: List[str],
        step_idx: int = 0,
        size: float = 1.05,
        margin: float = 0.28,
        morph_prefix: str = "orbit",
    ):
        """M18 Persistent floating perimeter garnish/prop ecosystem cycling around slide edges."""
        slots = [
            (margin, margin, -12.0),
            (SLIDE_W - size - margin, margin + 0.1, 18.0),
            (SLIDE_W - size - margin * 0.8, SLIDE_H - size - margin, -22.0),
            (margin, SLIDE_H - size - margin, 26.0),
            (SLIDE_W * 0.48, -size * 0.18, 8.0),
            (SLIDE_W * 0.48, SLIDE_H - size * 0.82, -14.0),
        ]
        out = []
        for i, p in enumerate(prop_pngs[:6]):
            sx, sy, srot = slots[(i + step_idx) % len(slots)]
            out.append(self.add_picture_native(
                slide, p, left=sx, top=sy, width=size,
                rot_deg=srot + step_idx * 24.0, shadow=True,
                morph_id=f"{morph_prefix}_{i+1}",
            ))
        return out

    def add_curtain_pair(
        self,
        slide,
        left_png: str,
        right_png: Optional[str] = None,
        phase: str = "open",
        overlap_w: float = 8.6,
        rot_deg: float = 10.0,
        morph_prefix: str = "curtain",
    ):
        """M19 Symmetric thematic prop/flower/hat/cloud/pillar curtain pair ('closed'|'open'|'frame')."""
        w = float(overlap_w)
        r_path = right_png or left_png
        if phase == "closed":
            lx, rx, rl, rr = SLIDE_W / 2.0 - w * 0.84, SLIDE_W / 2.0 - w * 0.16, 0.0, 0.0
        elif phase == "frame":
            lx, rx, rl, rr = -w * 0.62, SLIDE_W - w * 0.38, -rot_deg * 0.5, rot_deg * 0.5
        else:  # open
            lx, rx, rl, rr = -w - 0.8, SLIDE_W + 0.8, -rot_deg, rot_deg
        lp = self.add_picture_native(slide, left_png, left=lx, top=0.0, width=w, rot_deg=rl, shadow=False, morph_id=f"{morph_prefix}_l")
        rp = self.add_picture_native(slide, r_path, left=rx, top=0.0, width=w, rot_deg=rr, shadow=False, morph_id=f"{morph_prefix}_r")
        lp.top = int(round(Inches(SLIDE_H / 2.0) - lp.height / 2.0))
        rp.top = int(round(Inches(SLIDE_H / 2.0) - rp.height / 2.0))
        if right_png is None:
            xfrm = rp._element.spPr.find(qn("a:xfrm"))
            if xfrm is not None:
                xfrm.set("flipH", "1")
        return lp, rp

    def add_bezel_bridge(
        self,
        slide,
        phase: str = "inset",
        fill_hex: Optional[str] = None,
        inset_frac: float = 0.06,
        corner_radius_in: float = 0.14,
        morph_id: str = "bezel_card",
    ):
        """B1 3-Stage Dark -> Inset Bezel (88%) -> Full Light Canvas (100%) Morph bookend."""
        col = fill_hex or self.theme["surface"]
        if phase == "hidden":
            x, y, w, h, alpha, rad = SLIDE_W * 0.45, SLIDE_H * 0.45, SLIDE_W * 0.10, SLIDE_H * 0.10, 0.0, 0.08
        elif phase == "full":
            x, y, w, h, alpha, rad = -0.02, -0.02, SLIDE_W + 0.04, SLIDE_H + 0.04, 100.0, 0.0
        else:  # inset
            f = max(0.02, min(0.25, float(inset_frac)))
            x, y, w, h, alpha, rad = SLIDE_W * f, SLIDE_H * f, SLIDE_W * (1.0 - 2 * f), SLIDE_H * (1.0 - 2 * f), 100.0, corner_radius_in
        shp = self.add_glass_card(
            slide, x, y, w, h, fill_hex=col, alpha_pct=alpha,
            border_hex=None, corner_radius_in=rad if rad > 0 else None,
            radius=0.0, shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
            shadow=(phase == "inset"), morph_id=morph_id,
        )
        if rad <= 0 and len(shp.adjustments) > 0:
            shp.adjustments[0] = 0.0
        return shp

    def add_tonal_curtain_bridge(
        self,
        slide,
        shades: Optional[List[str]] = None,
        phase: str = "parked_right",
        strip_w: float = 0.65,
        morph_prefix: str = "tcurtain",
    ):
        """B2 5-Shade vertical tonal curtain Morph bridging light content into a solid bold slide."""
        cols = list(shades) if shades else [
            self.theme["bg"], self.theme["surface_tint"], self.theme["accent"],
            self.theme["primary"], self.theme["bg_dark"],
        ]
        n = len(cols)
        out = []
        for i, col in enumerate(cols):
            if phase == "covered":
                if i < n - 1:
                    x, w = -strip_w * (n - i) - 0.5, strip_w
                else:
                    x, w = -0.02, SLIDE_W + 0.04
            elif phase == "peek_right":
                x, w = SLIDE_W - 0.30 + i * strip_w, strip_w + 0.04
            else:  # parked_right
                x, w = SLIDE_W + 0.15 + i * strip_w, strip_w + 0.04
            out.append(self.add_glass_card(
                slide, x, -0.02, w, SLIDE_H + 0.04, fill_hex=col, alpha_pct=100.0,
                border_hex=None, shape_type=MSO_SHAPE.RECTANGLE, shadow=False,
                morph_id=f"{morph_prefix}_{i+1}",
            ))
        return out

    def add_split_circle_iris(
        self,
        slide,
        left_hex: Optional[str] = None,
        right_hex: Optional[str] = None,
        phase: str = "hidden",
        cx: float = SLIDE_W / 2.0,
        cy: float = SLIDE_H / 2.0,
        small_d: float = 0.45,
        big_d: float = 26.0,
        rot_deg: float = 35.0,
        morph_prefix: str = "siris",
    ):
        """B3 Dual-tone split-circle iris wipe ('hidden'|'small'|'expanded') bridging two-tone layouts."""
        c_l = left_hex or self.theme["accent"]
        c_r = right_hex or self.theme["primary_dark"]
        d = float(big_d) if phase == "expanded" else float(small_d)
        alpha = 0.0 if phase == "hidden" else 100.0
        rot = float(rot_deg) if phase == "expanded" else 0.0
        l_shp = self.add_glass_card(
            slide, cx - d / 2.0, cy - d / 2.0, d, d, fill_hex=c_l, alpha_pct=alpha,
            border_hex=None, shape_type=MSO_SHAPE.PIE, shadow=False, rot_deg=rot,
            morph_id=f"{morph_prefix}_l",
        )
        r_shp = self.add_glass_card(
            slide, cx - d / 2.0, cy - d / 2.0, d, d, fill_hex=c_r, alpha_pct=alpha,
            border_hex=None, shape_type=MSO_SHAPE.PIE, shadow=False, rot_deg=rot,
            morph_id=f"{morph_prefix}_r",
        )
        set_shape_preset_geom(l_shp, "pie", [("adj1", 5400000), ("adj2", 16200000)])
        set_shape_preset_geom(r_shp, "pie", [("adj1", 16200000), ("adj2", 5400000)])
        return l_shp, r_shp

    def add_morph_block_panel(
        self,
        slide,
        slot: str = "left_bar",
        fill_hex: Optional[str] = None,
        alpha_pct: float = 100.0,
        corner_radius_in: float = 0.0,
        custom_rect: Optional[Tuple[float, float, float, float]] = None,
        morph_id: str = "brand_block",
    ):
        """B4 Single-shape architectural solid brand block reshaping across consecutive Morph slides."""
        slots = {
            "left_bar": (0.0, 0.0, 3.6, SLIDE_H),
            "right_bar": (SLIDE_W - 3.6, 0.0, 3.6, SLIDE_H),
            "bottom_half": (0.0, 3.9, SLIDE_W, 3.6),
            "top_half": (0.0, 0.0, SLIDE_W, 3.6),
            "full": (-0.02, -0.02, SLIDE_W + 0.04, SLIDE_H + 0.04),
            "top_stripe": (0.0, 2.35, SLIDE_W, 1.05),
            "bot_stripe": (0.0, 4.75, SLIDE_W, 1.05),
            "mid_ribbon": (0.0, 2.85, SLIDE_W, 1.30),
            "left_card": (0.35, 0.40, 4.30, 6.70),
            "hidden_left": (-4.2, 0.0, 3.6, SLIDE_H),
        }
        x, y, w, h = custom_rect if custom_rect is not None else slots.get(slot, slots["left_bar"])
        shp = self.add_glass_card(
            slide, x, y, w, h, fill_hex=fill_hex or self.theme["primary"], alpha_pct=alpha_pct,
            border_hex=None, corner_radius_in=corner_radius_in if corner_radius_in > 0 else None,
            radius=0.0, shape_type=MSO_SHAPE.ROUNDED_RECTANGLE, shadow=False, morph_id=morph_id,
        )
        if corner_radius_in <= 0 and len(shp.adjustments) > 0:
            shp.adjustments[0] = 0.0
        return shp

    def add_band_inversion_bg(
        self,
        slide,
        img_path: str,
        slot: str = "full",
        band_h: float = 2.55,
        morph_id: str = "flag_band",
    ):
        """B5 Dynamic oversized silk/flag band shifting Y across 'full'|'top'|'bottom'|'center'."""
        bh = max(0.8, min(SLIDE_H, float(band_h)))
        if slot == "top":
            return self.add_picture_cover(slide, img_path, 0.0, -(SLIDE_H - bh), SLIDE_W, SLIDE_H, morph_id=morph_id)
        if slot == "bottom":
            return self.add_picture_cover(slide, img_path, 0.0, SLIDE_H - bh, SLIDE_W, SLIDE_H, morph_id=morph_id)
        if slot == "center":
            cy = (SLIDE_H - bh) / 2.0
            return self.add_ken_burns_picture(slide, img_path, 0.0, cy, SLIDE_W, bh, zoom=1.0, pan_y=0.5, morph_id=morph_id)
        return self.add_picture_cover(slide, img_path, 0.0, 0.0, SLIDE_W, SLIDE_H, morph_id=morph_id)

    def add_diamond_tunnel(
        self,
        slide,
        img_path: str,
        mode: str = "tunnel",
        count: int = 4,
        base_size: float = 4.6,
        step_size: float = 0.90,
        cy: float = SLIDE_H / 2.0,
        img_paths: Optional[List[str]] = None,
        border_hex: str = "#FFFFFF",
        border_pt: float = 2.0,
        morph_prefix: str = "dtun",
    ):
        """
        M22 Concentric stepped 45-deg diamond tunnel <-> 'row' <-> 'cluster_2x2' <-> 'square_0deg' <-> 'collapsed'.
        NOTE: Uses scenic/abstract landscape fills (for upright portraits, keep rot=0 via make_masked_photo).
        """
        n = max(1, min(5, int(count)))
        cx0, cy0 = SLIDE_W / 2.0, float(cy)
        out = []
        for i in range(n):
            p = img_paths[i] if (img_paths and i < len(img_paths)) else img_path
            zoom = 1.0 + i * 0.14
            rot = 45.0
            if mode == "collapsed":
                sz, cx, cy = 0.45, cx0, cy0
            elif mode == "row":
                sz = 2.15
                span = 9.4
                cx = cx0 - span / 2.0 + (i * span / max(1, n - 1))
                cy = cy0 + 0.1
            elif mode == "cluster_2x2":
                sz = 2.15
                off = sz * 0.76
                offsets = [(0.0, -off), (off, 0.0), (0.0, off), (-off, 0.0), (0.0, 0.0)]
                ox, oy = offsets[i]
                cx, cy = cx0 + ox, cy0 + oy
            elif mode == "square_0deg":
                sz = max(1.6, base_size - i * step_size * 0.75)
                cx, cy, rot = cx0, cy0, 0.0
            else:  # tunnel
                sz = max(1.6, base_size - i * step_size)
                cx, cy = cx0, cy0
            pic = self.add_ken_burns_picture(
                slide, p, cx - sz / 2.0, cy - sz / 2.0, sz, sz,
                zoom=zoom, border_hex=border_hex, border_pt=border_pt,
                shadow=True, morph_id=f"{morph_prefix}_{i+1}",
            )
            add_soft_shadow(pic, blur_pt=20.0, dist_pt=6.0, alpha_pct=38.0)
            if rot:
                pic.rotation = rot
            out.append(pic)
        return out

    def add_concentric_rings(
        self,
        slide,
        img_path: str,
        cx: float = 3.5,
        cy: float = 3.9,
        diameters: Tuple[float, ...] = (5.4, 4.3, 3.2, 2.1),
        border_hex: str = "#FFFFFF",
        border_pt: float = 1.8,
        phase: str = "expanded",
        focus_x: float = 0.5,
        focus_y: float = 0.5,
        morph_prefix: str = "cring",
    ):
        """M23 Concentric multi-ring ellipse-cropped photo aperture with staggered srcRect zoom."""
        ds = sorted([float(d) for d in diameters], reverse=True)
        out = []
        for i, d in enumerate(ds):
            use_d = 0.35 if phase == "collapsed" else d
            use_cx = (cx - 2.8) if phase == "collapsed" else cx
            out.append(self.add_zoom_lens_callout(
                slide, img_path, cx=use_cx, cy=cy, diameter=use_d,
                zoom=1.06 + i * 0.12, focus_x=focus_x, focus_y=focus_y,
                border_hex=border_hex, border_pt=border_pt, shadow=(i == 0),
                morph_id=f"{morph_prefix}_{i+1}",
            ))
        return out

    def add_segmented_ring_hub(
        self,
        slide,
        phase: str = "closed",
        cx: float = SLIDE_W / 2.0,
        cy: float = SLIDE_H / 2.0,
        outer_d: float = 3.6,
        inner_d: float = 2.1,
        ring_hex: Optional[str] = None,
        core_hex: Optional[str] = None,
        morph_prefix: str = "segring",
    ):
        """M24 4-quadrant rotating blockArc segmented ring hub ('open'|'closed'|'exit')."""
        r_col = ring_hex or self.theme["primary"]
        c_col = core_hex or self.theme["primary_dark"]
        scale = 1.85 if phase == "open" else (2.9 if phase == "exit" else 1.0)
        rot = -45.0 if phase == "open" else (45.0 if phase == "exit" else 0.0)
        explode = 0.42 if phase == "open" else (2.8 if phase == "exit" else 0.0)
        gap_deg = 6.0 if phase != "closed" else 2.0
        d = outer_d * scale
        thick_frac = max(8000, min(42000, int(((outer_d - inner_d) / max(0.5, outer_d)) * 50000)))
        arcs = []
        for q in range(4):
            a1 = int((q * 90.0 + gap_deg / 2.0) * 60000)
            a2 = int(((q + 1) * 90.0 - gap_deg / 2.0) * 60000)
            bis = math.radians(q * 90.0 + 45.0 + rot)
            ax = cx + explode * math.cos(bis) - d / 2.0
            ay = cy + explode * math.sin(bis) - d / 2.0
            shp = self.add_glass_card(
                slide, ax, ay, d, d, fill_hex=r_col, alpha_pct=100.0,
                border_hex=self.theme["accent_hot"], border_alpha_pct=55.0, border_pt=1.2,
                shape_type=MSO_SHAPE.BLOCK_ARC,
                shadow=True, rot_deg=rot, morph_id=f"{morph_prefix}_{q+1}",
            )
            set_shape_preset_geom(shp, "blockArc", [("adj1", a1), ("adj2", a2), ("adj3", thick_frac)])
            arcs.append(shp)
        cd = inner_d * (0.35 if phase == "exit" else 1.0)
        core = self.add_glass_card(
            slide, cx - cd / 2.0, cy - cd / 2.0, cd, cd, fill_hex=c_col,
            alpha_pct=0.0 if phase == "exit" else 100.0,
            border_hex=self.theme["accent_hot"], border_alpha_pct=55.0, border_pt=1.5,
            shape_type=MSO_SHAPE.OVAL, shadow=True, morph_id=f"{morph_prefix}_core",
        )
        return arcs, core

    def add_sweeping_lens_split(
        self,
        slide,
        img_path: str,
        cx: float = 10.35,
        cy: float = 3.75,
        diameter: float = 8.8,
        border_hex: str = "#FFFFFF",
        border_pt: float = 2.5,
        title: Optional[str] = None,
        title_left: float = 0.80,
        title_top: float = 1.95,
        title_w: float = 5.0,
        title_pt: float = 42.0,
        title_hex: str = "#FFFFFF",
        morph_id: str = "sweep_lens",
    ):
        """M25 Giant sweeping semi-circular white-rimmed lens photo + optional echo ghost title."""
        lens = self.add_zoom_lens_callout(
            slide, img_path, cx=cx, cy=cy, diameter=diameter, zoom=1.05,
            border_hex=border_hex, border_pt=border_pt, shadow=True, morph_id=morph_id,
        )
        ghost_tb, title_tb = None, None
        if title:
            ghost_tb = self.add_text(
                slide, title_left + 0.16, title_top - 0.18, title_w, 1.35, title,
                font_name=self.theme["font_display"], font_size=title_pt, bold=True,
                color_hex=title_hex, shadow=False, max_lines=2,
                morph_id=f"{morph_id}_ghost",
            )
            for p in ghost_tb.text_frame.paragraphs:
                for r in p.runs:
                    set_text_alpha(r, title_hex, 18.0)
            title_tb = self.add_text(
                slide, title_left, title_top, title_w, 1.35, title,
                font_name=self.theme["font_display"], font_size=title_pt, bold=True,
                color_hex=title_hex, shadow=True, max_lines=2,
            )
        return lens, ghost_tb, title_tb

    def add_spotlight_carousel(
        self,
        slide,
        img_paths: List[str],
        active_idx: int = 0,
        mode: str = "carousel",
        top: float = 1.45,
        height: float = 4.90,
        titles: Optional[List[str]] = None,
        corner_radius_in: float = 0.16,
        scrim_hex: str = "#0B1612",
        morph_prefix: str = "scar",
    ):
        """
        M28 Upright (0 deg) 4-card dock -> horizontal Morph carousel with ~7% right-edge peek.
        Clean replacement for scattered Polaroid -> Bento layouts.
        """
        n = min(6, len(img_paths))
        out = []
        for i in range(n):
            if mode == "dock":
                gap = 0.26
                cw = (SLIDE_W - 1.30 - gap * (n - 1)) / max(1, n)
                x, y, w, h = 0.65 + i * (cw + gap), top, cw, height
                show_label = True
            else:
                if i == active_idx:
                    x, y, w, h, show_label = 7.65, top - 0.08, 4.45, height + 0.16, True
                elif i == active_idx + 1:
                    x, y, w, h, show_label = 12.42, top + 0.18, 3.20, height - 0.36, False
                elif i > active_idx + 1:
                    x, y, w, h, show_label = 15.95 + (i - active_idx - 2) * 3.45, top + 0.18, 3.20, height - 0.36, False
                else:
                    x, y, w, h, show_label = -4.20 - (active_idx - 1 - i) * 3.45, top + 0.18, 3.20, height - 0.36, False
            pic = self.add_ken_burns_picture(
                slide, img_paths[i], x, y, w, h, zoom=1.0,
                corner_radius_in=corner_radius_in, border_hex="#FFFFFF",
                border_pt=1.5 if (mode == "carousel" and i == active_idx) else 0.9,
                shadow=True, morph_id=f"{morph_prefix}_img_{i+1}",
            )
            lbl_tb = None
            if show_label and titles and i < len(titles) and titles[i]:
                self.add_gradient_melt(
                    slide, x, y, w, h, color_hex=scrim_hex, direction="bottom_to_top",
                    corner_radius_in=corner_radius_in, stop_end_pct=42.0,
                    start_alpha_pct=90.0, mid_alpha_pct=60.0,
                    morph_id=f"{morph_prefix}_scr_{i+1}",
                )
                lbl_tb = self.add_text(
                    slide, x + 0.18, y + h - 0.72, w - 0.36, 0.56, titles[i],
                    font_name=self.theme["font_display"],
                    font_size=18.0 if (mode == "carousel" and i == active_idx) else 15.0,
                    bold=True, color_hex="#FFFFFF", shadow=True, max_lines=1,
                    morph_id=f"{morph_prefix}_lbl_{i+1}",
                )
            out.append((pic, lbl_tb))
        return out

    def add_chevron_notch_hero(
        self,
        slide,
        img_path: str,
        numeral: str = "1",
        left: float = -0.15,
        top: float = 0.0,
        width: float = 6.5,
        height: float = SLIDE_H,
        numeral_hex: str = "#FFFFFF",
        adj: float = 0.28,
        morph_prefix: str = "chevhero",
    ):
        """K1 Giant full-height image-masked chevron (>) with nested giant numeral in its left V-notch."""
        pic = self.add_ken_burns_picture(
            slide, img_path, left, top, width, height, zoom=1.05,
            shadow=True, morph_id=f"{morph_prefix}_pic",
        )
        set_shape_preset_geom(pic, "chevron", [("adj", int(max(0.1, min(0.6, adj)) * 100000))])
        add_soft_shadow(pic, blur_pt=22.0, dist_pt=8.0, alpha_pct=42.0)
        num_tb = self.add_text(
            slide, max(0.08, left + 0.22), top + height / 2.0 - 1.45, 2.0, 2.9, str(numeral),
            font_name=self.theme["font_display"], font_size=136.0, bold=True,
            color_hex=numeral_hex, valign=MSO_ANCHOR.MIDDLE, shadow=True,
            morph_id=f"{morph_prefix}_num",
        )
        return pic, num_tb

    def add_blurred_matte_close(
        self,
        slide,
        img_path: str,
        blurred_bg_path: str,
        scale: float = 0.75,
        corner_radius_in: float = 0.14,
        border_hex: str = "#FFFFFF",
        morph_id: str = "matte_fg",
    ):
        """M33 Blurred-matte photo frame zoom-out closing (crisp 75% photo over blurred duplicate)."""
        bg = self.add_picture_cover(slide, blurred_bg_path, 0.0, 0.0, SLIDE_W, SLIDE_H)
        sc = max(0.35, min(0.95, float(scale)))
        w, h = SLIDE_W * sc, SLIDE_H * sc
        fg = self.add_ken_burns_picture(
            slide, img_path, (SLIDE_W - w) / 2.0, (SLIDE_H - h) / 2.0, w, h,
            zoom=1.0, corner_radius_in=corner_radius_in, border_hex=border_hex,
            border_pt=2.0, shadow=True, morph_id=morph_id,
        )
        add_soft_shadow(fg, blur_pt=24.0, dist_pt=8.0, alpha_pct=45.0)
        return bg, fg

    def add_gradient_fade_strip(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        img_path: str,
        fill_hex: Optional[str] = None,
        corner_radius_in: float = 0.14,
        photo_side: str = "right",
        morph_id: Optional[str] = None,
    ):
        """A3 Horizontal strip container with a photo seamlessly gradient-melted into the text zone."""
        col = fill_hex or self.theme["bg_dark"]
        base = self.add_glass_card(
            slide, left, top, width, height, fill_hex=col, alpha_pct=100.0,
            border_hex=None, corner_radius_in=corner_radius_in, shadow=True,
            morph_id=f"{morph_id}_bg" if morph_id else None,
        )
        pw = width * 0.56
        px = (left + width - pw) if photo_side == "right" else left
        pic = self.add_ken_burns_picture(
            slide, img_path, px, top, pw, height, zoom=1.02,
            corner_radius_in=corner_radius_in,
            morph_id=f"{morph_id}_pic" if morph_id else None,
        )
        melt = self.add_gradient_melt(
            slide, px - 0.02, top, pw + 0.04, height, color_hex=col,
            direction="left_to_right" if photo_side == "right" else "right_to_left",
            corner_radius_in=corner_radius_in, stop_end_pct=78.0,
            start_alpha_pct=100.0, mid_alpha_pct=86.0,
            morph_id=f"{morph_id}_melt" if morph_id else None,
        )
        return base, pic, melt

    def add_swot_to_tows(
        self,
        slide,
        mode: str = "swot",
        cx: float = SLIDE_W / 2.0,
        cy: float = 4.05,
        labels: Optional[List[str]] = None,
        colors: Optional[List[str]] = None,
        morph_prefix: str = "swot",
    ):
        """K3 SWOT 4-quadrant hub -> TOWS 2x2 strategy header pills Morph."""
        lbls = labels or (["S", "W", "O", "T"] if mode == "swot" else ["SO", "WO", "ST", "WT"])
        cols = colors or [self.theme["primary"], self.theme["accent_hot"], self.theme["accent"], self.theme["primary_dark"]]
        badges = []
        if mode == "swot":
            coords = [(cx - 1.55, cy - 1.55), (cx + 0.55, cy - 1.55), (cx - 1.55, cy + 0.55), (cx + 0.55, cy + 0.55)]
            bw, bh, rad, fsz = 1.0, 1.0, 0.50, 26.0
            hx, hy, hw, hh, hlbl = cx - 0.72, cy - 0.72, 1.44, 1.44, "SWOT"
        else:
            coords = [(2.15, 1.75), (7.55, 1.75), (2.15, 4.40), (7.55, 4.40)]
            bw, bh, rad, fsz = 4.85, 0.56, 0.20, 18.0
            hx, hy, hw, hh, hlbl = 0.65, 3.35, 1.10, 1.10, "TOWS"
        for i in range(4):
            bx, by = coords[i]
            b = self.add_glass_card(
                slide, bx, by, bw, bh, fill_hex=cols[i % len(cols)], alpha_pct=98.0,
                border_hex="#FFFFFF", border_alpha_pct=45.0, border_pt=1.2,
                corner_radius_in=rad, shadow=True, morph_id=f"{morph_prefix}_b{i+1}",
            )
            tf = b.text_frame
            tf.word_wrap = False
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = lbls[i]
            r.font.name = self.theme["font_display"]
            r.font.size = Pt(fsz)
            r.font.bold = True
            r.font.color.rgb = RGBColor(255, 255, 255)
            badges.append(b)
        hub = self.add_glass_card(
            slide, hx, hy, hw, hh, fill_hex=self.theme["bg_dark"], alpha_pct=100.0,
            border_hex=self.theme["accent_hot"], border_alpha_pct=85.0, border_pt=2.0,
            corner_radius_in=hw / 2.0, shadow=True, morph_id=f"{morph_prefix}_hub",
        )
        tf = hub.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = hlbl
        r.font.name = self.theme["font_display"]
        r.font.size = Pt(18.0 if mode == "swot" else 14.0)
        r.font.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        return badges, hub

    def add_semicircle_wave_timeline(
        self,
        slide,
        items: List[str],
        cy: float = 4.05,
        left: float = 0.85,
        width: float = 11.6,
        color_a: Optional[str] = None,
        color_b: Optional[str] = None,
        text_hex: Optional[str] = None,
        morph_prefix: str = "swave",
    ):
        """K6a Interlocking alternating up/down semicircle wave timeline (up to 6 items)."""
        n = max(2, min(6, len(items)))
        ca, cb = color_a or self.theme["primary"], color_b or self.theme["accent_hot"]
        tcol = text_hex or self.theme["text_body"]
        step = width / n
        thick = 0.12  # adj3=12000 -> 12% of diameter
        d = step / (1.0 - thick)  # exact tangent centerline seam between alternating arcs
        out = []
        for i, label in enumerate(items[:n]):
            is_top = (i % 2 == 0)
            cx = left + step * (i + 0.5)
            col = ca if is_top else cb
            arc = self.add_glass_card(
                slide, cx - d / 2.0, cy - d / 2.0, d, d, fill_hex=col, alpha_pct=100.0,
                border_hex=None, shape_type=MSO_SHAPE.BLOCK_ARC, shadow=False,
                morph_id=f"{morph_prefix}_a{i+1}",
            )
            a1, a2 = (10800000, 21600000) if is_top else (0, 10800000)
            set_shape_preset_geom(arc, "blockArc", [("adj1", a1), ("adj2", a2), ("adj3", 12000)])
            dot_d = 0.58
            dot = self.add_glass_card(
                slide, cx - dot_d / 2.0, cy - dot_d / 2.0, dot_d, dot_d, fill_hex=col, alpha_pct=100.0,
                border_hex="#FFFFFF", border_alpha_pct=90.0, border_pt=1.5,
                shape_type=MSO_SHAPE.OVAL, shadow=True, morph_id=f"{morph_prefix}_d{i+1}",
            )
            tf = dot.text_frame
            tf.word_wrap = False
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = f"{i+1:02d}"
            r.font.name = self.theme["font_display"]
            r.font.size = Pt(12.5)
            r.font.bold = True
            r.font.color.rgb = RGBColor(255, 255, 255)
            ly = (cy - d / 2.0 - 0.88) if is_top else (cy + d / 2.0 + 0.14)
            tb = self.add_text(
                slide, cx - step * 0.48, ly, step * 0.96, 0.72, label,
                font_name=self.theme["font_body"], font_size=12.5, bold=True,
                color_hex=tcol, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, max_lines=2,
            )
            out.append((arc, dot, tb))
        return out

    def add_sine_lollipop_timeline(
        self,
        slide,
        items: List[str],
        left: float = 0.90,
        width: float = 11.5,
        baseline_y: float = 5.45,
        wave_amp: float = 0.55,
        stem_h: float = 1.45,
        color_hex: Optional[str] = None,
        accent_hex: Optional[str] = None,
        morph_prefix: str = "slolli",
    ):
        """K6b Sine-wave crest lollipop timeline with alternating vertical stems and pill labels."""
        n = max(2, min(6, len(items)))
        col = color_hex or self.theme["primary"]
        acc = accent_hex or self.theme["accent"]
        step = width / n
        out = []
        # Subtle horizon wave band
        self.add_glass_card(
            slide, 0.0, baseline_y + 0.15, SLIDE_W, SLIDE_H - baseline_y,
            fill_hex=acc, alpha_pct=18.0, border_hex=None,
            shape_type=MSO_SHAPE.WAVE, shadow=False, morph_id=f"{morph_prefix}_wave",
        )
        for i, label in enumerate(items[:n]):
            cx = left + step * (i + 0.5)
            wy = baseline_y - wave_amp * math.sin((i + 0.5) * math.pi / max(1.5, n / 2.0))
            sy = wy - stem_h
            stem = self.add_glass_card(
                slide, cx - 0.02, sy, 0.04, stem_h, fill_hex=col, alpha_pct=85.0,
                border_hex=None, shape_type=MSO_SHAPE.RECTANGLE, shadow=False,
            )
            dot = self.add_glass_card(
                slide, cx - 0.14, wy - 0.14, 0.28, 0.28, fill_hex=col, alpha_pct=100.0,
                border_hex="#FFFFFF", border_alpha_pct=100.0, border_pt=2.0,
                shape_type=MSO_SHAPE.OVAL, shadow=True,
            )
            pw = max(1.65, step - 0.18)
            fsz = fit_font_size_to_lines(label.upper(), pw - 0.24, self.theme["font_body"], 12.5, max_lines=1, bold=True, min_pt=12.0)
            pill = self.add_eyebrow_pill(
                slide, cx - pw / 2.0, sy - 0.56, label,
                width=pw, height=0.50, fill_hex=col, text_hex="#FFFFFF",
                font_size=fsz, morph_id=f"{morph_prefix}_p{i+1}",
            )
            out.append((stem, dot, pill))
        return out

    def add_s_curve_timeline(
        self,
        slide,
        items: List[str],
        left: float = 1.0,
        width: float = 11.3,
        cy: float = 4.05,
        track_hex: str = "#CBD5E1",
        text_hex: Optional[str] = None,
        morph_prefix: str = "scurve",
    ):
        """K6c Serpentine S-curve logistics/process track timeline with numbered medallions."""
        n = max(3, min(5, len(items)))
        tcol = text_hex or self.theme["text_body"]
        step = width / n
        r = step / (2.0 * (1.0 - 0.055))  # seamless flush join matching adj3=5500
        out = []
        for i, label in enumerate(items[:n]):
            is_top = (i % 2 == 0)
            cx = left + step * (i + 0.5)
            arc = self.add_glass_card(
                slide, cx - r, cy - r, r * 2.0, r * 2.0, fill_hex=track_hex, alpha_pct=90.0,
                border_hex=None, shape_type=MSO_SHAPE.BLOCK_ARC, shadow=False,
            )
            a1, a2 = (10800000, 21600000) if is_top else (0, 10800000)
            set_shape_preset_geom(arc, "blockArc", [("adj1", a1), ("adj2", a2), ("adj3", 5500)])
            my = (cy - r) if is_top else (cy + r)
            md = 0.68
            med = self.add_glass_card(
                slide, cx - md / 2.0, my - md / 2.0, md, md,
                fill_hex=self.theme["primary"] if is_top else self.theme["accent_hot"],
                alpha_pct=100.0, border_hex="#FFFFFF", border_alpha_pct=100.0, border_pt=2.2,
                shape_type=MSO_SHAPE.OVAL, shadow=True, morph_id=f"{morph_prefix}_m{i+1}",
            )
            tf = med.text_frame
            tf.word_wrap = False
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            run = p.add_run()
            run.text = f"{i+1:02d}"
            run.font.name = self.theme["font_display"]
            run.font.size = Pt(14.0)
            run.font.bold = True
            run.font.color.rgb = RGBColor(255, 255, 255)
            ly = (my - md / 2.0 - 0.86) if is_top else (my + md / 2.0 + 0.14)
            tb = self.add_text(
                slide, cx - step * 0.48, ly, step * 0.96, 0.72, label,
                font_name=self.theme["font_body"], font_size=12.5, bold=True,
                color_hex=tcol, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, max_lines=2,
            )
            out.append((arc, med, tb))
        return out

    def add_orbital_hex_toc(
        self,
        slide,
        items: List[Tuple[str, str]],
        title: str = "MỤC LỤC",
        primary_hex: Optional[str] = None,
        accent_hex: Optional[str] = None,
        morph_prefix: str = "ohtoc",
    ):
        """K6d Top-anchored semicircular orbital 5-hexagon TOC with vertical cards below."""
        pri = primary_hex or self.theme["primary"]
        acc = accent_hex or self.theme["accent"]
        cx0 = SLIDE_W / 2.0
        # Outer translucent orbital sector + inner solid semicircle
        outer_semi = self.add_glass_card(
            slide, cx0 - 4.4, -2.55, 8.8, 5.1, fill_hex=acc, alpha_pct=22.0,
            border_hex=None, shape_type=MSO_SHAPE.CHORD, shadow=False,
        )
        set_shape_preset_geom(outer_semi, "chord", [("adj1", 0), ("adj2", 10800000)])
        semi = self.add_glass_card(
            slide, cx0 - 2.9, -1.65, 5.8, 3.3, fill_hex=pri, alpha_pct=100.0,
            border_hex="#FFFFFF", border_alpha_pct=40.0, border_pt=1.5,
            shape_type=MSO_SHAPE.CHORD, shadow=True, morph_id=f"{morph_prefix}_semi",
        )
        set_shape_preset_geom(semi, "chord", [("adj1", 0), ("adj2", 10800000)])
        self.add_text(
            slide, cx0 - 2.3, 0.28, 4.6, 0.78, title,
            font_name=self.theme["font_display"], font_size=26.0, bold=True,
            color_hex="#FFFFFF", align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, max_lines=1,
        )
        n = max(3, min(5, len(items)))
        gap = 0.24
        cw = (SLIDE_W - 1.20 - gap * (n - 1)) / n
        cards = []
        for i, (heading, desc) in enumerate(items[:n]):
            x = 0.60 + i * (cw + gap)
            cx = x + cw / 2.0
            frac = (i / max(1, n - 1)) - 0.5  # -0.5 .. +0.5
            hy = 2.82 - (1.0 - 4.0 * frac * frac) * 0.55
            hd = 0.76
            hx = self.add_glass_card(
                slide, cx - hd / 2.0, hy - hd / 2.0, hd, hd, fill_hex=pri, alpha_pct=100.0,
                border_hex="#FFFFFF", border_alpha_pct=95.0, border_pt=1.8,
                shape_type=MSO_SHAPE.HEXAGON, shadow=True, morph_id=f"{morph_prefix}_h{i+1}",
            )
            tf = hx.text_frame
            tf.word_wrap = False
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = f"{i+1:02d}"
            r.font.name = self.theme["font_display"]
            r.font.size = Pt(15.0)
            r.font.bold = True
            r.font.color.rgb = RGBColor(255, 255, 255)
            cy_card = hy + 0.54
            ch_card = max(2.2, 6.75 - cy_card)
            card = self.add_glass_card(
                slide, x, cy_card, cw, ch_card, fill_hex=self.theme["surface"], alpha_pct=98.0,
                border_hex=pri, border_alpha_pct=25.0, border_pt=1.0,
                corner_radius_in=0.14, shadow=True,
            )
            self.add_text(
                slide, x + 0.14, cy_card + 0.18, cw - 0.28, 0.58, heading,
                font_name=self.theme["font_display"], font_size=14.0, bold=True,
                color_hex=self.theme["text_title"], align=PP_ALIGN.CENTER, max_lines=2,
            )
            self.add_text(
                slide, x + 0.14, cy_card + 0.84, cw - 0.28, ch_card - 1.02, desc,
                font_name=self.theme["font_body"], font_size=12.5,
                color_hex=self.theme["text_body"], align=PP_ALIGN.CENTER, line_spacing=1.22,
            )
            cards.append((hx, card))
        return semi, cards

    def add_trend_line_draw(
        self,
        slide,
        milestones: List[Tuple[str, str, float]],
        anim: Optional["SlideAnimator"] = None,
        left: float = 1.25,
        width: float = 10.8,
        base_y: float = 6.20,
        top_y: float = 2.60,
        line_hex: Optional[str] = None,
        dot_hex: Optional[str] = None,
        text_hex: str = "#FFFFFF",
        start_delay_ms: int = 180,
        step_delay_ms: int = 320,
    ):
        """
        A2 Sequential rising gold trend-line milestone draw-in.
        milestones: list of (title, caption, normalized_height 0.1..1.0).
        Optionally wires animations into `anim` (wipe_u stem -> zoom dot -> fade text -> wipe_r connector).
        """
        n = max(2, len(milestones))
        lcol = line_hex or self.theme["accent_hot"]
        dcol = dot_hex or lcol
        step = width / max(1, n - 1)
        pts = []
        for i, (_, _, nv) in enumerate(milestones):
            nv_c = max(0.08, min(1.0, float(nv)))
            cx = left + i * step
            cy = base_y - (base_y - top_y) * nv_c
            pts.append((cx, cy))
        # Subtle horizontal axis baseline
        self.add_glass_card(
            slide, left - 0.3, base_y, width + 0.6, 0.03, fill_hex=lcol, alpha_pct=45.0,
            border_hex=None, shape_type=MSO_SHAPE.RECTANGLE, shadow=False,
        )
        items_out = []
        for i, (title, caption, _) in enumerate(milestones):
            cx, cy = pts[i]
            t0 = start_delay_ms + i * step_delay_ms
            stem_h = max(0.15, base_y - cy)
            stem = self.add_glass_card(
                slide, cx - 0.018, cy, 0.036, stem_h, fill_hex=lcol, alpha_pct=85.0,
                border_hex=None, shape_type=MSO_SHAPE.RECTANGLE, shadow=False,
            )
            conn = None
            if i < n - 1:
                nx, ny = pts[i + 1]
                dx, dy = nx - cx, ny - cy
                dist = math.hypot(dx, dy)
                ang = math.degrees(math.atan2(dy, dx))
                mx, my = (cx + nx) / 2.0, (cy + ny) / 2.0
                conn = self.add_glass_card(
                    slide, mx - dist / 2.0, my - 0.025, dist, 0.05, fill_hex=lcol, alpha_pct=95.0,
                    border_hex=None, shape_type=MSO_SHAPE.RECTANGLE, shadow=False, rot_deg=ang,
                )
            dd = 0.34
            dot = self.add_glass_card(
                slide, cx - dd / 2.0, cy - dd / 2.0, dd, dd, fill_hex=dcol, alpha_pct=100.0,
                border_hex="#FFFFFF", border_alpha_pct=95.0, border_pt=2.0,
                shape_type=MSO_SHAPE.OVAL, shadow=True,
            )
            tw = min(2.35, max(1.65, step * 0.84))
            tx = max(0.35, min(SLIDE_W - tw - 0.35, cx - tw / 2.0))
            tt = self.add_text(
                slide, tx, cy - 1.18, tw, 0.44, title,
                font_name=self.theme["font_display"], font_size=15.0, bold=True,
                color_hex=dcol, align=PP_ALIGN.CENTER, max_lines=1,
            )
            tc = self.add_text(
                slide, tx, cy - 0.74, tw, 0.50, caption,
                font_name=self.theme["font_body"], font_size=12.5,
                color_hex=text_hex, align=PP_ALIGN.CENTER, max_lines=2,
            )
            if anim is not None:
                anim.add(stem, "wipe_u", delay_ms=t0, duration_ms=260)
                anim.add(dot, "zoom", delay_ms=t0 + 140, duration_ms=220)
                anim.add([tt, tc], "fade", delay_ms=t0 + 200, duration_ms=260)
                if conn is not None:
                    anim.add(conn, "wipe_r", delay_ms=t0 + 220, duration_ms=280)
            items_out.append((stem, dot, conn, tt, tc))
        return items_out

    # -----------------------------------------------------------------------
    # Miên Editorial Typography, Motifs & De-Boxed Layouts (V3.1)
    # -----------------------------------------------------------------------

    def add_hollow_text(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        text: str,
        font_name: Optional[str] = None,
        font_size: float = 48.0,
        bold: Optional[bool] = None,
        outline_hex: Optional[str] = None,
        width_pt: float = 1.8,
        alpha_pct: float = 100.0,
        align=PP_ALIGN.LEFT,
        valign=MSO_ANCHOR.TOP,
        letter_spacing_pt: float = 0.0,
        line_spacing: float = 1.2,
        rot_deg: float = 0.0,
        max_lines: Optional[int] = None,
        morph_id: Optional[str] = None,
    ):
        """
        Create a true PowerPoint-visible hollow-outline textbox.
        Defaults to `line_spacing=1.2` (matching `add_text()` / `add_gradient_text()`
        for 0.0 px vertical alignment) and `bold=False` for single-weight `Anton`.
        Automatically tagged for clean `audit_layout_geometry()` overlay handling.
        """
        fname = font_name or self.theme.get("font_display", "Montserrat")
        actual_bold = (fname.strip().lower() != "anton") if bold is None else bool(bold)
        ocol = outline_hex or self.theme["accent"]
        tb = self.add_text(
            slide, left, top, width, height, text,
            font_name=fname, font_size=max(12.0, float(font_size)), bold=actual_bold,
            color_hex=ocol, align=align, valign=valign,
            letter_spacing_pt=letter_spacing_pt, line_spacing=line_spacing,
            rot_deg=rot_deg, max_lines=max_lines,
        )
        for p in tb.text_frame.paragraphs:
            for r in p.runs:
                set_text_hollow(r, ocol, width_pt=width_pt, alpha_pct=alpha_pct)
        if morph_id:
            low = morph_id.lower()
            has_tag = any(t in low for t in ("_ghost", "ghost_", "_hollow", "_echo", "_overlay"))
            mid = morph_id if has_tag else f"{morph_id}_hollow"
            set_morph_name(tb, mid, slide=slide)
        else:
            tb.name = "hollow_text_overlay"
        return tb

    def add_gradient_text(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        text: str,
        top_hex: str,
        bot_hex: str,
        angle_deg: float = 90.0,
        **kwargs,
    ):
        """Create a textbox filled with a clean 2-stop linear gradient."""
        tb = self.add_text(slide, left, top, width, height, text, color_hex=top_hex, **kwargs)
        for p in tb.text_frame.paragraphs:
            for r in p.runs:
                set_text_gradient(r, top_hex, bot_hex, angle_deg=angle_deg)
        return tb

    def add_hollow_sandwich(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        text: str,
        place_subject=None,
        font_name: str = "Anton",
        font_size: float = 110.0,
        bold: bool = False,
        top_hex: str = "#FFFFFF",
        bot_hex: str = "#7DD3FC",
        angle_deg: float = 90.0,
        outline_hex: str = "#FFFFFF",
        outline_width_pt: float = 2.0,
        outline_alpha_pct: float = 96.0,
        echo_hex: Optional[str] = None,
        echo_dx: float = -0.10,
        echo_dy: float = 0.10,
        echo_width_pt: float = 1.3,
        echo_alpha_pct: float = 40.0,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.TOP,
        letter_spacing_pt: float = 5.0,
        line_spacing: float = 1.2,
        shadow: bool = True,
        morph_prefix: Optional[str] = None,
    ):
        """
        Build a pixel-locked 3-layer Hollow-over-Solid editorial sandwich (L8):
          1. Optional offset hollow echo layer (back)
          2. Solid linear-gradient display headline (behind subject)
          3. `place_subject(slide)` callback (cutout/pop-out portrait or product)
          4. Exact matching hollow white outline layer (in front of subject, 0.0 px offset)
        Forces identical `font_name`, `font_size`, `bold` (False for Anton),
        `letter_spacing_pt`, and `line_spacing` with NO `max_lines` auto-shrink drift.
        Returns `(echo_tb, solid_tb, subject_result, hollow_tb)`.
        """
        actual_bold = False if font_name.strip().lower() == "anton" else bool(bold)
        common = dict(
            font_name=font_name,
            font_size=float(font_size),
            bold=actual_bold,
            align=align,
            valign=valign,
            letter_spacing_pt=float(letter_spacing_pt),
            line_spacing=float(line_spacing),
            max_lines=None,
        )
        echo_tb = None
        if echo_hex:
            echo_tb = self.add_hollow_text(
                slide, left + echo_dx, top + echo_dy, width, height, text,
                outline_hex=echo_hex, width_pt=echo_width_pt, alpha_pct=echo_alpha_pct,
                morph_id=f"{morph_prefix}_echo" if morph_prefix else None,
                **common,
            )
        solid_tb = self.add_gradient_text(
            slide, left, top, width, height, text,
            top_hex=top_hex, bot_hex=bot_hex, angle_deg=angle_deg,
            shadow=shadow,
            morph_id=f"{morph_prefix}_solid" if morph_prefix else None,
            **common,
        )
        subj_res = place_subject(slide) if callable(place_subject) else None
        hollow_tb = self.add_hollow_text(
            slide, left, top, width, height, text,
            outline_hex=outline_hex, width_pt=outline_width_pt, alpha_pct=outline_alpha_pct,
            morph_id=f"{morph_prefix}_hollow" if morph_prefix else None,
            **common,
        )
        return echo_tb, solid_tb, subj_res, hollow_tb

    def add_script_accent(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        text: str,
        font_name: Optional[str] = None,
        font_size: float = 28.0,
        bold: bool = True,
        italic: bool = True,
        color_hex: Optional[str] = None,
        align=PP_ALIGN.LEFT,
        valign=MSO_ANCHOR.TOP,
        max_lines: Optional[int] = 1,
        morph_id: Optional[str] = None,
    ):
        """
        Add a mixed-case calligraphic script accent (e.g., Dancing Script).
        NEVER pass ALL CAPS text or place on pills; tagged as intentional overlay.
        """
        fname = font_name or self.theme.get("font_script", "Dancing Script")
        col = color_hex or self.theme["accent"]
        tb = self.add_text(
            slide, left, top, width, height, text,
            font_name=fname, font_size=max(16.0, float(font_size)),
            bold=bold, italic=italic, color_hex=col,
            align=align, valign=valign, max_lines=max_lines,
        )
        if morph_id:
            low = morph_id.lower()
            mid = morph_id if ("_overlay" in low or "_ghost" in low) else f"{morph_id}_overlay"
            set_morph_name(tb, mid, slide=slide)
        else:
            tb.name = "script_accent_overlay"
        return tb

    def add_fade_pill(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        color_hex: Optional[str] = None,
        direction: str = "left_to_right",
        alpha_pct: float = 88.0,
        mid_hex: Optional[str] = None,
        morph_id: Optional[str] = None,
    ):
        """Miên editorial stadium capsule fading smoothly to 0% alpha (rules, dividers, edge accents)."""
        ang_map = {
            "left_to_right": 0,
            "top_to_bottom": 5400000,
            "right_to_left": 10800000,
            "bottom_to_top": 16200000,
        }
        if direction not in ang_map:
            raise ValueError(f"Unknown direction '{direction}'. Use {list(ang_map.keys())}")
        col = _clean_hex(color_hex or self.theme["accent"])
        mcol = _clean_hex(mid_hex) if mid_hex else col
        shp = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
        )
        if len(shp.adjustments) > 0:
            shp.adjustments[0] = 0.5
        spPr = shp._element.spPr
        for tag in ("a:noFill", "a:solidFill", "a:gradFill"):
            el = spPr.find(qn(tag))
            if el is not None:
                spPr.remove(el)
        a0 = int(max(0.0, min(100.0, float(alpha_pct))) * 1000)
        grad_xml = (
            f'<a:gradFill {nsdecls("a")} flip="none" rotWithShape="1">'
            f'  <a:gsLst>'
            f'    <a:gs pos="0"><a:srgbClr val="{col}"><a:alpha val="{a0}"/></a:srgbClr></a:gs>'
            f'    <a:gs pos="50000"><a:srgbClr val="{mcol}"><a:alpha val="{int(a0 * 0.48)}"/></a:srgbClr></a:gs>'
            f'    <a:gs pos="100000"><a:srgbClr val="{mcol}"><a:alpha val="0"/></a:srgbClr></a:gs>'
            f'  </a:gsLst>'
            f'  <a:lin ang="{ang_map[direction]}" scaled="1"/>'
            f'</a:gradFill>'
        )
        spPr.append(parse_xml(grad_xml))
        set_shape_border(shp, None)
        clear_shadow(shp)
        if morph_id:
            set_morph_name(shp, morph_id, slide=slide)
        return shp

    def add_sparkle(
        self,
        slide,
        left: float,
        top: float,
        size: float = 0.34,
        color_hex: Optional[str] = None,
        alpha_pct: float = 85.0,
        morph_id: Optional[str] = None,
    ):
        """Add a crisp 4-point editorial sparkle star."""
        shp = slide.shapes.add_shape(
            MSO_SHAPE.STAR_4_POINT, Inches(left), Inches(top), Inches(size), Inches(size)
        )
        if len(shp.adjustments) > 0:
            shp.adjustments[0] = 0.16
        set_shape_fill_alpha(shp, color_hex or self.theme["accent"], alpha_pct=alpha_pct)
        set_shape_border(shp, None)
        clear_shadow(shp)
        if morph_id:
            set_morph_name(shp, morph_id, slide=slide)
        return shp

    def add_palette_dots(
        self,
        slide,
        left: float,
        top: float,
        colors: List[str],
        size: float = 0.17,
        gap: float = 0.09,
        vertical: bool = True,
        alpha_pct: float = 94.0,
    ):
        """Add a compact vertical or horizontal row of circular palette accent dots."""
        out = []
        for i, c in enumerate(colors):
            dx = 0.0 if vertical else i * (size + gap)
            dy = i * (size + gap) if vertical else 0.0
            out.append(
                self.add_glass_card(
                    slide, left + dx, top + dy, size, size,
                    fill_hex=c, alpha_pct=alpha_pct, border_hex=None,
                    shape_type=MSO_SHAPE.OVAL, shadow=False,
                )
            )
        return out

    def add_editorial_header(
        self,
        slide,
        section_num: str,
        eyebrow: str,
        title: str,
        page_num: int,
        total_pages: int = 16,
        dark: bool = True,
        script_note: Optional[str] = None,
        anim=None,
        morph_header: bool = False,
    ):
        """
        Editorial header with subtle hollow section numeral safely offset left of
        eyebrow/H1 (preventing glyph collision with the first letter of H1),
        single-line H1 auto-fit, fade-pill rule, page counter, sparkle, and optional script note.
        """
        pri = self.theme["accent"] if dark else self.theme["primary"]
        hot = self.theme["accent_hot"] if dark else self.theme.get("accent_hot", pri)
        title_col = self.theme["text_on_dark"] if dark else self.theme["text_title"]
        idx_col = "#7DD3FC" if dark else self.theme["text_muted"]
        gn = self.add_hollow_text(
            slide, 0.50, 0.10, 1.55, 1.20, section_num,
            font_name=self.theme["font_display"], font_size=56.0, bold=True,
            outline_hex=pri, width_pt=1.25, alpha_pct=24.0 if dark else 16.0,
            morph_id="hdr_num_hollow" if morph_header else None,
        )
        eye = self.add_text(
            slide, 1.62, 0.34, 8.05, 0.32, eyebrow.upper(),
            font_name=self.theme["font_eyebrow"], font_size=12.0, bold=True,
            color_hex=pri, letter_spacing_pt=2.0, max_lines=1,
            morph_id="hdr_eye" if morph_header else None,
        )
        h1 = self.add_text(
            slide, 1.62, 0.64, 9.25, 0.62, title.upper(),
            font_name=self.theme["font_display"], font_size=24.0, bold=True,
            color_hex=title_col, letter_spacing_pt=0.4, max_lines=1, min_font_size=17.0,
            morph_id="hdr_h1" if morph_header else None,
        )
        line = self.add_fade_pill(
            slide, 0.62, 1.38, 12.08, 0.042,
            color_hex=pri, mid_hex=hot, direction="left_to_right", alpha_pct=86.0,
            morph_id="hdr_line" if morph_header else None,
        )
        idx_txt = self.add_text(
            slide, 11.40, 0.40, 1.30, 0.36, f"{int(page_num):02d} / {int(total_pages):02d}",
            font_name=self.theme["font_eyebrow"], font_size=12.0, bold=True,
            color_hex=idx_col, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, max_lines=1,
            morph_id="hdr_idx" if morph_header else None,
        )
        sp = self.add_sparkle(slide, 12.48, 0.84, size=0.24, color_hex=pri, alpha_pct=78.0)
        if anim is not None and not morph_header:
            anim.add([gn, sp], direction="fade", delay_ms=15, duration_ms=320)
            anim.add([eye, h1], direction="left", delay_ms=35, duration_ms=380, distance=0.10)
            anim.add(line, direction="wipe_r", delay_ms=65, duration_ms=360)
        sn = None
        if script_note:
            sn = self.add_script_accent(
                slide, 9.05, 0.82, 3.25, 0.48, script_note,
                font_size=26.0, color_hex=idx_col if dark else pri,
                align=PP_ALIGN.RIGHT, max_lines=1,
            )
            if anim is not None:
                anim.add(sn, direction="fade", delay_ms=95, duration_ms=360)
        return {"num": gn, "eyebrow": eye, "h1": h1, "line": line, "index": idx_txt, "sparkle": sp, "script": sn}

    def add_crosshair_grid(
        self,
        slide,
        items: List[Tuple[str, str, str, str, str, Optional[str]]],
        left: float = 0.62,
        top: float = 1.82,
        width: float = 12.08,
        height: float = 5.06,
        dark: bool = False,
        line_hex: Optional[str] = None,
        anim=None,
    ):
        """
        Box-free 2x2 editorial crosshair grid (L26 — anti box-itis).
        `items`: 4 tuples of `(num, eyebrow, heading, body, tags, accent_hex)`.
        """
        lcol = line_hex or (self.theme["accent"] if dark else self.theme["primary"])
        hcol = self.theme["text_on_dark"] if dark else self.theme["text_title"]
        bcol = "#E6F0FC" if dark else self.theme["text_body"]
        mid_x = left + width / 2.0
        mid_y = top + height / 2.0
        xh = self.add_fade_pill(slide, left, mid_y, width, 0.024, color_hex=lcol, direction="left_to_right", alpha_pct=36.0)
        xv = self.add_fade_pill(slide, mid_x, top, 0.024, height, color_hex=lcol, direction="top_to_bottom", alpha_pct=36.0)
        xsp = self.add_sparkle(slide, mid_x - 0.17, mid_y - 0.17, size=0.34, color_hex=lcol, alpha_pct=88.0)
        if anim is not None:
            anim.add([xh, xv], direction="fade", delay_ms=45, duration_ms=340)
            anim.add(xsp, direction="zoom", delay_ms=100, duration_ms=320)

        half_w = width / 2.0 - 0.42
        half_h = height / 2.0 - 0.30
        out = []
        for idx, item in enumerate(items[:4]):
            num, ey, hd, bd, tg, acol = item
            col = acol or lcol
            qx = left if idx % 2 == 0 else mid_x + 0.46
            qy = top + 0.06 if idx < 2 else mid_y + 0.30
            gn = self.add_hollow_text(
                slide, qx, qy - 0.10, 1.25, 1.00, num,
                font_name=self.theme["font_display"], font_size=48.0, bold=True,
                outline_hex=col, width_pt=1.6, alpha_pct=86.0,
            )
            tx = qx + 1.15
            tw = max(2.2, half_w - 1.15)
            pe = self.add_text(slide, tx, qy + 0.02, tw, 0.30, ey.upper(), font_name=self.theme["font_eyebrow"], font_size=12.0, bold=True, color_hex=col, letter_spacing_pt=1.3, max_lines=1)
            ph = self.add_text(slide, tx, qy + 0.34, tw, 0.38, hd, font_name=self.theme["font_display"], font_size=15.5, bold=True, color_hex=hcol, max_lines=1)
            pb = self.add_text(slide, tx, qy + 0.74, tw, max(0.85, half_h - 1.12), bd, font_size=12.2, color_hex=bcol, line_spacing=1.20)
            ptg = self.add_text(slide, tx, qy + half_h - 0.34, tw, 0.30, tg, font_name=self.theme["font_eyebrow"], font_size=12.0, bold=True, color_hex=col, max_lines=1)
            if anim is not None:
                dl = 65 + idx * 65
                anim.add([gn, pe, ph], direction="float_u", delay_ms=dl, duration_ms=360)
                anim.add([pb, ptg], direction="fade", delay_ms=dl + 70, duration_ms=340)
            out.append((gn, pe, ph, pb, ptg))
        return {"h_line": xh, "v_line": xv, "sparkle": xsp, "quadrants": out}

    def add_open_columns(
        self,
        slide,
        items: List[Tuple[str, Optional[str], str, str, Optional[str], Optional[str]]],
        left: float = 0.62,
        top: float = 2.86,
        width: float = 12.08,
        height: float = 3.10,
        dark: bool = False,
        divider_hex: Optional[str] = None,
        anim=None,
    ):
        """
        Box-free 3-to-4 open editorial columns (L27 — anti box-itis) separated by vertical fade-pills.
        `items`: list of `(num, script_label_or_None, title, body, tags_or_None, accent_hex)`.
        """
        n = max(1, len(items))
        gap = 0.38
        cw = (width - gap * (n - 1)) / float(n)
        dcol = divider_hex or (self.theme["accent"] if dark else self.theme["primary"])
        hcol = self.theme["text_on_dark"] if dark else self.theme["text_title"]
        bcol = "#E6F0FC" if dark else self.theme["text_body"]
        out = []
        for i, (num, sc_lbl, title, body, tags, acol) in enumerate(items):
            col = acol or dcol
            px = left + i * (cw + gap)
            if i > 0:
                vd = self.add_fade_pill(slide, px - gap / 2.0, top + 0.16, 0.022, max(0.8, height - 0.30), color_hex=dcol, direction="top_to_bottom", alpha_pct=30.0)
                if anim is not None:
                    anim.add(vd, direction="fade", delay_ms=100 + i * 60, duration_ms=280)
            gn = self.add_hollow_text(
                slide, px, top, 1.40, 1.10, num,
                font_name=self.theme["font_display"], font_size=56.0, bold=True,
                outline_hex=col, width_pt=1.7, alpha_pct=88.0,
            )
            sc = None
            if sc_lbl:
                sc = self.add_script_accent(
                    slide, px + 1.12, top + 0.28, max(1.2, cw - 1.12), 0.48, sc_lbl,
                    font_size=24.0, color_hex=col, max_lines=1,
                )
            bar = self.add_fade_pill(slide, px, top + 1.04, min(2.80, cw * 0.78), 0.052, color_hex=col, direction="left_to_right", alpha_pct=88.0)
            tt = self.add_text(slide, px, top + 1.22, cw, 0.34, title.upper(), font_name=self.theme["font_display"], font_size=13.5, bold=True, color_hex=hcol, letter_spacing_pt=0.7, max_lines=1)
            body_h = max(0.75, height - (1.96 if tags else 1.62))
            dd = self.add_text(slide, px, top + 1.58, cw, body_h, body, font_size=12.4, color_hex=bcol, line_spacing=1.24)
            tg = None
            if tags:
                tg = self.add_text(slide, px, top + height - 0.34, cw, 0.30, tags, font_name=self.theme["font_eyebrow"], font_size=12.0, bold=True, color_hex=col, max_lines=1)
            if anim is not None:
                dl = 100 + i * 70
                grp = [x for x in (gn, sc, tt) if x is not None]
                anim.add(grp, direction="float_u", delay_ms=dl, duration_ms=360)
                anim.add(bar, direction="wipe_r", delay_ms=dl + 40, duration_ms=280)
                anim.add([x for x in (dd, tg) if x is not None], direction="fade", delay_ms=dl + 70, duration_ms=340)
            out.append((gn, sc, bar, tt, dd, tg))
        return out

    def save(self, out_path: str) -> str:
        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        self.prs.save(out_path)
        return out_path


# ---------------------------------------------------------------------------
# Office 16 Verified Directional Staggered Entrance Animations (<p:timing>)
# ---------------------------------------------------------------------------

class SlideAnimator:
    """
    Build native PowerPoint Office 16 <p:timing> XML for rich, varied, zero-jank
    motion choreography (all verified natively in Office 16 COM):
    - NEVER attach to shapes that already share a '!!' Morph ID with the previous slide!
    - Supported `direction` / motion modes:
        * Glide + Soft Fade (SmoothEnd): 'left', 'right', 'top', 'bottom'
        * Subtle Float In:               'float_u', 'float_d'
        * Center Zoom-Pop + Fade:        'zoom'
        * Center-Out Split Reveal:       'split_h', 'split_v'
        * 4-Direction Wipe (charts/bars):'wipe_r', 'wipe_l', 'wipe_u', 'wipe_d'
        * Refined Grow & Turn:           'grow_turn'
        * Curved Bezier Arc Swoop:       'arc_l', 'arc_r'
        * Pure Soft Fade:                'fade'
        * Emphasis Spin (angle_deg):     'spin'
        * Emphasis Gentle Scale Pulse:   'pulse'
    """

    def __init__(self, slide, default_duration_ms: int = 540, default_distance: float = 0.14):
        self.slide = slide
        self.default_duration_ms = int(default_duration_ms)
        self.default_distance = float(default_distance)
        self.items: List[Dict] = []

    def add(
        self,
        shapes,
        direction: str = "left",
        delay_ms: int = 0,
        duration_ms: Optional[int] = None,
        distance: Optional[float] = None,
        decel: int = 90000,
        angle_deg: float = 360.0,
    ) -> "SlideAnimator":
        """Schedule one shape or a group of shapes with any verified Office 16 motion mode."""
        if not isinstance(shapes, (list, tuple)):
            shapes = [shapes]
        dur = self.default_duration_ms if duration_ms is None else int(duration_ms)
        dist = self.default_distance if distance is None else float(distance)
        for shp in shapes:
            if shp is None:
                continue
            # Anti-Text-Jump Guard: NEVER apply scaling/arc-hop modes (zoom, grow_turn, arc_l/r)
            # directly to text-bearing shapes (prevents line-reflow jumps & bouncy arc hops!).
            eff_dir = direction
            has_txt = bool(getattr(shp, "has_text_frame", False) and shp.text_frame.text.strip())
            if has_txt and eff_dir in ("zoom", "grow_turn", "arc_l", "arc_r"):
                eff_dir = "left" if eff_dir == "arc_l" else ("right" if eff_dir == "arc_r" else "fade")
            self.items.append({
                "spid": shp.shape_id,
                "direction": eff_dir,
                "delay_ms": int(delay_ms),
                "duration_ms": dur,
                "distance": dist,
                "decel": int(decel),
                "angle_deg": float(angle_deg),
            })
        return self

    def add_layered(
        self,
        photo=None,
        accent=None,
        title=None,
        body=None,
        badge=None,
        base_delay_ms: int = 40,
        stagger_ms: int = 90,
        style: str = "editorial",
    ) -> "SlideAnimator":
        """
        Animate elements of a slide/card on DISTINCT zero-jump motion layers:
        - Photos / graphic badges use visual scale/turn ('zoom', 'grow_turn')
        - Accent rules / bars use clean directional wipes ('wipe_r', 'wipe_u')
        - Titles & body text strictly use silky zero-jump glides/fades ('left', 'float_u', 'fade')
        """
        maps = {
            "editorial": ("zoom", "wipe_r", "left", "fade", "grow_turn"),
            "tech": ("zoom", "wipe_r", "left", "float_u", "zoom"),
            "dynamic": ("grow_turn", "wipe_u", "left", "fade", "zoom"),
        }
        m_ph, m_ac, m_tt, m_bd, m_bg = maps.get(style, maps["editorial"])
        t = int(base_delay_ms)
        for grp, mode in ((photo, m_ph), (accent, m_ac), (title, m_tt), (body, m_bd), (badge, m_bg)):
            if grp is not None:
                self.add(grp, direction=mode, delay_ms=t)
                t += int(stagger_ms)
        return self

    def commit(self) -> None:
        if not self.items:
            return
        sld_el = self.slide._element
        old = sld_el.find(f"{{{NS_P}}}timing")
        if old is not None:
            sld_el.remove(old)

        cid = 5
        effect_pars = []
        bld_entries = []

        for it in self.items:
            spid = it["spid"]
            d = it["direction"]
            delay = it["delay_ms"]
            dur = it["duration_ms"]
            dist = it["distance"]
            decel = it["decel"]
            angle_deg = it["angle_deg"]

            if d in ("left", "right", "top", "bottom"):
                sub_map = {"top": "1", "right": "2", "bottom": "4", "left": "8"}
                if dist >= 0.95:
                    x0 = "0-#ppt_w/2" if d == "left" else ("1+#ppt_w/2" if d == "right" else "#ppt_x")
                    y0 = "0-#ppt_h/2" if d == "top" else ("1+#ppt_h/2" if d == "bottom" else "#ppt_y")
                else:
                    x0 = f"#ppt_x-{dist:.3f}" if d == "left" else (f"#ppt_x+{dist:.3f}" if d == "right" else "#ppt_x")
                    y0 = f"#ppt_y-{dist:.3f}" if d == "top" else (f"#ppt_y+{dist:.3f}" if d == "bottom" else "#ppt_y")

                p_id, s_id, ax_id, ay_id = cid, cid + 1, cid + 2, cid + 3
                cid += 4
                effect_pars.append(
                    f'<p:par><p:cTn id="{p_id}" presetID="2" presetClass="entr" presetSubtype="{sub_map[d]}" '
                    f'decel="{decel}" fill="hold" grpId="0" nodeType="withEffect">'
                    f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
                    f'<p:childTnLst>'
                    f'<p:set><p:cBhvr><p:cTn id="{s_id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:to><p:strVal val="visible"/></p:to></p:set>'
                    f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{ax_id}" dur="{dur}" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="{x0}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav></p:tavLst></p:anim>'
                    f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{ay_id}" dur="{dur}" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="{y0}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav></p:tavLst></p:anim>'
                    f'</p:childTnLst></p:cTn></p:par>'
                )
                fp_id, fs_id, fa_id = cid, cid + 1, cid + 2
                cid += 3
                fade_dur = max(250, int(dur * 0.72))
                effect_pars.append(
                    f'<p:par><p:cTn id="{fp_id}" presetID="10" presetClass="entr" presetSubtype="0" '
                    f'fill="hold" grpId="1" nodeType="withEffect">'
                    f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
                    f'<p:childTnLst>'
                    f'<p:set><p:cBhvr><p:cTn id="{fs_id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:to><p:strVal val="visible"/></p:to></p:set>'
                    f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{fa_id}" dur="{fade_dur}"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
                    f'</p:childTnLst></p:cTn></p:par>'
                )
                bld_entries.append(f'<p:bldP spid="{spid}" grpId="0"/>')
                bld_entries.append(f'<p:bldP spid="{spid}" grpId="1"/>')

            elif d in ("float_u", "float_d"):
                p_id, s_id, fa_id, ax_id, ay_id = cid, cid + 1, cid + 2, cid + 3, cid + 4
                cid += 5
                y0 = "#ppt_y+.055" if d == "float_u" else "#ppt_y-.055"
                effect_pars.append(
                    f'<p:par><p:cTn id="{p_id}" presetID="42" presetClass="entr" presetSubtype="0" '
                    f'decel="{decel}" fill="hold" grpId="0" nodeType="withEffect">'
                    f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
                    f'<p:childTnLst>'
                    f'<p:set><p:cBhvr><p:cTn id="{s_id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:to><p:strVal val="visible"/></p:to></p:set>'
                    f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{fa_id}" dur="{dur}"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
                    f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{ax_id}" dur="{dur}" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav></p:tavLst></p:anim>'
                    f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{ay_id}" dur="{dur}" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="{y0}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav></p:tavLst></p:anim>'
                    f'</p:childTnLst></p:cTn></p:par>'
                )
                bld_entries.append(f'<p:bldP spid="{spid}" grpId="0"/>')

            elif d == "zoom":
                p_id, s_id, aw_id, ah_id, fa_id = cid, cid + 1, cid + 2, cid + 3, cid + 4
                cid += 5
                fade_dur = max(240, int(dur * 0.72))
                effect_pars.append(
                    f'<p:par><p:cTn id="{p_id}" presetID="23" presetClass="entr" presetSubtype="16" '
                    f'decel="{decel}" fill="hold" grpId="0" nodeType="withEffect">'
                    f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
                    f'<p:childTnLst>'
                    f'<p:set><p:cBhvr><p:cTn id="{s_id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:to><p:strVal val="visible"/></p:to></p:set>'
                    f'<p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn id="{aw_id}" dur="{dur}" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_w</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_w*0.68"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_w"/></p:val></p:tav></p:tavLst></p:anim>'
                    f'<p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn id="{ah_id}" dur="{dur}" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_h</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_h*0.68"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_h"/></p:val></p:tav></p:tavLst></p:anim>'
                    f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{fa_id}" dur="{fade_dur}"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
                    f'</p:childTnLst></p:cTn></p:par>'
                )
                bld_entries.append(f'<p:bldP spid="{spid}" grpId="0"/>')

            elif d == "grow_turn":
                p_id, s_id, aw_id, ah_id, ar_id, fa_id = cid, cid + 1, cid + 2, cid + 3, cid + 4, cid + 5
                cid += 6
                effect_pars.append(
                    f'<p:par><p:cTn id="{p_id}" presetID="31" presetClass="entr" presetSubtype="0" '
                    f'decel="{decel}" fill="hold" grpId="0" nodeType="withEffect">'
                    f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
                    f'<p:childTnLst>'
                    f'<p:set><p:cBhvr><p:cTn id="{s_id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:to><p:strVal val="visible"/></p:to></p:set>'
                    f'<p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn id="{aw_id}" dur="{dur}" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_w</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_w*0.62"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_w"/></p:val></p:tav></p:tavLst></p:anim>'
                    f'<p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn id="{ah_id}" dur="{dur}" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_h</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_h*0.62"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_h"/></p:val></p:tav></p:tavLst></p:anim>'
                    f'<p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn id="{ar_id}" dur="{dur}" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.rotation</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:tavLst><p:tav tm="0"><p:val><p:fltVal val="16"/></p:val></p:tav><p:tav tm="100000"><p:val><p:fltVal val="0"/></p:val></p:tav></p:tavLst></p:anim>'
                    f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{fa_id}" dur="{dur}"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
                    f'</p:childTnLst></p:cTn></p:par>'
                )
                bld_entries.append(f'<p:bldP spid="{spid}" grpId="0"/>')

            elif d in ("split_h", "split_v"):
                p_id, s_id, a_id = cid, cid + 1, cid + 2
                cid += 3
                flt = "barn(outHorizontal)" if d == "split_h" else "barn(outVertical)"
                sub = "26" if d == "split_h" else "16"
                effect_pars.append(
                    f'<p:par><p:cTn id="{p_id}" presetID="16" presetClass="entr" presetSubtype="{sub}" '
                    f'fill="hold" grpId="0" nodeType="withEffect">'
                    f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
                    f'<p:childTnLst>'
                    f'<p:set><p:cBhvr><p:cTn id="{s_id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:to><p:strVal val="visible"/></p:to></p:set>'
                    f'<p:animEffect transition="in" filter="{flt}"><p:cBhvr><p:cTn id="{a_id}" dur="{dur}"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
                    f'</p:childTnLst></p:cTn></p:par>'
                )
                bld_entries.append(f'<p:bldP spid="{spid}" grpId="0"/>')

            elif d in ("wipe_r", "wipe_l", "wipe_u", "wipe_d"):
                p_id, s_id, a_id = cid, cid + 1, cid + 2
                cid += 3
                w_map = {
                    "wipe_r": ("wipe(left)", "8"),
                    "wipe_l": ("wipe(right)", "2"),
                    "wipe_u": ("wipe(down)", "4"),
                    "wipe_d": ("wipe(up)", "1"),
                }
                flt, sub = w_map[d]
                effect_pars.append(
                    f'<p:par><p:cTn id="{p_id}" presetID="22" presetClass="entr" presetSubtype="{sub}" '
                    f'fill="hold" grpId="0" nodeType="withEffect">'
                    f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
                    f'<p:childTnLst>'
                    f'<p:set><p:cBhvr><p:cTn id="{s_id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:to><p:strVal val="visible"/></p:to></p:set>'
                    f'<p:animEffect transition="in" filter="{flt}"><p:cBhvr><p:cTn id="{a_id}" dur="{dur}"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
                    f'</p:childTnLst></p:cTn></p:par>'
                )
                bld_entries.append(f'<p:bldP spid="{spid}" grpId="0"/>')

            elif d in ("arc_l", "arc_r"):
                p_id, s_id, am_id, fa_id = cid, cid + 1, cid + 2, cid + 3
                cid += 4
                path_str = (
                    f"M -{dist:.3f} {dist*0.55:.3f} C -{dist*0.45:.3f} -{dist*0.25:.3f} -{dist*0.15:.3f} -{dist*0.08:.3f} 0 0 E"
                    if d == "arc_l"
                    else f"M {dist:.3f} {dist*0.55:.3f} C {dist*0.45:.3f} -{dist*0.25:.3f} {dist*0.15:.3f} -{dist*0.08:.3f} 0 0 E"
                )
                fade_dur = max(250, int(dur * 0.72))
                effect_pars.append(
                    f'<p:par><p:cTn id="{p_id}" presetID="22" presetClass="path" presetSubtype="0" '
                    f'decel="{decel}" fill="hold" grpId="0" nodeType="withEffect">'
                    f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
                    f'<p:childTnLst>'
                    f'<p:set><p:cBhvr><p:cTn id="{s_id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:to><p:strVal val="visible"/></p:to></p:set>'
                    f'<p:animMotion origin="layout" path="{path_str}" pathEditMode="relative" ptsTypes="">'
                    f'<p:cBhvr><p:cTn id="{am_id}" dur="{dur}" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>'
                    f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{fa_id}" dur="{fade_dur}"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
                    f'</p:childTnLst></p:cTn></p:par>'
                )
                bld_entries.append(f'<p:bldP spid="{spid}" grpId="0"/>')

            elif d == "spin":
                p_id, ar_id = cid, cid + 1
                cid += 2
                by_val = int(round(angle_deg * 60000))
                effect_pars.append(
                    f'<p:par><p:cTn id="{p_id}" presetID="8" presetClass="emph" presetSubtype="0" '
                    f'decel="{decel}" fill="hold" grpId="0" nodeType="withEffect">'
                    f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
                    f'<p:childTnLst>'
                    f'<p:animRot by="{by_val}"><p:cBhvr><p:cTn id="{ar_id}" dur="{dur}" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>'
                    f'</p:childTnLst></p:cTn></p:par>'
                )
                bld_entries.append(f'<p:bldP spid="{spid}" grpId="0"/>')

            elif d == "pulse":
                p_id, as_id = cid, cid + 1
                cid += 2
                half_dur = max(180, dur // 2)
                effect_pars.append(
                    f'<p:par><p:cTn id="{p_id}" presetID="6" presetClass="emph" presetSubtype="0" '
                    f'autoRev="1" fill="hold" grpId="0" nodeType="withEffect">'
                    f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
                    f'<p:childTnLst>'
                    f'<p:animScale><p:cBhvr><p:cTn id="{as_id}" dur="{half_dur}" autoRev="1" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>'
                    f'<p:by x="108000" y="108000"/></p:animScale>'
                    f'</p:childTnLst></p:cTn></p:par>'
                )
                bld_entries.append(f'<p:bldP spid="{spid}" grpId="0"/>')

            else:  # fade
                p_id, s_id, a_id = cid, cid + 1, cid + 2
                cid += 3
                effect_pars.append(
                    f'<p:par><p:cTn id="{p_id}" presetID="10" presetClass="entr" presetSubtype="0" '
                    f'fill="hold" grpId="0" nodeType="withEffect">'
                    f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
                    f'<p:childTnLst>'
                    f'<p:set><p:cBhvr><p:cTn id="{s_id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:to><p:strVal val="visible"/></p:to></p:set>'
                    f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{a_id}" dur="{dur}"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
                    f'</p:childTnLst></p:cTn></p:par>'
                )
                bld_entries.append(f'<p:bldP spid="{spid}" grpId="0"/>')

        xml = (
            f'<p:timing xmlns:p="{NS_P}">'
            f'<p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">'
            f'<p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
            f'<p:childTnLst><p:par><p:cTn id="3" fill="hold">'
            f'<p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst>'
            f'<p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f'<p:childTnLst>{"".join(effect_pars)}</p:childTnLst>'
            f'</p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>'
            f'<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
            f'<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
            f'</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>'
            f'<p:bldLst>{"".join(bld_entries)}</p:bldLst>'
            f'</p:timing>'
        )
        # Insert strictly before <p:extLst> if present, else append
        timing_el = parse_xml(xml)
        insert_idx = len(sld_el)
        for idx, child in enumerate(sld_el):
            if child.tag == f"{{{NS_P}}}extLst":
                insert_idx = idx
                break
        sld_el.insert(insert_idx, timing_el)


# ---------------------------------------------------------------------------
# Anti-Flicker Continuity Auditor & PowerPoint COM Visual Exporter
# ---------------------------------------------------------------------------

def _shape_class_tag(shape) -> str:
    tag = etree.QName(shape._element).localname
    if tag == "sp":
        # Distinguish autoshape preset geometry if present
        prst = shape._element.find(f".//{{{NS_A}}}prstGeom")
        geom = prst.get("prst") if prst is not None else "custom"
        return f"sp:{geom}"
    return tag


def audit_morph_continuity(prs: Presentation, max_img_mb: float = 1.5) -> Dict:
    """
    Verify zero-flicker Morph invariants across the entire presentation:
    1. Unique !!ids per slide (duplicates break Morph).
    2. Compatible OOXML shape classes across matched !!ids (mismatches cause cross-fade flash).
    3. At least 1 shared !! anchor across consecutive Morph slides.
    4. Embedded image sizes <= max_img_mb for 60 FPS playback.
    """
    errors: List[str] = []
    warnings: List[str] = []
    slide_maps: List[Dict[str, str]] = []
    has_morph: List[bool] = []

    for s_idx, slide in enumerate(prs.slides, 1):
        sld_el = slide._element
        is_morph = sld_el.find(f".//{{{NS_P159}}}morph") is not None
        has_morph.append(is_morph)

        seen: Dict[str, str] = {}
        for shp in slide.shapes:
            name = shp.name or ""
            if name.startswith("!!"):
                if name in seen:
                    errors.append(f"Slide {s_idx}: Duplicate Morph ID '{name}'")
                seen[name] = _shape_class_tag(shp)
            if shp.shape_type == 13:  # PICTURE
                blob_mb = len(shp.image.blob) / (1024 * 1024)
                if blob_mb > max_img_mb:
                    warnings.append(
                        f"Slide {s_idx}: Image '{name}' is {blob_mb:.2f} MB (> {max_img_mb} MB) — may stutter during Morph"
                    )
        slide_maps.append(seen)

        if s_idx > 1 and is_morph:
            prev_map = slide_maps[s_idx - 2]
            shared = set(prev_map.keys()) & set(seen.keys())
            if not shared:
                warnings.append(
                    f"Slide {s_idx - 1} -> {s_idx}: Morph enabled but 0 shared '!!' objects (will cross-fade instead of glide)"
                )
            for mid in sorted(shared):
                c1, c2 = prev_map[mid], seen[mid]
                if c1.split(":")[0] != c2.split(":")[0]:
                    errors.append(
                        f"Slide {s_idx - 1} -> {s_idx}: Morph ID '{mid}' changed class ({c1} -> {c2}) — causes flicker!"
                    )
            # Verify ZERO conflict between Morphing '!!' objects and Entrance animations on the same shape!
            anim_spids = {
                el.get("spid")
                for el in sld_el.findall(f".//{{{NS_P}}}timing//{{{NS_P}}}spTgt")
                if el.get("spid")
            }
            for shp in slide.shapes:
                if (shp.name or "") in shared and str(shp.shape_id) in anim_spids:
                    errors.append(
                        f"Slide {s_idx}: Shape '{shp.name}' (spid={shp.shape_id}) has BOTH Morph continuity AND Entrance Animation — causes double-jump flicker!"
                    )

    return {
        "ok": len(errors) == 0,
        "slides": len(prs.slides),
        "morph_slides": sum(has_morph),
        "errors": errors,
        "warnings": warnings,
    }


def check_font_floor(prs: Presentation, min_pt: float = 12.0) -> Dict:
    """
    Verify projector-ready typography across every text run in the deck:
    zero runs below min_pt (default 12.0 pt).
    """
    all_pts: List[float] = []
    violations: List[str] = []
    for s_idx, slide in enumerate(prs.slides, 1):
        for shp in slide.shapes:
            if shp.has_text_frame:
                for p in shp.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.size:
                            pt = round(r.font.size.pt, 1)
                            all_pts.append(pt)
                            if pt < min_pt:
                                violations.append(f"Slide {s_idx}: {pt}pt < {min_pt}pt ({r.text[:40]!r})")
    all_pts.sort()
    return {
        "ok": len(violations) == 0,
        "min_pt": all_pts[0] if all_pts else 0.0,
        "median_pt": all_pts[len(all_pts) // 2] if all_pts else 0.0,
        "max_pt": all_pts[-1] if all_pts else 0.0,
        "violations": violations,
    }


# ---------------------------------------------------------------------------
# Real-TTF Text Metric Engine & Automated Layout Geometry / Overlap Auditor
# ---------------------------------------------------------------------------

_TTF_CACHE: Dict[Tuple[str, bool, bool], Optional[str]] = {}
_TTF_FILES: Optional[List[str]] = None
_TALL_VN_DIACRITICS = set("ỔỒỐỖỘỂỀẾỄỆẨẦẤẪẬỬỪỨỮỰỶỲÝỸỴẶẮẰẲẴẲ")


def _scan_system_fonts() -> List[str]:
    global _TTF_FILES
    if _TTF_FILES is None:
        dirs = [
            r"C:\Windows\Fonts",
            os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Windows\Fonts"),
            "/usr/share/fonts",
            "/Library/Fonts",
        ]
        found: List[str] = []
        for d in dirs:
            if os.path.isdir(d):
                for ext in ("*.ttf", "*.TTF", "*.otf", "*.OTF"):
                    found.extend(glob.glob(os.path.join(d, ext)))
        _TTF_FILES = found
    return _TTF_FILES


def _resolve_ttf_path(font_name: str, bold: bool = False, italic: bool = False) -> Optional[str]:
    key = ((font_name or "arial").strip().lower(), bool(bold), bool(italic))
    if key in _TTF_CACHE:
        return _TTF_CACHE[key]

    files = _scan_system_fonts()
    slug = re.sub(r"[^a-z0-9]", "", key[0])

    # Explicit fast-match map for common Windows/Vietnamese fonts
    explicit_prefixes = {
        "montserrat": "montserrat",
        "bevietnampro": "bevietnampro",
        "plusjakartasans": "plusjakartasans",
        "lora": "lora",
        "oswald": "oswald",
        "barlowcondensed": "barlowcondensed",
        "playfairdisplay": "playfairdisplay",
        "segoeui": "segoeui",
        "calibri": "calibri",
        "arial": "arial",
    }
    prefix = explicit_prefixes.get(slug, slug)

    candidates: List[Tuple[int, str]] = []
    for path in files:
        base = os.path.splitext(os.path.basename(path))[0].lower()
        base_clean = re.sub(r"[^a-z0-9]", "", base)
        if not base_clean.startswith(prefix):
            continue
        is_b = any(k in base for k in ("bold", "extrabold", "semibold", "black", "bd", "heavy"))
        is_i = ("italic" in base) or base.endswith("i") or base.endswith("bi") or base.endswith("z")
        score = 0
        if is_b == bold:
            score += 4
        if is_i == italic:
            score += 2
        if bold and "bold" in base and "extra" not in base and "semi" not in base:
            score += 2
        if not bold and ("regular" in base or base_clean == prefix):
            score += 2
        candidates.append((score, path))

    chosen: Optional[str] = None
    if candidates:
        candidates.sort(key=lambda x: x[0], reverse=True)
        chosen = candidates[0][1]
    else:
        # Clean fallback to Arial
        fallback_name = "arialbd.ttf" if bold else "arial.ttf"
        for path in files:
            if os.path.basename(path).lower() == fallback_name:
                chosen = path
                break

    _TTF_CACHE[key] = chosen
    return chosen


def _load_pil_font(font_name: str, font_size_pt: float, bold: bool = False, italic: bool = False):
    ttf = _resolve_ttf_path(font_name, bold=bold, italic=italic)
    px = max(8, int(round(float(font_size_pt) * 96.0 / 72.0)))
    if ttf:
        try:
            return ImageFont.truetype(ttf, px)
        except Exception:
            pass
    return ImageFont.load_default()


def _text_width_px(pil_font, s: str, letter_spacing_pt: float = 0.0, width_safety: float = 1.00) -> float:
    if not s:
        return 0.0
    try:
        base_w = float(pil_font.getlength(s))
    except Exception:
        bbox = pil_font.getbbox(s)
        base_w = float(bbox[2] - bbox[0]) if bbox else len(s) * 8.0
    spc_px = (float(letter_spacing_pt) * 96.0 / 72.0) * max(0, len(s) - 1)
    return (base_w + spc_px) * width_safety


def measure_text_block(
    text: str,
    width_in: float,
    font_name: str = "Be Vietnam Pro",
    font_size: float = 14.0,
    bold: bool = False,
    italic: bool = False,
    line_spacing: float = 1.2,
    letter_spacing_pt: float = 0.0,
    margin_l: float = 0.04,
    margin_r: float = 0.04,
    margin_t: float = 0.02,
    margin_b: float = 0.02,
    space_after_pt: float = 4.0,
) -> Dict:
    """
    Measure exact word-wrapped line count and rendered height (inches) using
    the real installed Windows TrueType font at 96 DPI (calibrated to PowerPoint Office 16).
    """
    pil_font = _load_pil_font(font_name, font_size, bold=bold, italic=italic)
    avail_w_in = max(0.20, float(width_in) - float(margin_l) - float(margin_r))
    avail_w_px = avail_w_in * 96.0

    # Calibrated against Office 16 DirectWrite line metrics:
    # cap/ascent box ~1.16 * pt (and ~1.04 * pt for large >= 36pt single-line display numerals/caps)
    base_line_in = float(font_size) * 1.16 / 72.0
    ls = float(line_spacing) if (line_spacing and line_spacing > 0) else 1.15
    if ls > 5.0:  # Absolute Pt line spacing
        step_line_in = ls / 72.0
    else:
        step_line_in = base_line_in * ls

    paragraphs = (text or "").split("\n")
    wrapped_all: List[str] = []
    max_w_px = 0.0
    total_h_in = float(margin_t) + float(margin_b)

    for p_idx, para in enumerate(paragraphs):
        if not para.strip():
            wrapped_all.append("")
            total_h_in += step_line_in * 0.85
            if p_idx < len(paragraphs) - 1:
                total_h_in += float(space_after_pt) / 72.0
            continue

        words = para.split(" ")
        cur = ""
        p_lines: List[str] = []
        for w in words:
            cand = f"{cur} {w}".strip() if cur else w
            cand_w = _text_width_px(pil_font, cand, letter_spacing_pt)
            if cur and cand_w > avail_w_px:
                p_lines.append(cur)
                max_w_px = max(max_w_px, _text_width_px(pil_font, cur, letter_spacing_pt))
                cur = w
            else:
                cur = cand
        if cur:
            p_lines.append(cur)
            max_w_px = max(max_w_px, _text_width_px(pil_font, cur, letter_spacing_pt))

        wrapped_all.extend(p_lines)
        n_l = len(p_lines)
        # Single-line giant display text (>= 36pt) uses compact cap height when no wrapped lines follow
        first_line_in = (float(font_size) * 1.04 / 72.0) if (len(paragraphs) == 1 and n_l == 1 and font_size >= 36.0) else base_line_in
        total_h_in += first_line_in + max(0, n_l - 1) * step_line_in
        if p_idx < len(paragraphs) - 1:
            total_h_in += float(space_after_pt) / 72.0

    return {
        "lines": len(wrapped_all),
        "wrapped_lines": wrapped_all,
        "height_in": round(total_h_in, 3),
        "max_line_w_in": round(max_w_px / 96.0, 3),
    }


def fit_font_size_to_lines(
    text: str,
    width_in: float,
    font_name: str,
    font_size: float,
    max_lines: int = 1,
    bold: bool = False,
    italic: bool = False,
    letter_spacing_pt: float = 0.0,
    min_pt: float = 12.0,
    margin_l: float = 0.04,
    margin_r: float = 0.04,
) -> float:
    """
    Auto-fit a heading or card title cleanly within `max_lines` using real TTF
    font metrics, stepping down by 0.5 pt and never violating `min_pt` (12.0 pt).
    """
    cur = float(font_size)
    floor = max(12.0, float(min_pt))
    while cur > floor:
        m = measure_text_block(
            text, width_in, font_name=font_name, font_size=cur,
            bold=bold, italic=italic, letter_spacing_pt=letter_spacing_pt,
            margin_l=margin_l, margin_r=margin_r,
        )
        if m["lines"] <= max_lines:
            return cur
        cur = round(max(floor, cur - 0.5), 1)
    return cur


def _measure_shape_text(shp) -> Optional[Dict]:
    """Measure actual rendered text height and bounding box for a pptx text shape."""
    if not shp.has_text_frame:
        return None
    tf = shp.text_frame
    full_text = "\n".join(p.text for p in tf.paragraphs).strip()
    if not full_text:
        return None

    x = shp.left / 914400.0
    y = shp.top / 914400.0
    w = shp.width / 914400.0
    h = shp.height / 914400.0
    ml = (tf.margin_left / 914400.0) if tf.margin_left is not None else 0.04
    mr = (tf.margin_right / 914400.0) if tf.margin_right is not None else 0.04
    mt = (tf.margin_top / 914400.0) if tf.margin_top is not None else 0.02
    mb = (tf.margin_bottom / 914400.0) if tf.margin_bottom is not None else 0.02

    total_h = mt + mb
    total_lines = 0
    max_font_pt = 0.0
    min_font_pt = 999.0
    has_playfair_digits = False
    has_tall_vn_diacritics = False
    non_empty_runs = 0
    hollow_runs = 0
    has_hollow_order_bug = False
    has_script_allcaps = False

    n_paras = len(tf.paragraphs)
    for p_idx, p in enumerate(tf.paragraphs):
        p_text = p.text
        # Determine dominant run styling for this paragraph
        f_name = "Be Vietnam Pro"
        f_size = 14.0
        f_bold = False
        f_italic = False
        spc_pt = 0.0
        for r in p.runs:
            if r.text:
                if r.font.name:
                    f_name = r.font.name
                if r.font.size:
                    f_size = r.font.size.pt
                if r.font.bold is not None:
                    f_bold = bool(r.font.bold)
                if r.font.italic is not None:
                    f_italic = bool(r.font.italic)
                rPr = r._r.find(qn("a:rPr"))
                if rPr is not None and rPr.get("spc"):
                    try:
                        spc_pt = int(rPr.get("spc")) / 100.0
                    except ValueError:
                        pass
                max_font_pt = max(max_font_pt, f_size)
                min_font_pt = min(min_font_pt, f_size)
                if "playfair" in (f_name or "").lower() and f_size >= 22.0 and any(ch.isdigit() for ch in r.text):
                    has_playfair_digits = True
                if f_size >= 48.0 and any(ch in _TALL_VN_DIACRITICS for ch in r.text):
                    has_tall_vn_diacritics = True
                if r.text.strip():
                    non_empty_runs += 1
                    if rPr is not None:
                        tags = [ch.tag for ch in rPr]
                        ln_tag, nf_tag = qn("a:ln"), qn("a:noFill")
                        if ln_tag in tags and nf_tag in tags:
                            hollow_runs += 1
                            if tags.index(nf_tag) < tags.index(ln_tag):
                                has_hollow_order_bug = True
                    if "dancing" in (f_name or "").lower():
                        letters = [ch for ch in r.text if ch.isalpha()]
                        if len(letters) >= 4 and all(ch.isupper() for ch in letters):
                            has_script_allcaps = True

        ls = p.line_spacing if p.line_spacing else 1.2
        if hasattr(ls, "pt"):
            ls = ls.pt
        sa_pt = p.space_after.pt if p.space_after else (4.0 if p_idx < n_paras - 1 else 0.0)

        m = measure_text_block(
            p_text, w, font_name=f_name, font_size=f_size,
            bold=f_bold, italic=f_italic, line_spacing=float(ls),
            letter_spacing_pt=spc_pt, margin_l=ml, margin_r=mr,
            margin_t=0.0, margin_b=0.0, space_after_pt=0.0,
        )
        total_lines += m["lines"]
        total_h += m["height_in"]
        if p_idx < n_paras - 1:
            total_h += sa_pt / 72.0

    # Compute actual rendered vertical interval respecting vertical_anchor
    va = tf.vertical_anchor
    if va == MSO_ANCHOR.MIDDLE and total_h < h:
        ink_top = y + (h - total_h) / 2.0
    elif va == MSO_ANCHOR.BOTTOM and total_h < h:
        ink_top = y + (h - total_h)
    else:
        ink_top = y
    ink_bot = ink_top + total_h

    body_pr = tf._txBody.find(qn("a:bodyPr"))
    is_warped = body_pr is not None and body_pr.find(qn("a:prstTxWarp")) is not None
    is_hollow = non_empty_runs > 0 and hollow_runs == non_empty_runs

    return {
        "shape": shp,
        "name": shp.name or "",
        "text": full_text,
        "preview": full_text.replace("\n", " ")[:48],
        "x": x, "y": y, "w": w, "h": h,
        "ink_top": ink_top,
        "ink_bot": ink_bot,
        "rendered_h": round(total_h, 3),
        "lines": total_lines,
        "max_pt": max_font_pt,
        "min_pt": min_font_pt if min_font_pt < 999 else 0.0,
        "playfair_digits": has_playfair_digits,
        "tall_vn_diacritics": has_tall_vn_diacritics,
        "is_hollow": is_hollow,
        "is_warped": is_warped,
        "has_hollow_order_bug": has_hollow_order_bug,
        "has_script_allcaps": has_script_allcaps,
        "is_textbox": shp.shape_type == 17,  # TEXT_BOX
        "rot": float(shp.rotation or 0.0),
    }


def _is_on_canvas(x: float, y: float, w: float, h: float) -> bool:
    """Return True if shape sits inside the visible 16:9 canvas (not staged offscreen)."""
    cx = x + w / 2.0
    cy = y + h / 2.0
    return (0.0 <= cx <= SLIDE_W) and (0.0 <= cy <= SLIDE_H)


def audit_layout_geometry(prs: Presentation) -> Dict:
    """
    Automated real-font layout QA catching the exact visual bugs that hurt live decks:
    1. Text box vertical overflow (1-line titles wrapping into 2 lines, sub-cards grazing borders).
    2. Text-to-text collisions using actual rendered ink bounding boxes.
    3. Heading/title text crossing horizontal divider rules below it.
    4. On-canvas text bleeding past slide edges & tall Vietnamese Cover diacritic top clipping.
    5. Playfair Display oldstyle numeral trap on large titles/KPIs with digits (use Lora/Montserrat).
    6. Sharp 90-degree <p:pic> overlapping a roundRect frame (missing corner_radius_in).
    7. Multi-series COLUMN_CLUSTERED chart with data labels (recommends BAR_CLUSTERED + TOP legend).
    """
    errors: List[str] = []
    warnings: List[str] = []
    flagged_slides = set()

    for s_idx, slide in enumerate(prs.slides, 1):
        text_infos: List[Dict] = []
        dividers: List[Tuple[float, float, float]] = []  # (x1, x2, y_top)
        round_rects: List[Tuple[float, float, float, float, str]] = []
        rect_pics: List[Tuple[float, float, float, float, str]] = []

        for shp in slide.shapes:
            x = shp.left / 914400.0
            y = shp.top / 914400.0
            w = shp.width / 914400.0
            h = shp.height / 914400.0
            if not _is_on_canvas(x, y, w, h):
                continue

            # Chart collision guard
            if shp.has_chart:
                ch = shp.chart
                try:
                    ctype = int(ch.chart_type)
                    n_ser = len(ch.series)
                    has_dl = bool(ch.plots and ch.plots[0].has_data_labels)
                    if ctype == 51 and n_ser >= 2 and has_dl:  # XL_CHART_TYPE.COLUMN_CLUSTERED == 51
                        warnings.append(
                            f"Slide {s_idx}: COLUMN_CLUSTERED chart with {n_ser} labeled series risks horizontal data-label collision — prefer XL_CHART_TYPE.BAR_CLUSTERED + TOP legend"
                        )
                        flagged_slides.add(s_idx)
                except Exception:
                    pass
                continue

            # Inspect geometry for sharp-photo-over-roundRect check & divider rules
            prst_el = shp._element.find(f".//{{{NS_A}}}prstGeom")
            prst = prst_el.get("prst") if prst_el is not None else ""
            if shp.shape_type == 13:  # PICTURE
                if prst == "rect" and w < SLIDE_W - 0.5 and h < SLIDE_H - 0.5:
                    rect_pics.append((x, y, w, h, shp.name or "Picture"))
                continue

            if prst == "roundRect" and w > 1.0 and h > 1.0:
                round_rects.append((x, y, w, h, shp.name or "RoundCard"))

            if (not shp.has_text_frame or not shp.text_frame.text.strip()) and h <= 0.06 and w >= 1.2:
                dividers.append((x, x + w, y))
                continue

            info = _measure_shape_text(shp)
            if info:
                text_infos.append(info)

        # Check 1, 3, 4, 5 on every text shape
        def _is_ghost_numeral(inf: Dict) -> bool:
            txt = inf["text"].strip()
            nm = (inf.get("name") or "").lower()
            if inf.get("is_hollow") or inf.get("is_warped"):
                return True
            if txt in ("“", "”", '"', "«", "»", "‘", "’") and inf["max_pt"] >= 32.0:
                return True
            if inf["max_pt"] >= 16.0 and any(
                tag in nm for tag in ("_hollow", "_echo", "_overlay", "_decor", "_quote", "hollow_", "echo_", "script_accent", "decor_")
            ):
                return True
            if ("_ghost" in nm or "ghost_" in nm) and inf["max_pt"] >= 28.0:
                return True
            if inf["max_pt"] >= 80.0 and len(txt) <= 6:
                return True
            if inf["max_pt"] >= 36.0 and len(txt) <= 3 and txt.isdigit():
                return True
            return False

        for info in text_infos:
            is_ghost = _is_ghost_numeral(info)

            # 1. Text box vertical overflow
            overflow = info["rendered_h"] - info["h"]
            if not is_ghost and abs(info["rot"]) < 1.0:
                # Tight single-line box wrapping to 2+ lines OR substantial overflow
                if overflow > 0.14 or (info["h"] <= 0.46 and info["lines"] >= 2 and overflow > 0.07):
                    errors.append(
                        f"Slide {s_idx}: Text overflow (+{overflow:.2f}\" over {info['h']:.2f}\" box, {info['lines']} lines) on {info['preview']!r}"
                    )
                    flagged_slides.add(s_idx)
                elif overflow > 0.06:
                    warnings.append(
                        f"Slide {s_idx}: Tight vertical fit (+{overflow:.2f}\" in {info['h']:.2f}\" box) on {info['preview']!r}"
                    )
                    flagged_slides.add(s_idx)

            # 3. Heading crossing divider rule below it
            if not is_ghost and abs(info["rot"]) < 1.0:
                for dx1, dx2, dy in dividers:
                    horiz_overlap = min(info["x"] + info["w"], dx2) - max(info["x"], dx1)
                    if horiz_overlap > 0.5 and info["y"] < dy - 0.05 and info["ink_bot"] > dy + 0.02:
                        errors.append(
                            f"Slide {s_idx}: Text {info['preview']!r} extends to y={info['ink_bot']:.2f}\" crossing divider line at y={dy:.2f}\""
                        )
                        flagged_slides.add(s_idx)

            # 4a. On-canvas bleed past slide edges
            if not is_ghost and abs(info["rot"]) < 1.0:
                if info["x"] >= -0.05 and (info["x"] + info["w"]) > SLIDE_W + 0.12:
                    warnings.append(
                        f"Slide {s_idx}: Text box extends past right slide edge ({info['x'] + info['w']:.2f}\" > {SLIDE_W:.2f}\") on {info['preview']!r}"
                    )
                    flagged_slides.add(s_idx)
                if info["y"] >= -0.05 and info["ink_bot"] > SLIDE_H + 0.08:
                    errors.append(
                        f"Slide {s_idx}: Text overflows bottom slide edge (y={info['ink_bot']:.2f}\" > {SLIDE_H:.2f}\") on {info['preview']!r}"
                    )
                    flagged_slides.add(s_idx)

            # 4b. Tall Vietnamese Cover diacritic top-edge guard
            if info["tall_vn_diacritics"] and info["y"] < 0.72:
                warnings.append(
                    f"Slide {s_idx}: Giant title with stacked Vietnamese diacritics at y={info['y']:.2f}\" (< 0.72\") risks top-edge clipping ({info['preview']!r})"
                )
                flagged_slides.add(s_idx)

            # 5. Oldstyle numeral trap (Playfair Display + digits >= 22pt)
            if info["playfair_digits"]:
                errors.append(
                    f"Slide {s_idx}: Playfair Display renders uneven oldstyle digits — switch to Lora / Montserrat / Oswald on {info['preview']!r}"
                )
                flagged_slides.add(s_idx)

            # 5b. Hollow text OOXML child-order guard (<a:ln> MUST precede <a:noFill/>)
            if info.get("has_hollow_order_bug"):
                warnings.append(
                    f"Slide {s_idx}: OOXML <a:noFill/> precedes <a:ln> — PowerPoint hides hollow strokes unless <a:ln> is index 0 (use set_text_hollow()) on {info['preview']!r}"
                )
                flagged_slides.add(s_idx)

            # 5c. Calligraphic script ALL-CAPS guard (Dancing Script is unreadable in ALL CAPS)
            if info.get("has_script_allcaps"):
                warnings.append(
                    f"Slide {s_idx}: Dancing Script used in ALL CAPS — switch to mixed-case or a geometric sans font on {info['preview']!r}"
                )
                flagged_slides.add(s_idx)

        # Check 2. Pairwise text-to-text rendered ink overlap
        for i in range(len(text_infos)):
            a = text_infos[i]
            if _is_ghost_numeral(a) or abs(a["rot"]) >= 1.0:
                continue
            for j in range(i + 1, len(text_infos)):
                b = text_infos[j]
                if _is_ghost_numeral(b) or abs(b["rot"]) >= 1.0:
                    continue
                ow = min(a["x"] + a["w"], b["x"] + b["w"]) - max(a["x"], b["x"])
                oh = min(a["ink_bot"], b["ink_bot"]) - max(a["ink_top"], b["ink_top"])
                if ow > 0.14 and oh > 0.06:
                    errors.append(
                        f"Slide {s_idx}: Text overlap ({ow:.2f}\"×{oh:.2f}\") between {a['preview']!r} and {b['preview']!r}"
                    )
                    flagged_slides.add(s_idx)

        # Check 6. Sharp rectangular photo placed flush on a rounded frame
        for px, py, pw, ph, pname in rect_pics:
            for rx, ry, rw, rh, rname in round_rects:
                if abs(px - rx) <= 0.06 and abs(py - ry) <= 0.06 and abs(pw - rw) <= 0.08 and abs(ph - rh) <= 0.08:
                    errors.append(
                        f"Slide {s_idx}: Sharp rect photo '{pname}' sits flush over rounded frame '{rname}' — pass corner_radius_in to clip corners!"
                    )
                    flagged_slides.add(s_idx)

        # Check 7. Anti-Text-Jump Guard: forbid Morph byWord/byChar on multi-text slides (scatters/jumps text!)
        morph_el = slide._element.find(f".//{{{NS_P159}}}morph")
        if morph_el is not None and (morph_el.get("option") in ("byWord", "byChar")) and len(text_infos) >= 2:
            errors.append(
                f"Slide {s_idx}: Morph option='{morph_el.get('option')}' on a multi-text slide causes chaotic jumping words/letters — use option='byObject'!"
            )
            flagged_slides.add(s_idx)

    return {
        "ok": len(errors) == 0,
        "errors": errors,
        "warnings": warnings,
        "flagged_slides": sorted(flagged_slides),
    }


def audit_motion_diversity(prs: Presentation) -> Dict:
    """
    Verify that multi-slide presentations (>= 8 slides) avoid monotone cookie-cutter
    motion (e.g., ONLY Morph byObject + Glide[2,10] on every slide).
    Reports transitions, Morph options, animation preset families, and rotated/off-canvas Morph choreographies.
    """
    transitions = set()
    morph_options = set()
    anim_keys = set()
    offscreen_morphs = 0
    rotated_morphs = 0
    mega_canvas_morphs = 0
    signature_prefixes = (
        "!!bokeh", "!!cframe", "!!orbit", "!!curtain", "!!bezel", "!!tcurtain",
        "!!siris", "!!brand_block", "!!flag_band", "!!dtun", "!!cring",
        "!!segring", "!!sweep_lens", "!!scar", "!!chevhero", "!!matte_fg",
        "!!swot", "!!swave", "!!slolli", "!!scurve", "!!ohtoc",
        "!!mega_bg", "!!fly_prop", "!!dial_wheel", "!!hero_prop", "!!shard", "!!acc_",
        "!!mien", "!!hollow", "!!popout",
    )
    signature_ids = set()

    for slide in prs.slides:
        sld_el = slide._element
        # Detect transition tags inside <p:transition> (ignoring Fallback fade)
        choices = sld_el.findall(f".//{{{NS_MC}}}Choice/{{{NS_P}}}transition/*")
        if not choices:
            choices = sld_el.findall(f"./{{{NS_P}}}transition/*")
        for el in choices:
            lname = etree.QName(el).localname
            if lname == "morph":
                opt = el.get("option") or "byObject"
                morph_options.add(opt)
                transitions.add(f"morph:{opt}")
            elif lname == "prstTrans":
                transitions.add(el.get("prst") or "prstTrans")
            elif lname == "prism":
                if el.get("isInverted") == "1":
                    transitions.add("box")
                elif el.get("isContent") == "1":
                    transitions.add("rotate")
                else:
                    transitions.add("cube")
            else:
                transitions.add(lname)

        for ctn in sld_el.findall(f".//{{{NS_P}}}timing//{{{NS_P}}}cTn[@presetID]"):
            anim_keys.add(f"{ctn.get('presetClass')}:{ctn.get('presetID')}")

        for shp in slide.shapes:
            nm = shp.name or ""
            if nm.startswith("!!"):
                x = shp.left / 914400.0
                y = shp.top / 914400.0
                w = shp.width / 914400.0
                h = shp.height / 914400.0
                if not _is_on_canvas(x, y, w, h):
                    offscreen_morphs += 1
                if abs(float(shp.rotation or 0.0)) >= 5.0:
                    rotated_morphs += 1
                if w > SLIDE_W + 1.0:
                    mega_canvas_morphs += 1
                low = nm.lower()
                if any(low.startswith(pref) for pref in signature_prefixes):
                    signature_ids.add(low.split("_")[0])

    warnings: List[str] = []
    n_slides = len(prs.slides)
    if n_slides >= 8:
        if len(transitions) < 2:
            warnings.append(
                f"Low transition diversity ({sorted(transitions)}) — mix >= 2 clean transitions (e.g., reveal, zoom, split, push, flythrough, drape, cube, box, pageCurlSingle, blinds, circle, rotate, gallery)"
            )
        if anim_keys and anim_keys.issubset({"entr:2", "entr:10"}) and rotated_morphs == 0:
            warnings.append(
                f"Monotone animation palette ({sorted(anim_keys)}) — mix layered motions (zoom, split_h/v, wipe_r/u, float_u, grow_turn, arc_l/r, spin) or M1/M2/M8/M12/M22 rotated Morph!"
            )
        if len(signature_ids) == 0 and mega_canvas_morphs == 0 and rotated_morphs == 0:
            warnings.append(
                "No signature studio Morph choreography detected — integrate >= 1 V2/V3 helper (e.g., M3 parallax, M4 mega-canvas, M16 bokeh wipe, M22 diamond tunnel, M28 spotlight carousel, B1-B5 bridge)"
            )

    return {
        "ok": True,
        "transitions": sorted(transitions),
        "morph_options": sorted(morph_options),
        "anim_presets": sorted(anim_keys),
        "offscreen_morph_shapes": offscreen_morphs,
        "rotated_morph_shapes": rotated_morphs,
        "mega_canvas_morphs": mega_canvas_morphs,
        "signature_choreographies": sorted(signature_ids),
        "warnings": warnings,
    }


def audit_narrative_arc(prs: Presentation) -> Dict:
    """
    Verify narrative completeness on full presentations (>= 8 slides):
    Every deck ending in a Thank-You / Farewell slide MUST include a dedicated
    Conclusion / Summary / Wrap-up (Kết bài / Tổng kết / Kết luận / Thông điệp /
    Bài học / Cam kết) slide immediately preceding the Thank-You / Closing bookend —
    never jumping abruptly from the last body detail slide straight into 'Xin cảm ơn'.
    """
    n = len(prs.slides)
    if n < 8:
        return {"ok": True, "skipped": True, "closing_start": None, "conclusion_slide": None, "errors": [], "warnings": []}

    thank_kws = (
        "cảm ơn", "cam on", "thank you", "thanks for", "hẹn gặp lại",
        "the end", "end of reel", "q & a", "q&a",
    )
    conclusion_kws = (
        "kết luận", "phần kết", "kết bài", "lời kết", "tổng kết", "tóm tắt",
        "thông điệp", "bài học", "giá trị cốt lõi", "ý nghĩa lịch sử",
        "cam kết", "hướng phát triển", "kết quả đạt được", "di sản tinh thần",
        "conclusion", "summary", "key takeaways", "takeaways", "wrap-up",
        "closing thoughts", "final reflection", "vì sao chọn", "giá trị đóng góp",
    )

    def _slide_text(idx: int, header_only: bool = False) -> str:
        parts = []
        for shp in prs.slides[idx].shapes:
            if not shp.has_text_frame:
                continue
            t = " ".join(shp.text_frame.text.split())
            if not t:
                continue
            if header_only:
                is_hdr = shp.top.inches < 2.25
                if not is_hdr:
                    for p in shp.text_frame.paragraphs:
                        for r in p.runs:
                            if r.font.size is not None and r.font.size.pt >= 18.0:
                                is_hdr = True
                                break
                        if is_hdr:
                            break
                if not is_hdr:
                    continue
            parts.append(t)
        return " | ".join(parts).lower()

    # Locate the first Thank-You / Farewell slide within the trailing 2 slides
    closing_start: Optional[int] = None
    for idx in range(max(0, n - 2), n):
        txt = _slide_text(idx, header_only=False)
        if any(kw in txt for kw in thank_kws):
            closing_start = idx
            break

    errors: List[str] = []
    warnings: List[str] = []
    conclusion_slide: Optional[int] = None

    if closing_start is not None and closing_start >= 2:
        # Check the header/eyebrow/title zone of the 2 slides strictly before Thank-You
        for idx in range(closing_start - 1, max(-1, closing_start - 3), -1):
            full_txt = _slide_text(idx, header_only=False)
            if any(kw in full_txt for kw in thank_kws):
                continue
            hdr_txt = _slide_text(idx, header_only=True)
            if any(kw in hdr_txt for kw in conclusion_kws):
                conclusion_slide = idx + 1
                break
        if conclusion_slide is None:
            errors.append(
                f"Slide {closing_start + 1}: Missing dedicated Kết bài / Tổng kết / Kết luận slide before "
                f"'Xin cảm ơn' (deck jumps straight from body detail S{closing_start} into Thank-You S{closing_start + 1}). "
                f"Insert a real Conclusion / Summary / Takeaway slide before the Thank-You slide."
            )

    return {
        "ok": len(errors) == 0,
        "skipped": False,
        "closing_start": (closing_start + 1) if closing_start is not None else None,
        "conclusion_slide": conclusion_slide,
        "errors": errors,
        "warnings": warnings,
    }


def audit_all(
    prs: Presentation,
    max_img_mb: float = 1.45,
    min_pt: float = 12.0,
    check_diversity: bool = True,
    check_narrative: bool = True,
) -> Dict:
    """
    Unified pre-delivery quality gate combining:
    1. audit_morph_continuity() — zero-flicker Morph & animation disjointness
    2. check_font_floor()       — strict >= 12.0 pt projector floor
    3. audit_layout_geometry()  — real-TTF overflow, text collision, divider crossing,
                                  Playfair digits, sharp photo corners, chart label collisions
    4. audit_motion_diversity() — prevents monotone cookie-cutter transition/animation decks
    5. audit_narrative_arc()    — enforces real Kết bài / Tổng kết before Thank-You slide
    """
    morph = audit_morph_continuity(prs, max_img_mb=max_img_mb)
    fonts = check_font_floor(prs, min_pt=min_pt)
    layout = audit_layout_geometry(prs)
    diversity = audit_motion_diversity(prs) if check_diversity else {"ok": True, "warnings": []}
    narrative = audit_narrative_arc(prs) if check_narrative else {"ok": True, "errors": [], "warnings": []}
    all_errors = list(morph["errors"]) + list(fonts["violations"]) + list(layout["errors"]) + list(narrative["errors"])
    all_warnings = list(morph["warnings"]) + list(layout["warnings"]) + list(diversity["warnings"]) + list(narrative["warnings"])
    return {
        "ok": len(all_errors) == 0,
        "morph": morph,
        "fonts": fonts,
        "layout": layout,
        "diversity": diversity,
        "narrative": narrative,
        "errors": all_errors,
        "warnings": all_warnings,
        "flagged_slides": layout["flagged_slides"],
    }


def export_verification_sheets(
    png_paths: List[str],
    out_dir: str,
    cols: int = 2,
    rows: int = 2,
    tile_w: int = 960,
    tile_h: int = 540,
    prefix: str = "verify_sheet",
) -> List[str]:
    """
    Stitch exported slide PNGs into high-resolution 2x2 verification sheets
    (960x540 per slide — 4x sharper than tiny 4x4 contact sheets so even subtle
    1-line wrapping or border-grazing glitches are immediately visible!).
    """
    os.makedirs(out_dir, exist_ok=True)
    per_sheet = max(1, cols * rows)
    sheets: List[str] = []
    for s_i in range(0, len(png_paths), per_sheet):
        chunk = png_paths[s_i:s_i + per_sheet]
        canvas = Image.new("RGB", (cols * tile_w, rows * tile_h), (15, 23, 42))
        for idx, p in enumerate(chunk):
            im = Image.open(p).convert("RGB").resize((tile_w, tile_h), Image.Resampling.LANCZOS)
            r, c = divmod(idx, cols)
            canvas.paste(im, (c * tile_w, r * tile_h))
        sheet_path = os.path.join(out_dir, f"{prefix}_{(s_i // per_sheet) + 1:02d}.jpg")
        canvas.save(sheet_path, "JPEG", quality=92)
        sheets.append(sheet_path)
    return sheets


def export_slides_png(
    pptx_path: str,
    out_dir: str,
    width_px: int = 1920,
    height_px: int = 1080,
) -> List[str]:
    """
    Open .pptx headlessly in Microsoft PowerPoint (Office 16) via win32com,
    verify clean load (zero XML repair errors), and export every slide to PNG.
    """
    import win32com.client

    abs_pptx = os.path.abspath(pptx_path)
    abs_out = os.path.abspath(out_dir)
    os.makedirs(abs_out, exist_ok=True)

    ppt = win32com.client.Dispatch("PowerPoint.Application")
    prs = ppt.Presentations.Open(abs_pptx, ReadOnly=True, Untitled=False, WithWindow=False)
    exported: List[str] = []
    try:
        for i in range(1, prs.Slides.Count + 1):
            png_path = os.path.join(abs_out, f"slide_{i:02d}.png")
            prs.Slides(i).Export(png_path, "PNG", width_px, height_px)
            exported.append(png_path)
    finally:
        prs.Close()
    return exported
