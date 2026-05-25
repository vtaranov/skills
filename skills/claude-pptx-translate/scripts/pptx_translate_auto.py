#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
One-shot PPTX translator (English -> target language) with safe PPTX finalization.

What it does:
1) Reads a source PPTX
2) Extracts text runs from slides + notes (including table text, because tables are text runs too)
3) Automatically translates text via Anthropic Claude API
4) Preserves PPTX XML structure by replacing only <a:t> text content
5) Writes translated PPTX with suffix (e.g. _RU, _DE)

Requirements:
- Python 3.9+
- ANTHROPIC_API_KEY environment variable (or --api-key)

Example:
  python3 pptx_translate_auto.py \
    --src "/path/file.pptx" \
    --target-lang Russian \
    --out "/path/file_RU.pptx"
"""

from __future__ import annotations

import argparse
import json
import os
import re
import ssl
import sys
import time
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path
from typing import Callable, Iterable
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen
from xml.sax.saxutils import escape


NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
NS_A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
NS_A16 = "http://schemas.microsoft.com/office/drawing/2014/main"
NS_MA14 = "http://schemas.microsoft.com/office/mac/drawingml/2011/main"
NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
SCRIPT_DIR = Path(__file__).resolve().parent
LANGUAGE_ALIASES_FILE = SCRIPT_DIR / "language_aliases.txt"
DEFAULT_PRESERVE_PATTERNS_FILE = SCRIPT_DIR / "default_preserve_patterns.txt"
TARGET_XML_RE = re.compile(r"^ppt/(slides/slide\d+\.xml|notesSlides/notesSlide\d+\.xml)$")
SLIDE_NUM_RE = re.compile(r"(?:slide|notesSlide)(\d+)\.xml$")
SLIDE_XML_NAME_RE = re.compile(r"^ppt/slides/slide\d+\.xml$")
NOTES_XML_NAME_RE = re.compile(r"^ppt/notesSlides/notesSlide\d+\.xml$")
RUN_TAG_TOKEN_RE = re.compile(r"\[\[(/?R):(\d+)\]\]")
PARA_TAG_TOKEN_RE = re.compile(r"\[\[(/?P):(\d+)\]\]")

# Matches both <a:t>...</a:t> and self-closing <a:t />
TEXT_TOKEN_RE = re.compile(
    r'(?P<self><a:t(?P<self_attrs>\s[^<>]*?)?\s*/>)|'
    r'(?P<full_open><a:t(?P<full_attrs>\s[^<>]*?)?>)(?P<full_text>.*?)(?P<full_close></a:t>)',
    re.DOTALL,
)

DEFAULT_PRESERVE_PATTERNS_FALLBACK = [
    r"^\s*$",
    r"^[\d\s\W_]+$",  # numbers / punctuation only
    r"^(?:HCL|HCLSoftware)\b",
    r"^(?:Gartner|Forbes|New Relic|Prime)\b",
    r"^(?:ROI|AIOps|GenAI|ServiceDesk|Open Telemetry|MELT)\b",
    r"^(?:PCI DSS|NIST CSF|HIPAA|FISMA|CISA KEV|DORA|NIS ?2|RBI|BFSI)\b",
]

LANGUAGE_ALIASES_FALLBACK = {
    "russian": "RU",
    "русский": "RU",
    "german": "DE",
    "deutsch": "DE",
    "french": "FR",
    "spanish": "ES",
    "italian": "IT",
    "portuguese": "PT",
    "slovak": "SK",
    "slovakian": "SK",
    "polish": "PL",
    "ukrainian": "UA",
    "japanese": "JA",
    "chinese": "ZH",
}

EMU_PER_PT = 12700
DEFAULT_MIN_FONT_PT = 12.0
DEFAULT_UNRESOLVED_MIN_FONT_PT = 11.0
DEFAULT_LINE_HEIGHT_RATIO = 1.15
DEFAULT_HEIGHT_SAFETY_RATIO = 0.9

ET.register_namespace("a", NS_A)
ET.register_namespace("p", NS_P)
ET.register_namespace("r", NS_R)
ET.register_namespace("mc", NS_MC)
ET.register_namespace("p14", NS_P14)
ET.register_namespace("a14", NS_A14)
ET.register_namespace("a16", NS_A16)
ET.register_namespace("ma14", NS_MA14)
ET.register_namespace("m", NS_M)


def slide_num_from_name(name: str) -> int:
    m = SLIDE_NUM_RE.search(name)
    return int(m.group(1)) if m else -1


def iter_target_xml(z: zipfile.ZipFile) -> Iterable[str]:
    names = [n for n in z.namelist() if TARGET_XML_RE.match(n)]
    return sorted(names, key=lambda n: (0 if "/slides/" in n else 1, slide_num_from_name(n)))


def extract_runs_from_xml(xml_text: str) -> list[str]:
    root = ET.fromstring(xml_text.encode("utf-8"))
    return [(t.text or "") for t in root.findall(f".//{{{NS_A}}}t")]


def is_slide_xml_name(name: str) -> bool:
    return bool(SLIDE_XML_NAME_RE.match(name))


def is_notes_xml_name(name: str) -> bool:
    return bool(NOTES_XML_NAME_RE.match(name))


def build_marked_paragraph_text(run_texts: list[str]) -> str:
    parts = []
    for i, text in enumerate(run_texts):
        parts.append(f"[[R:{i}]]{text}[[/R:{i}]]")
    return "".join(parts)


def is_marked_slide_paragraph_string(text: str) -> bool:
    return text.startswith("[[R:0]]") and "[[/R:0]]" in text


def strip_run_tags(marked_text: str) -> str:
    return RUN_TAG_TOKEN_RE.sub("", marked_text)


def is_marked_slide_shape_string(text: str) -> bool:
    return text.startswith("[[P:0]]") and "[[/P:0]]" in text


def strip_slide_block_tags(marked_text: str) -> str:
    return strip_run_tags(PARA_TAG_TOKEN_RE.sub("", marked_text))


def parse_marked_paragraph_text(marked_text: str, expected_count: int) -> list[str] | None:
    out = [""] * expected_count
    seen: set[int] = set()
    pos = 0
    while pos < len(marked_text):
        m_open = RUN_TAG_TOKEN_RE.match(marked_text, pos)
        if not m_open or m_open.group(1) != "R":
            if marked_text[pos:].strip() == "":
                break
            return None
        idx = int(m_open.group(2))
        if idx < 0 or idx >= expected_count or idx in seen:
            return None
        pos = m_open.end()

        close_token = f"[[/R:{idx}]]"
        close_pos = marked_text.find(close_token, pos)
        if close_pos < 0:
            return None
        out[idx] = marked_text[pos:close_pos]
        pos = close_pos + len(close_token)
        seen.add(idx)

    if len(seen) != expected_count:
        return None
    return out


def slide_paragraph_marked_strings(xml_text: str) -> list[str]:
    root = ET.fromstring(xml_text.encode("utf-8"))
    out: list[str] = []
    for p in root.findall(f".//{{{NS_A}}}p"):
        p_runs = [(t.text or "") for t in p.findall(f".//{{{NS_A}}}t")]
        if not p_runs:
            continue
        out.append(build_marked_paragraph_text(p_runs))
    return out


def extract_slide_text_blocks(xml_text: str) -> list[list[list[str]]]:
    """
    Return slide text blocks in document order.
    Each block is a txBody represented as a list of paragraphs, each paragraph is
    a list of run texts in order.
    """
    root = ET.fromstring(xml_text.encode("utf-8"))
    blocks: list[list[list[str]]] = []
    txbody_tags = {f"{{{NS_A}}}txBody", f"{{{NS_P}}}txBody"}
    for txb in root.iter():
        if txb.tag not in txbody_tags:
            continue
        paras: list[list[str]] = []
        for p in txb.findall(f"./{{{NS_A}}}p"):
            p_runs = [(t.text or "") for t in p.findall(f".//{{{NS_A}}}t")]
            if p_runs:
                paras.append(p_runs)
        if paras:
            blocks.append(paras)
    return blocks


def build_marked_shape_text(shape_paragraphs: list[list[str]]) -> str:
    parts: list[str] = []
    for p_idx, run_texts in enumerate(shape_paragraphs):
        parts.append(f"[[P:{p_idx}]]")
        parts.append(build_marked_paragraph_text(run_texts))
        parts.append(f"[[/P:{p_idx}]]")
    return "".join(parts)


def parse_marked_shape_text(marked_text: str, expected_shape: list[list[str]]) -> list[list[str]] | None:
    out: list[list[str]] = []
    pos = 0
    expected_paragraph_count = len(expected_shape)

    for p_idx, expected_runs in enumerate(expected_shape):
        open_token = f"[[P:{p_idx}]]"
        close_token = f"[[/P:{p_idx}]]"

        if not marked_text.startswith(open_token, pos):
            if marked_text[pos:].strip() == "":
                return None
            return None
        pos += len(open_token)

        close_pos = marked_text.find(close_token, pos)
        if close_pos < 0:
            return None
        inner = marked_text[pos:close_pos]
        parsed_runs = parse_marked_paragraph_text(inner, len(expected_runs))
        if parsed_runs is None:
            return None
        out.append(parsed_runs)
        pos = close_pos + len(close_token)

    if marked_text[pos:].strip():
        return None
    if len(out) != expected_paragraph_count:
        return None
    return out


def slide_shape_marked_strings(xml_text: str) -> list[str]:
    return [build_marked_shape_text(shape) for shape in extract_slide_text_blocks(xml_text)]


def build_slide_runs_with_paragraph_translation(
    xml_text: str,
    translations: dict[str, str],
    exact_preserve: set[str],
    preserve_patterns: list[re.Pattern],
) -> list[str]:
    root = ET.fromstring(xml_text.encode("utf-8"))
    out_runs: list[str] = []
    fallback_all = extract_runs_from_xml(xml_text)

    for p in root.findall(f".//{{{NS_A}}}p"):
        p_runs = [(t.text or "") for t in p.findall(f".//{{{NS_A}}}t")]
        if not p_runs:
            continue

        marked_source = build_marked_paragraph_text(p_runs)
        marked_translated = translations.get(marked_source)
        if marked_translated:
            parsed = parse_marked_paragraph_text(marked_translated, len(p_runs))
            if parsed is not None:
                out_runs.extend(parsed)
                continue

        # Fallback: preserve previous run-by-run behavior if paragraph tags were not
        # returned correctly by the model.
        for s in p_runs:
            if s in translations:
                out_runs.append(translations[s])
            elif should_preserve(s, exact_preserve, preserve_patterns):
                out_runs.append(s)
            else:
                out_runs.append(s)

    if len(out_runs) != len(fallback_all):
        return fallback_all
    return out_runs


def build_slide_runs_with_shape_translation(
    xml_text: str,
    translations: dict[str, str],
    exact_preserve: set[str],
    preserve_patterns: list[re.Pattern],
) -> list[str]:
    blocks = extract_slide_text_blocks(xml_text)
    out_runs: list[str] = []
    fallback_all = extract_runs_from_xml(xml_text)

    for shape in blocks:
        marked_source = build_marked_shape_text(shape)
        marked_translated = translations.get(marked_source)
        if marked_translated:
            parsed_shape = parse_marked_shape_text(marked_translated, shape)
            if parsed_shape is not None:
                for p_runs in parsed_shape:
                    out_runs.extend(p_runs)
                continue

        # Fallback 1: paragraph-level translation if available (legacy cache / model marker issue)
        for p_runs in shape:
            marked_paragraph = build_marked_paragraph_text(p_runs)
            marked_p_t = translations.get(marked_paragraph)
            if marked_p_t:
                parsed_p = parse_marked_paragraph_text(marked_p_t, len(p_runs))
                if parsed_p is not None:
                    out_runs.extend(parsed_p)
                    continue

            # Fallback 2: run-by-run
            for s in p_runs:
                if s in translations:
                    out_runs.append(translations[s])
                elif should_preserve(s, exact_preserve, preserve_patterns):
                    out_runs.append(s)
                else:
                    out_runs.append(s)

    if len(out_runs) != len(fallback_all):
        return fallback_all
    return out_runs


def should_translate_notes_paragraph(joined: str, runs: list[str]) -> bool:
    """
    Detect heavily fragmented notes paragraphs where run-by-run translation is
    likely to produce ungrammatical output.
    """
    text = joined.strip()
    if not text:
        return False
    if len(runs) < 6 or len(text) < 60:
        return False
    alpha_count = sum(ch.isalpha() for ch in text)
    if alpha_count < 30:
        return False
    short_runs = sum(1 for r in runs if r.strip() and len(r.strip()) <= 8)
    return short_runs >= max(4, len(runs) // 2)


def notes_paragraph_joined_strings(xml_text: str) -> list[str]:
    root = ET.fromstring(xml_text.encode("utf-8"))
    out: list[str] = []
    for p in root.findall(f".//{{{NS_A}}}p"):
        p_runs = [(t.text or "") for t in p.findall(f".//{{{NS_A}}}t")]
        if not p_runs:
            continue
        joined = "".join(p_runs)
        if should_translate_notes_paragraph(joined, p_runs):
            out.append(joined)
    return out


def build_notes_runs_with_paragraph_translation(
    xml_text: str,
    translations: dict[str, str],
    exact_preserve: set[str],
    preserve_patterns: list[re.Pattern],
) -> list[str]:
    """
    For fragmented notes paragraphs, use a paragraph-level translation and place
    it into the first run, clearing the remaining runs. This keeps the XML run
    count stable while giving the model enough context for fluent translation.
    """
    root = ET.fromstring(xml_text.encode("utf-8"))
    out_runs: list[str] = []
    for p in root.findall(f".//{{{NS_A}}}p"):
        p_runs = [(t.text or "") for t in p.findall(f".//{{{NS_A}}}t")]
        if not p_runs:
            continue

        joined = "".join(p_runs)
        if should_translate_notes_paragraph(joined, p_runs):
            translated = translations.get(joined)
            if translated and translated != joined:
                out_runs.append(translated)
                out_runs.extend([""] * (len(p_runs) - 1))
                continue

        for s in p_runs:
            if s in translations:
                out_runs.append(translations[s])
            elif should_preserve(s, exact_preserve, preserve_patterns):
                out_runs.append(s)
            else:
                out_runs.append(s)
    return out_runs


def replace_text_runs_keep_structure(orig_xml: str, new_runs: list[str]) -> tuple[str, int]:
    idx = 0

    def repl(m: re.Match) -> str:
        nonlocal idx
        if idx >= len(new_runs):
            return m.group(0)
        value = new_runs[idx]
        idx += 1
        value_esc = escape(value)

        if m.group("self") is not None:
            attrs = m.group("self_attrs") or ""
            if value == "":
                return m.group("self")
            return f"<a:t{attrs}>{value_esc}</a:t>"
        return f"{m.group('full_open')}{value_esc}{m.group('full_close')}"

    out_xml = TEXT_TOKEN_RE.sub(repl, orig_xml)
    return out_xml, idx


def emu_to_pt(value: int) -> float:
    return value / EMU_PER_PT


def qn(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


def child_attr_int(el: ET.Element | None, name: str, default: int = 0) -> int:
    if el is None:
        return default
    raw = el.get(name)
    if raw is None:
        return default
    try:
        return int(raw)
    except ValueError:
        return default


def shape_name(sp: ET.Element) -> str:
    c_nv_pr = sp.find(f"./{{{NS_P}}}nvSpPr/{{{NS_P}}}cNvPr")
    if c_nv_pr is None:
        return "(unnamed shape)"
    return c_nv_pr.get("name") or f"shape-{c_nv_pr.get('id', '?')}"


def shape_size_pt(sp: ET.Element) -> tuple[float, float] | None:
    ext = sp.find(f"./{{{NS_P}}}spPr/{{{NS_A}}}xfrm/{{{NS_A}}}ext")
    if ext is None:
        return None
    cx = child_attr_int(ext, "cx")
    cy = child_attr_int(ext, "cy")
    if cx <= 0 or cy <= 0:
        return None
    return emu_to_pt(cx), emu_to_pt(cy)


def shape_text_paragraphs(tx_body: ET.Element) -> list[str]:
    paragraphs: list[str] = []
    for p in tx_body.findall(f"./{{{NS_A}}}p"):
        text = "".join((t.text or "") for t in p.findall(f".//{{{NS_A}}}t"))
        paragraphs.append(text)
    return paragraphs


def nonempty_paragraph_elements(tx_body: ET.Element) -> list[ET.Element]:
    out: list[ET.Element] = []
    for p in tx_body.findall(f"./{{{NS_A}}}p"):
        text = "".join((t.text or "") for t in p.findall(f".//{{{NS_A}}}t")).strip()
        if text:
            out.append(p)
    return out


def iter_text_size_nodes(tx_body: ET.Element) -> Iterable[ET.Element]:
    for node in tx_body.iter():
        if node.tag in {qn(NS_A, "rPr"), qn(NS_A, "endParaRPr"), qn(NS_A, "defRPr")}:
            yield node


def iter_paragraph_size_nodes(p: ET.Element) -> Iterable[ET.Element]:
    for node in p.iter():
        if node.tag in {qn(NS_A, "rPr"), qn(NS_A, "endParaRPr"), qn(NS_A, "defRPr")}:
            yield node


def dominant_font_size_pt(tx_body: ET.Element) -> float | None:
    sizes: list[int] = []
    for node in iter_text_size_nodes(tx_body):
        raw = node.get("sz")
        if raw is None:
            continue
        try:
            size = int(raw)
        except ValueError:
            continue
        if size > 0:
            sizes.append(size)
    if not sizes:
        return None
    return max(set(sizes), key=sizes.count) / 100.0


def set_font_size_pt(tx_body: ET.Element, font_pt: float) -> None:
    value = str(max(100, int(round(font_pt * 100))))
    for node in iter_text_size_nodes(tx_body):
        if node.get("sz") is not None:
            node.set("sz", value)


def capture_font_sizes(tx_body: ET.Element) -> list[tuple[ET.Element, int]]:
    captured: list[tuple[ET.Element, int]] = []
    for node in iter_text_size_nodes(tx_body):
        raw = node.get("sz")
        if raw is None:
            continue
        try:
            size = int(raw)
        except ValueError:
            continue
        if size > 0:
            captured.append((node, size))
    return captured


def capture_font_sizes_for_paragraphs(paragraphs: list[ET.Element]) -> list[tuple[ET.Element, int]]:
    captured: list[tuple[ET.Element, int]] = []
    for p in paragraphs:
        for node in iter_paragraph_size_nodes(p):
            raw = node.get("sz")
            if raw is None:
                continue
            try:
                size = int(raw)
            except ValueError:
                continue
            if size > 0:
                captured.append((node, size))
    return captured


def scale_font_sizes(
    captured_sizes: list[tuple[ET.Element, int]],
    base_font_pt_before: float,
    base_font_pt_after: float,
    min_font_pt: float,
) -> None:
    scale = base_font_pt_after / max(base_font_pt_before, 0.1)
    min_units = int(round(min_font_pt * 100))
    for node, original_size in captured_sizes:
        scaled = int(round(original_size * scale))
        node.set("sz", str(max(min_units, scaled)))


def paragraph_dominant_font_size_pt(p: ET.Element) -> float | None:
    sizes: list[int] = []
    for node in iter_paragraph_size_nodes(p):
        raw = node.get("sz")
        if raw is None:
            continue
        try:
            size = int(raw)
        except ValueError:
            continue
        if size > 0:
            sizes.append(size)
    if not sizes:
        return None
    return max(set(sizes), key=sizes.count) / 100.0


def paragraph_bold_ratio(p: ET.Element) -> float:
    weighted_bold = 0
    weighted_total = 0
    for r in p.findall(f".//{{{NS_A}}}r"):
        text = "".join((t.text or "") for t in r.findall(f".//{{{NS_A}}}t"))
        weight = max(1, len(text.strip()))
        r_pr = r.find(f"./{{{NS_A}}}rPr")
        is_bold = r_pr is not None and r_pr.get("b") == "1"
        weighted_total += weight
        if is_bold:
            weighted_bold += weight
    if weighted_total == 0:
        end_r_pr = p.find(f"./{{{NS_A}}}endParaRPr")
        return 1.0 if end_r_pr is not None and end_r_pr.get("b") == "1" else 0.0
    return weighted_bold / weighted_total


def detect_headline_first_block(tx_body: ET.Element) -> tuple[bool, float | None, float | None]:
    paragraphs = nonempty_paragraph_elements(tx_body)
    if len(paragraphs) < 2:
        return False, None, None

    first = paragraphs[0]
    rest = paragraphs[1:]
    first_text = "".join((t.text or "") for t in first.findall(f".//{{{NS_A}}}t")).strip()
    if len(first_text) > 24:
        return False, None, None

    first_size = paragraph_dominant_font_size_pt(first)
    rest_sizes = [paragraph_dominant_font_size_pt(p) for p in rest]
    rest_sizes = [s for s in rest_sizes if s is not None]
    if first_size is None or not rest_sizes:
        return False, None, None
    rest_size = max(set(rest_sizes), key=rest_sizes.count)

    if first_size < rest_size * 1.25:
        return False, first_size, rest_size
    if paragraph_bold_ratio(first) < 0.8:
        return False, first_size, rest_size
    return True, first_size, rest_size


def set_autofit_mode(body_pr: ET.Element, mode: str) -> None:
    for child in list(body_pr):
        if child.tag in {qn(NS_A, "noAutofit"), qn(NS_A, "spAutoFit"), qn(NS_A, "normAutofit")}:
            body_pr.remove(child)
    if mode == "noAutofit":
        body_pr.append(ET.Element(qn(NS_A, "noAutofit")))
        return
    if mode == "spAutoFit":
        body_pr.append(ET.Element(qn(NS_A, "spAutoFit")))
        return
    body_pr.append(ET.Element(qn(NS_A, "normAutofit")))


def detect_autofit_mode(body_pr: ET.Element) -> str:
    for child in body_pr:
        if child.tag == qn(NS_A, "normAutofit"):
            return "normAutofit"
        if child.tag == qn(NS_A, "spAutoFit"):
            return "spAutoFit"
        if child.tag == qn(NS_A, "noAutofit"):
            return "noAutofit"
    return "unset"


def is_display_title_block(
    paragraphs: list[str],
    font_pt_before: float,
    headline_first: bool,
    is_bullets: bool,
) -> bool:
    nonempty = [p.strip() for p in paragraphs if p.strip()]
    if is_bullets or headline_first:
        return False
    if font_pt_before < 30.0:
        return False
    if len(nonempty) > 2:
        return False
    if len(" ".join(nonempty)) > 80:
        return False
    return all(len(p) <= 40 for p in nonempty)


def estimate_text_width_units(text: str) -> float:
    total = 0.0
    for ch in text:
        if ch.isspace():
            total += 0.33
        elif ch in ".,:;!'`|":
            total += 0.22
        elif ch in "-_/\\()[]{}":
            total += 0.3
        elif ch.isdigit():
            total += 0.56
        elif ch in "ilIjtfr":
            total += 0.34
        elif ch in "wmWMQO@%&":
            total += 0.88
        elif ch.isupper():
            total += 0.67
        else:
            total += 0.56
    return total


def estimate_wrapped_lines(text: str, width_pt: float, font_pt: float) -> int:
    stripped = text.strip()
    if not stripped:
        return 1

    max_units_per_line = max(1.0, width_pt / max(1.0, font_pt))
    lines = 1
    current_units = 0.0
    words = stripped.split()
    if not words:
        return 1

    for word in words:
        word_units = estimate_text_width_units(word)
        gap_units = 0.33 if current_units > 0 else 0.0
        if current_units and current_units + gap_units + word_units > max_units_per_line:
            lines += 1
            current_units = 0.0

        if word_units > max_units_per_line:
            extra_lines = max(1, int((word_units + max_units_per_line - 1) // max_units_per_line))
            if current_units == 0:
                lines += extra_lines - 1
            else:
                lines += extra_lines
            current_units = word_units % max_units_per_line
            if current_units == 0:
                current_units = max_units_per_line
            continue

        current_units += gap_units + word_units
    return max(1, lines)


def estimate_text_block_height_pt(tx_body: ET.Element, font_pt: float, usable_width_pt: float) -> float:
    total_height = 0.0
    paragraphs = tx_body.findall(f"./{{{NS_A}}}p")
    for p in paragraphs:
        text = "".join((t.text or "") for t in p.findall(f".//{{{NS_A}}}t"))
        lines = estimate_wrapped_lines(text, usable_width_pt, font_pt)

        p_pr = p.find(f"./{{{NS_A}}}pPr")
        line_ratio = DEFAULT_LINE_HEIGHT_RATIO
        if p_pr is not None:
            ln_spc = p_pr.find(f"./{{{NS_A}}}lnSpc")
            if ln_spc is not None:
                spc_pct = ln_spc.find(f"./{{{NS_A}}}spcPct")
                spc_pts = ln_spc.find(f"./{{{NS_A}}}spcPts")
                if spc_pct is not None:
                    line_ratio = max(0.8, child_attr_int(spc_pct, "val", 100000) / 100000.0)
                elif spc_pts is not None:
                    line_ratio = max(0.8, child_attr_int(spc_pts, "val", 0) / 100.0 / max(font_pt, 1.0))
        total_height += lines * font_pt * line_ratio

        if p_pr is not None:
            spc_bef = p_pr.find(f"./{{{NS_A}}}spcBef/{{{NS_A}}}spcPts")
            spc_aft = p_pr.find(f"./{{{NS_A}}}spcAft/{{{NS_A}}}spcPts")
            if spc_bef is not None:
                total_height += child_attr_int(spc_bef, "val") / 100.0
            if spc_aft is not None:
                total_height += child_attr_int(spc_aft, "val") / 100.0
    return total_height


def estimate_text_block_height_actual_pt(
    tx_body: ET.Element,
    usable_width_pt: float,
    fallback_font_pt: float,
) -> float:
    total_height = 0.0
    paragraphs = tx_body.findall(f"./{{{NS_A}}}p")
    for p in paragraphs:
        text = "".join((t.text or "") for t in p.findall(f".//{{{NS_A}}}t"))
        paragraph_font_pt = paragraph_dominant_font_size_pt(p) or fallback_font_pt
        lines = estimate_wrapped_lines(text, usable_width_pt, paragraph_font_pt)
        line_ratio = paragraph_line_spacing_ratio(p, paragraph_font_pt)
        total_height += lines * paragraph_font_pt * line_ratio

        p_pr = p.find(f"./{{{NS_A}}}pPr")
        if p_pr is not None:
            spc_bef = p_pr.find(f"./{{{NS_A}}}spcBef/{{{NS_A}}}spcPts")
            spc_aft = p_pr.find(f"./{{{NS_A}}}spcAft/{{{NS_A}}}spcPts")
            if spc_bef is not None:
                total_height += child_attr_int(spc_bef, "val") / 100.0
            if spc_aft is not None:
                total_height += child_attr_int(spc_aft, "val") / 100.0
    return total_height


def is_bullet_list_shape(tx_body: ET.Element) -> bool:
    bullet_paragraphs = 0
    nonempty_paragraphs = 0
    for p in tx_body.findall(f"./{{{NS_A}}}p"):
        text = "".join((t.text or "") for t in p.findall(f".//{{{NS_A}}}t")).strip()
        if not text:
            continue
        nonempty_paragraphs += 1
        p_pr = p.find(f"./{{{NS_A}}}pPr")
        if p_pr is None:
            continue
        if p_pr.find(f"./{{{NS_A}}}buNone") is None:
            bullet_paragraphs += 1
    return nonempty_paragraphs >= 3 and bullet_paragraphs >= max(2, nonempty_paragraphs // 2)


def paragraph_line_spacing_ratio(p: ET.Element, font_pt: float) -> float:
    p_pr = p.find(f"./{{{NS_A}}}pPr")
    line_ratio = DEFAULT_LINE_HEIGHT_RATIO
    if p_pr is None:
        return line_ratio
    ln_spc = p_pr.find(f"./{{{NS_A}}}lnSpc")
    if ln_spc is None:
        return line_ratio
    spc_pct = ln_spc.find(f"./{{{NS_A}}}spcPct")
    spc_pts = ln_spc.find(f"./{{{NS_A}}}spcPts")
    if spc_pct is not None:
        return max(0.8, child_attr_int(spc_pct, "val", 100000) / 100000.0)
    if spc_pts is not None:
        return max(0.8, child_attr_int(spc_pts, "val", 0) / 100.0 / max(font_pt, 1.0))
    return line_ratio


def set_max_line_spacing_pct(tx_body: ET.Element, max_ratio: float) -> bool:
    changed = False
    target_val = str(int(round(max_ratio * 100000)))
    for p in tx_body.findall(f"./{{{NS_A}}}p"):
        p_pr = p.find(f"./{{{NS_A}}}pPr")
        if p_pr is None:
            continue
        ln_spc = p_pr.find(f"./{{{NS_A}}}lnSpc")
        if ln_spc is None:
            continue
        spc_pct = ln_spc.find(f"./{{{NS_A}}}spcPct")
        if spc_pct is not None:
            current_val = child_attr_int(spc_pct, "val", 100000)
            if current_val > int(target_val):
                spc_pct.set("val", target_val)
                changed = True
            continue
        spc_pts = ln_spc.find(f"./{{{NS_A}}}spcPts")
        if spc_pts is not None:
            ln_spc.remove(spc_pts)
            ln_spc.append(ET.Element(qn(NS_A, "spcPct"), {"val": target_val}))
            changed = True
    return changed


def fit_textbox_in_shape(
    xml_name: str,
    sp: ET.Element,
    min_font_pt: float,
) -> dict[str, object] | None:
    tx_body = sp.find(f"./{{{NS_P}}}txBody")
    if tx_body is None:
        return None

    paragraphs = shape_text_paragraphs(tx_body)
    joined_text = "\n".join(paragraphs).strip()
    alpha_count = sum(ch.isalpha() for ch in joined_text)
    if alpha_count < 12:
        return None
    nonempty_paragraphs = [p for p in paragraphs if p.strip()]

    size = shape_size_pt(sp)
    if size is None:
        return None
    width_pt, height_pt = size
    if width_pt < 40 or height_pt < 20:
        return None

    body_pr = tx_body.find(f"./{{{NS_A}}}bodyPr")
    if body_pr is None:
        return None
    autofit_mode_before = detect_autofit_mode(body_pr)
    captured_sizes = capture_font_sizes(tx_body)
    headline_first, headline_font_pt, body_font_pt = detect_headline_first_block(tx_body)
    paragraph_elements = nonempty_paragraph_elements(tx_body)
    body_paragraphs = paragraph_elements[1:] if headline_first and len(paragraph_elements) >= 2 else []
    body_captured_sizes = capture_font_sizes_for_paragraphs(body_paragraphs) if body_paragraphs else []

    usable_width_pt = width_pt - emu_to_pt(child_attr_int(body_pr, "lIns")) - emu_to_pt(child_attr_int(body_pr, "rIns"))
    usable_height_pt = height_pt - emu_to_pt(child_attr_int(body_pr, "tIns")) - emu_to_pt(child_attr_int(body_pr, "bIns"))
    usable_width_pt = max(12.0, usable_width_pt)
    usable_height_pt = max(12.0, usable_height_pt)
    safe_height_pt = usable_height_pt * DEFAULT_HEIGHT_SAFETY_RATIO

    font_pt_before = dominant_font_size_pt(tx_body)
    if font_pt_before is None or font_pt_before <= min_font_pt:
        return None

    estimated_before = estimate_text_block_height_actual_pt(tx_body, usable_width_pt, font_pt_before)
    is_bullets = is_bullet_list_shape(tx_body)
    display_title_block = is_display_title_block(
        nonempty_paragraphs,
        font_pt_before=font_pt_before,
        headline_first=headline_first,
        is_bullets=is_bullets,
    )
    line_spacing_before = max(paragraph_line_spacing_ratio(p, font_pt_before) for p in tx_body.findall(f"./{{{NS_A}}}p"))
    long_text_block = (
        len(joined_text) >= 180
        or len(nonempty_paragraphs) >= 3
        or any(len(p.strip()) >= 120 for p in nonempty_paragraphs)
    )
    force_shrink_mode = autofit_mode_before == "spAutoFit" and long_text_block and not display_title_block

    if not force_shrink_mode and estimated_before <= safe_height_pt:
        return None

    candidate = font_pt_before
    fitted = False
    line_spacing_adjustments: list[float] = []
    unresolved_min_font_pt = DEFAULT_UNRESOLVED_MIN_FONT_PT

    if headline_first and body_font_pt is not None and body_captured_sizes:
        selective_candidate = body_font_pt
        while selective_candidate > min_font_pt:
            selective_candidate = max(min_font_pt, selective_candidate - 0.5)
            scale_font_sizes(
                body_captured_sizes,
                base_font_pt_before=body_font_pt,
                base_font_pt_after=selective_candidate,
                min_font_pt=min(unresolved_min_font_pt, selective_candidate),
            )
            estimated = estimate_text_block_height_actual_pt(tx_body, usable_width_pt, font_pt_before)
            if estimated <= safe_height_pt:
                candidate = selective_candidate
                fitted = True
                break

        if not fitted and is_bullets:
            for ratio in (1.10, 1.00):
                changed = set_max_line_spacing_pct(tx_body, ratio)
                if changed:
                    line_spacing_adjustments.append(ratio)
                estimated = estimate_text_block_height_actual_pt(tx_body, usable_width_pt, font_pt_before)
                if estimated <= safe_height_pt:
                    candidate = selective_candidate
                    fitted = True
                    break

    if not fitted:
        while candidate > min_font_pt:
            candidate = max(min_font_pt, candidate - 0.5)
            if captured_sizes:
                scale_font_sizes(
                    captured_sizes,
                    base_font_pt_before=font_pt_before,
                    base_font_pt_after=candidate,
                    min_font_pt=min(unresolved_min_font_pt, candidate),
                )
            else:
                set_font_size_pt(tx_body, candidate)
            estimated = estimate_text_block_height_actual_pt(tx_body, usable_width_pt, candidate)
            if estimated <= safe_height_pt:
                fitted = True
                break

        if not fitted and is_bullets:
            for ratio in (1.10, 1.00):
                changed = set_max_line_spacing_pct(tx_body, ratio)
                if changed:
                    line_spacing_adjustments.append(ratio)
                estimated = estimate_text_block_height_actual_pt(tx_body, usable_width_pt, candidate)
                if estimated <= safe_height_pt:
                    fitted = True
                    break

        if not fitted and candidate <= min_font_pt and min_font_pt > unresolved_min_font_pt:
            while candidate > unresolved_min_font_pt:
                candidate = max(unresolved_min_font_pt, candidate - 0.5)
                if captured_sizes:
                    scale_font_sizes(
                        captured_sizes,
                        base_font_pt_before=font_pt_before,
                        base_font_pt_after=candidate,
                        min_font_pt=min(unresolved_min_font_pt, candidate),
                    )
                else:
                    set_font_size_pt(tx_body, candidate)
                estimated = estimate_text_block_height_actual_pt(tx_body, usable_width_pt, candidate)
                if estimated <= safe_height_pt:
                    fitted = True
                    break
                if not fitted and is_bullets and not line_spacing_adjustments:
                    for ratio in (1.10, 1.00):
                        changed = set_max_line_spacing_pct(tx_body, ratio)
                        if changed:
                            line_spacing_adjustments.append(ratio)
                        estimated = estimate_text_block_height_actual_pt(tx_body, usable_width_pt, candidate)
                        if estimated <= safe_height_pt:
                            fitted = True
                            break
                    if fitted:
                        break

    if not fitted and display_title_block:
        if captured_sizes:
            for node, original_size in captured_sizes:
                node.set("sz", str(original_size))
        set_autofit_mode(body_pr, "noAutofit")
        return None

    # Keep display-title blocks fixed for predictable manual editing, but
    # preserve PowerPoint's original shape autofit behavior for dense content
    # boxes where its own layout engine is usually more reliable than our
    # approximation.
    if display_title_block:
        set_autofit_mode(body_pr, "noAutofit")
    elif autofit_mode_before == "spAutoFit":
        set_autofit_mode(body_pr, "spAutoFit")
    else:
        set_autofit_mode(body_pr, "noAutofit")
    final_font_pt = dominant_font_size_pt(tx_body) or candidate
    final_estimated = estimate_text_block_height_actual_pt(tx_body, usable_width_pt, final_font_pt)

    return {
        "file": xml_name,
        "shape_name": shape_name(sp),
        "text_sample": joined_text[:160],
        "autofit_mode_before": autofit_mode_before,
        "autofit_mode_after": detect_autofit_mode(body_pr),
        "headline_first": headline_first,
        "headline_font_pt": round(headline_font_pt, 2) if headline_font_pt is not None else None,
        "body_font_pt": round(body_font_pt, 2) if body_font_pt is not None else None,
        "is_bullet_list": is_bullets,
        "line_spacing_before": round(line_spacing_before, 2),
        "line_spacing_adjustments": line_spacing_adjustments,
        "font_pt_before": round(font_pt_before, 2),
        "font_pt_after": round(final_font_pt, 2),
        "usable_width_pt": round(usable_width_pt, 2),
        "usable_height_pt": round(usable_height_pt, 2),
        "safe_height_pt": round(safe_height_pt, 2),
        "estimated_height_before_pt": round(estimated_before, 2),
        "estimated_height_after_pt": round(final_estimated, 2),
        "forced_from_sp_autofit": force_shrink_mode,
        "fitted": fitted,
    }


def postprocess_text_fit(
    xml_name: str,
    xml_text: str,
    min_font_pt: float,
) -> tuple[str, list[dict[str, object]]]:
    if not is_slide_xml_name(xml_name):
        return xml_text, []

    root = ET.fromstring(xml_text.encode("utf-8"))
    adjustments: list[dict[str, object]] = []
    for sp in root.findall(f".//{{{NS_P}}}sp"):
        adjusted = fit_textbox_in_shape(xml_name, sp, min_font_pt=min_font_pt)
        if adjusted is not None:
            adjustments.append(adjusted)

    if not adjustments:
        return xml_text, []
    return ET.tostring(root, encoding="utf-8", xml_declaration=True).decode("utf-8"), adjustments


def compile_preserve_patterns(patterns: list[str]) -> list[re.Pattern]:
    return [re.compile(p) for p in patterns]


def read_text_lines(path: Path) -> list[str]:
    lines: list[str] = []
    for raw in path.read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        lines.append(line)
    return lines


def load_language_aliases(path: Path) -> dict[str, str]:
    if not path.exists():
        return dict(LANGUAGE_ALIASES_FALLBACK)
    aliases: dict[str, str] = {}
    for line in read_text_lines(path):
        if "=" not in line:
            raise ValueError(f"Invalid alias line (expected alias=CODE): {line}")
        alias, code = line.split("=", 1)
        alias = alias.strip().lower()
        code = code.strip().upper()
        if not alias or not code:
            raise ValueError(f"Invalid alias line (empty key/value): {line}")
        aliases[alias] = code
    return aliases


def load_default_preserve_patterns(path: Path) -> list[str]:
    if not path.exists():
        return list(DEFAULT_PRESERVE_PATTERNS_FALLBACK)
    return read_text_lines(path)


def should_preserve(text: str, exact_preserve: set[str], preserve_patterns: list[re.Pattern]) -> bool:
    # Preserve filtering is intentionally disabled: all strings should be eligible for translation.
    return False


def code_suffix_from_target(target_lang: str) -> str:
    aliases = load_language_aliases(LANGUAGE_ALIASES_FILE)
    key = target_lang.strip().lower()
    if key in aliases:
        return aliases[key]
    cleaned = re.sub(r"[^A-Za-z]", "", target_lang.upper())
    return (cleaned[:8] or "TR")


def default_output_path(src: Path, target_lang: str) -> Path:
    suffix = code_suffix_from_target(target_lang)
    return src.with_name(f"{src.stem}_{suffix}{src.suffix}")



def openai_compatible_translate_batch(
    strings: list[str],
    target_lang: str,
    model: str,
    timeout_sec: int,
    glossary: dict[str, str],
    preserve_terms: list[str],
    base_url: str,
    auth_header: str | None,
    json_mode: bool = False,
) -> dict[str, str]:
    """Translate via any OpenAI-compatible Chat Completions endpoint (stdlib only)."""
    system_prompt = (
        "You are a professional technical translator. "
        "Translate from English into the requested target language. "
        "Prefer idiomatic target-language phrasing over literal word order. "
        "Correct obvious grammar/typo issues in the source while preserving meaning. "
        "If the text contains formatting tokens like [[P:1]]...[[/P:1]] and [[R:12]]...[[/R:12]], preserve every such token exactly. "
        "You may reorder tagged segments for natural target-language syntax, but do not rename, drop, or duplicate tokens. "
        "Preserve product names, trademarks, personal names, and technical terms without a natural equivalent. "
        "Return ONLY a JSON object where each key is the exact source string and the value is its translation. "
        "Example: {\"Hello world\": \"Привет мир\", \"Save\": \"Сохранить\"}. "
        "Do not use arrays. Do not omit keys. Do not add text outside the JSON object."
    )
    user_payload = {
        "target_language": target_lang,
        "rules": {
            "preserve_terms": preserve_terms,
            "glossary_forced_translations": glossary,
            "preserve_whitespace_and_punctuation": True,
            "keep_numbers_and_symbols_exact": True,
            "translate_slide_notes_too": True,
            "do_not_describe_images": True,
        },
        "strings": strings,
    }

    body: dict = {
        "model": model,
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": json.dumps(user_payload, ensure_ascii=False)},
        ],
    }
    if json_mode:
        body["format"] = "json"
    data = json.dumps(body).encode("utf-8")

    headers: dict[str, str] = {"content-type": "application/json"}
    if auth_header:
        headers["Authorization"] = auth_header

    req = Request(base_url, data=data, headers=headers, method="POST")
    ssl_ctx = ssl.create_default_context() if base_url.startswith("https") else None

    try:
        with urlopen(req, timeout=timeout_sec, context=ssl_ctx) as resp:
            raw = resp.read().decode("utf-8")
    except HTTPError as e:
        detail = e.read().decode("utf-8", "ignore")
        raise RuntimeError(f"HTTP {e.code} from {base_url}: {detail}") from e
    except URLError as e:
        raise RuntimeError(f"Network error ({base_url}): {e}") from e

    parsed = json.loads(raw)
    output_text = parsed.get("choices", [{}])[0].get("message", {}).get("content", "").strip()

    if not output_text:
        raise RuntimeError(f"No text output from {base_url}")

    result = {}
    try:
        parsed_result = json.loads(output_text)
        if isinstance(parsed_result, dict):
            result = parsed_result
    except json.JSONDecodeError:
        m = re.search(r"\{.*\}", output_text, re.DOTALL)
        if m:
            try:
                parsed_result = json.loads(m.group(0))
                if isinstance(parsed_result, dict):
                    result = parsed_result
            except json.JSONDecodeError:
                pass

    mapping = {}
    for s in strings:
        mapping[s] = str(result[s]) if s in result else s
    return mapping


def anthropic_translate_batch(
    strings: list[str],
    target_lang: str,
    api_key: str,
    model: str,
    timeout_sec: int,
    glossary: dict[str, str],
    preserve_terms: list[str],
) -> dict[str, str]:
    """Translate a batch of unique strings using the Anthropic Messages API (stdlib only)."""
    system_prompt = (
        "You are a professional technical translator. "
        "Translate from English into the requested target language. "
        "Prefer idiomatic target-language phrasing over literal word order. "
        "Correct obvious grammar/typo issues in the source while preserving meaning. "
        "If the text contains formatting tokens like [[P:1]]...[[/P:1]] and [[R:12]]...[[/R:12]], preserve every such token exactly. "
        "You may reorder tagged segments for natural target-language syntax, but do not rename, drop, or duplicate tokens. "
        "Preserve product names, trademarks, personal names, and technical terms without a natural equivalent. "
        "Return ONLY valid JSON object mapping exact source strings to translated strings. "
        "Do not omit keys. Do not add comments."
    )
    user_payload = {
        "target_language": target_lang,
        "rules": {
            "preserve_terms": preserve_terms,
            "glossary_forced_translations": glossary,
            "preserve_whitespace_and_punctuation": True,
            "keep_numbers_and_symbols_exact": True,
            "translate_slide_notes_too": True,
            "do_not_describe_images": True,
        },
        "strings": strings,
    }

    body = {
        "model": model,
        "max_tokens": 8096,
        "system": [
            {
                "type": "text",
                "text": system_prompt,
                "cache_control": {"type": "ephemeral"},
            }
        ],
        "messages": [
            {
                "role": "user",
                "content": json.dumps(user_payload, ensure_ascii=False),
            }
        ],
    }
    data = json.dumps(body).encode("utf-8")

    req = Request(
        "https://api.anthropic.com/v1/messages",
        data=data,
        headers={
            "x-api-key": api_key,
            "anthropic-version": "2023-06-01",
            "anthropic-beta": "prompt-caching-2024-07-31",
            "content-type": "application/json",
        },
        method="POST",
    )

    try:
        with urlopen(req, timeout=timeout_sec, context=ssl.create_default_context()) as resp:
            raw = resp.read().decode("utf-8")
    except HTTPError as e:
        detail = e.read().decode("utf-8", "ignore")
        raise RuntimeError(f"Anthropic API HTTP {e.code}: {detail}") from e
    except URLError as e:
        raise RuntimeError(f"Anthropic API network error: {e}") from e

    parsed = json.loads(raw)

    output_text = ""
    for block in parsed.get("content", []):
        if block.get("type") == "text":
            output_text += block.get("text", "")
    output_text = output_text.strip()

    if not output_text:
        raise RuntimeError("Anthropic API returned no text output")

    result = {}
    try:
        parsed_result = json.loads(output_text)
        if isinstance(parsed_result, dict):
            result = parsed_result
    except json.JSONDecodeError:
        m = re.search(r"\{.*\}", output_text, re.DOTALL)
        if m:
            try:
                parsed_result = json.loads(m.group(0))
                if isinstance(parsed_result, dict):
                    result = parsed_result
            except json.JSONDecodeError:
                pass

    mapping = {}
    for s in strings:
        mapping[s] = str(result[s]) if s in result else s
    return mapping


def translate_unique_strings(
    unique_strings: list[str],
    target_lang: str,
    api_key: str,
    model: str,
    timeout_sec: int,
    batch_size: int,
    glossary: dict[str, str],
    preserve_terms: list[str],
    on_batch_translated: Callable[[dict[str, str]], None] | None,
    verbose: bool,
    provider: str = "anthropic",
) -> dict[str, str]:
    out: dict[str, str] = {}
    total = len(unique_strings)
    if total == 0:
        return out

    for start in range(0, total, batch_size):
        batch = unique_strings[start : start + batch_size]
        if verbose:
            print(f"Translating batch {start // batch_size + 1} ({start + 1}-{start + len(batch)} / {total})...")
        last_err = None
        for attempt in range(1, 4):
            try:
                if provider == "openai":
                    res = openai_compatible_translate_batch(
                        batch,
                        target_lang=target_lang,
                        model=model,
                        timeout_sec=timeout_sec,
                        glossary=glossary,
                        preserve_terms=preserve_terms,
                        base_url="https://api.openai.com/v1/chat/completions",
                        auth_header=f"Bearer {api_key}",
                    )
                elif provider == "ollama":
                    res = openai_compatible_translate_batch(
                        batch,
                        target_lang=target_lang,
                        model=model,
                        timeout_sec=timeout_sec,
                        glossary=glossary,
                        preserve_terms=preserve_terms,
                        base_url="http://localhost:11434/v1/chat/completions",
                        auth_header=None,
                        json_mode=True,
                    )
                else:
                    res = anthropic_translate_batch(
                        batch,
                        target_lang=target_lang,
                        api_key=api_key,
                        model=model,
                        timeout_sec=timeout_sec,
                        glossary=glossary,
                        preserve_terms=preserve_terms,
                    )
                out.update(res)
                if on_batch_translated:
                    on_batch_translated(res)
                last_err = None
                break
            except Exception as e:  # noqa: BLE001
                last_err = e
                if verbose:
                    print(f"  attempt {attempt} failed: {e}")
                time.sleep(1.0 * attempt)
        if last_err is not None:
            raise RuntimeError(f"Failed translating batch starting at {start}: {last_err}")
    return out


def build_final_pptx(
    src: Path,
    out: Path,
    translations: dict[str, str],
    exact_preserve: set[str],
    preserve_patterns: list[re.Pattern],
    min_font_pt: float,
    skip_text_fit: bool,
    verbose: bool,
) -> tuple[int, list[tuple[str, int, int]], list[tuple[str, int, int]], list[dict[str, object]]]:
    processed = 0
    replace_mismatches: list[tuple[str, int, int]] = []
    text_fit_adjustments: list[dict[str, object]] = []
    target_xml_names: list[str] = []

    with zipfile.ZipFile(src, "r") as zsrc:
        target_xml_names = list(iter_target_xml(zsrc))

    total_target_xml = len(target_xml_names)
    progress_every = 5

    with zipfile.ZipFile(src, "r") as zsrc, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zsrc.infolist():
            name = item.filename
            data = zsrc.read(name)
            if TARGET_XML_RE.match(name):
                xml = data.decode("utf-8")
                src_runs = extract_runs_from_xml(xml)
                if is_notes_xml_name(name):
                    new_runs = build_notes_runs_with_paragraph_translation(
                        xml,
                        translations=translations,
                        exact_preserve=exact_preserve,
                        preserve_patterns=preserve_patterns,
                    )
                elif is_slide_xml_name(name):
                    new_runs = build_slide_runs_with_shape_translation(
                        xml,
                        translations=translations,
                        exact_preserve=exact_preserve,
                        preserve_patterns=preserve_patterns,
                    )
                else:
                    new_runs = []
                    for s in src_runs:
                        if s in translations:
                            new_runs.append(translations[s])
                        elif should_preserve(s, exact_preserve, preserve_patterns):
                            new_runs.append(s)
                        else:
                            new_runs.append(s)
                merged, replaced = replace_text_runs_keep_structure(xml, new_runs)
                if replaced != len(src_runs):
                    replace_mismatches.append((name, len(src_runs), replaced))
                else:
                    if skip_text_fit:
                        adjustments = []
                    else:
                        merged, adjustments = postprocess_text_fit(name, merged, min_font_pt=min_font_pt)
                        text_fit_adjustments.extend(adjustments)
                    data = merged.encode("utf-8")
                    processed += 1
                    if verbose and (processed == 1 or processed % progress_every == 0 or processed == total_target_xml):
                        print(
                            f"Build progress: processed {processed}/{total_target_xml} slide/notes XML files...",
                            flush=True,
                        )
            zout.writestr(item, data)

    post_mismatches: list[tuple[str, int, int]] = []
    with zipfile.ZipFile(src, "r") as zsrc, zipfile.ZipFile(out, "r") as zout:
        for name in iter_target_xml(zsrc):
            c1 = len(extract_runs_from_xml(zsrc.read(name).decode("utf-8")))
            c2 = len(extract_runs_from_xml(zout.read(name).decode("utf-8")))
            if c1 != c2:
                post_mismatches.append((name, c1, c2))
    return processed, replace_mismatches, post_mismatches, text_fit_adjustments


def collect_strings_for_translation(
    src: Path,
    exact_preserve: set[str],
    preserve_patterns: list[re.Pattern],
    min_len_for_qc: int = 20,
) -> tuple[list[str], Counter[str]]:
    refs = []
    with zipfile.ZipFile(src, "r") as z:
        for name in iter_target_xml(z):
            xml_text = z.read(name).decode("utf-8")
            if is_slide_xml_name(name):
                refs.extend(slide_shape_marked_strings(xml_text))
            elif is_notes_xml_name(name):
                refs.extend(notes_paragraph_joined_strings(xml_text))
                refs.extend(extract_runs_from_xml(xml_text))
            else:
                refs.extend(extract_runs_from_xml(xml_text))

    nonempty = [s for s in refs if s.strip()]
    counts = Counter(nonempty)
    candidates = []
    for s in counts.keys():
        if is_marked_slide_shape_string(s):
            preserve_probe = strip_slide_block_tags(s)
        elif is_marked_slide_paragraph_string(s):
            preserve_probe = strip_run_tags(s)
        else:
            preserve_probe = s
        if should_preserve(preserve_probe, exact_preserve, preserve_patterns):
            continue
        candidates.append(s)
    return sorted(candidates), counts


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="One-shot PPTX translator (EN -> target language) via Anthropic Claude API")
    p.add_argument("--src", required=True, type=Path, help="Source PPTX")
    p.add_argument("--target-lang", required=True, help="Target language (e.g., Russian, German, Slovak)")
    p.add_argument("--out", type=Path, help="Output PPTX (default: source with _<LANG>.pptx suffix)")
    p.add_argument("--provider", choices=["anthropic", "openai", "ollama"], help="API provider (default: auto-detected; ollama runs locally)")
    p.add_argument("--api-key", help="Anthropic API key (default: ANTHROPIC_API_KEY env)")
    p.add_argument("--openai-api-key", help="OpenAI API key (default: OPENAI_API_KEY env)")
    p.add_argument("--model", help="Model name (default: claude-haiku-4-5-20251001 for Anthropic, gpt-4o-mini for OpenAI)")
    p.add_argument("--timeout-sec", type=int, default=120)
    p.add_argument("--batch-size", type=int, default=30, help="Unique strings per translation batch")
    p.add_argument("--qc-report", type=Path, help="Optional QC report JSON path")
    p.add_argument("--cache-json", type=Path, help="Optional translation cache JSON ({source: translated})")
    p.add_argument("--glossary-json", type=Path, help="Optional forced glossary JSON {source_term: target_term}")
    p.add_argument("--preserve-exact-json", type=Path, help="Optional exact preserve strings JSON array")
    p.add_argument("--preserve-patterns-json", type=Path, help="Optional preserve regex patterns JSON array")
    p.add_argument("--min-font-pt", type=float, default=DEFAULT_MIN_FONT_PT, help="Minimum font size for automatic textbox fitting (default: 12)")
    p.add_argument("--skip-text-fit", action="store_true", help="Skip automatic textbox fitting and preserve original layout XML")
    p.add_argument("--verbose", action="store_true")
    return p.parse_args()


def main() -> int:
    args = parse_args()
    src = args.src
    if not src.exists():
        print(f"ERROR: source file not found: {src}", file=sys.stderr)
        return 2
    if src.suffix.lower() != ".pptx":
        print("ERROR: source file must be .pptx", file=sys.stderr)
        return 2

    out = args.out or default_output_path(src, args.target_lang)

    anthropic_key = args.api_key or os.getenv("ANTHROPIC_API_KEY")
    openai_key = args.openai_api_key or os.getenv("OPENAI_API_KEY")

    if args.provider:
        provider = args.provider
        if provider == "openai" and not openai_key:
            print("ERROR: --provider openai requires OPENAI_API_KEY (or --openai-api-key)", file=sys.stderr)
            return 2
        if provider == "anthropic" and not anthropic_key:
            print("ERROR: --provider anthropic requires ANTHROPIC_API_KEY (or --api-key)", file=sys.stderr)
            return 2
    elif anthropic_key and openai_key:
        print("Both ANTHROPIC_API_KEY and OPENAI_API_KEY are set.", file=sys.stderr)
        print("ERROR: Use --provider anthropic or --provider openai to choose.", file=sys.stderr)
        return 2
    elif anthropic_key:
        provider = "anthropic"
    elif openai_key:
        provider = "openai"
    else:
        provider = "ollama"

    if provider == "openai":
        api_key = openai_key
        default_model = "gpt-4o-mini"
    elif provider == "ollama":
        api_key = ""
        default_model = "qwen2.5:3b"
    else:
        api_key = anthropic_key
        default_model = "claude-haiku-4-5-20251001"

    model = args.model or default_model
    print(f"Provider: {provider}  Model: {model}")

    exact_preserve = set()
    if args.preserve_exact_json:
        exact_preserve = set(json.loads(args.preserve_exact_json.read_text(encoding="utf-8")))
    preserve_pattern_strings = load_default_preserve_patterns(DEFAULT_PRESERVE_PATTERNS_FILE)
    if args.preserve_patterns_json:
        preserve_pattern_strings = json.loads(args.preserve_patterns_json.read_text(encoding="utf-8"))
    preserve_patterns = compile_preserve_patterns(preserve_pattern_strings)
    glossary = {}
    if args.glossary_json:
        glossary = json.loads(args.glossary_json.read_text(encoding="utf-8"))

    cache = {}
    if args.cache_json and args.cache_json.exists():
        cache = json.loads(args.cache_json.read_text(encoding="utf-8"))
        if not isinstance(cache, dict):
            print("ERROR: cache JSON must be an object {source: translated}", file=sys.stderr)
            return 2

    candidates, counts = collect_strings_for_translation(src, exact_preserve, preserve_patterns)

    # Remove strings already in cache.
    to_translate = [s for s in candidates if s not in cache]
    if args.verbose:
        print(f"Unique strings in scope: {len(candidates)}")
        print(f"Already in cache: {len(candidates) - len(to_translate)}")
        print(f"Need translation via API: {len(to_translate)}")

    preserve_terms = sorted(exact_preserve)
    if to_translate:
        def persist_cache(batch_map: dict[str, str]) -> None:
            cache.update(batch_map)
            if args.cache_json:
                args.cache_json.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")
                if args.verbose:
                    print(f"Updated cache: {args.cache_json}")

        translated_map = translate_unique_strings(
            to_translate,
            target_lang=args.target_lang,
            api_key=api_key,
            model=model,
            timeout_sec=args.timeout_sec,
            batch_size=args.batch_size,
            glossary=glossary,
            preserve_terms=preserve_terms,
            on_batch_translated=persist_cache,
            verbose=args.verbose,
            provider=provider,
        )
        cache.update(translated_map)
        if args.cache_json:
            args.cache_json.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")
            if args.verbose:
                print(f"Updated cache: {args.cache_json}")

    processed, replace_mismatches, post_mismatches, text_fit_adjustments = build_final_pptx(
        src=src,
        out=out,
        translations=cache,
        exact_preserve=exact_preserve,
        preserve_patterns=preserve_patterns,
        min_font_pt=args.min_font_pt,
        skip_text_fit=args.skip_text_fit,
        verbose=args.verbose,
    )

    untranslated = [
        (s, counts[s])
        for s in candidates
        if s not in cache or cache[s] == s
    ]

    if args.qc_report:
        qc = {
            "meta": {
                "source": str(src),
                "output": str(out),
                "target_lang": args.target_lang,
                "processed_xml_files": processed,
                "replace_mismatches": len(replace_mismatches),
                "post_mismatches": len(post_mismatches),
                "text_fit_adjustments": len(text_fit_adjustments),
                "text_fit_unresolved": sum(1 for item in text_fit_adjustments if not item["fitted"]),
                "untranslated_unique_candidates": len(untranslated),
            },
            "replace_mismatches": [{"file": f, "expected": a, "replaced": b} for f, a, b in replace_mismatches],
            "post_mismatches": [{"file": f, "source_runs": a, "output_runs": b} for f, a, b in post_mismatches],
            "text_fit_adjustments": text_fit_adjustments,
            "top_untranslated_candidates": [{"source": s, "count": c} for s, c in untranslated[:200]],
        }
        args.qc_report.write_text(json.dumps(qc, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"Source: {src}")
    print(f"Target language: {args.target_lang}")
    print(f"Model: {model}")
    print(f"Output: {out}")
    print(f"Processed slide/notes XML files: {processed}")
    print(f"Replace mismatches: {len(replace_mismatches)}")
    print(f"Post-check mismatches: {len(post_mismatches)}")
    print(f"Text fit adjustments: {len(text_fit_adjustments)}")
    print(f"Text fit unresolved: {sum(1 for item in text_fit_adjustments if not item['fitted'])}")
    print(f"Unique translated strings (cache size): {len(cache)}")
    print(f"Potential untranslated unique strings: {len(untranslated)}")

    if replace_mismatches or post_mismatches:
        print("WARNING: mismatches detected; review output before delivery.", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
