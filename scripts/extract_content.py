#!/usr/bin/env python3
"""Extract structured thesis body text from the source PDF."""
from __future__ import annotations

import json
import re
from pathlib import Path

import fitz

SRC = Path("/workspace/sources/03_abstract_to_conclusion.pdf")
REF = Path("/workspace/sources/04_references.pdf")
OUT = Path("/workspace/thesis_content/body_blocks.json")


def is_page_number(text: str, y0: float) -> bool:
    t = text.strip()
    return y0 > 780 and re.fullmatch(r"\d{1,3}", t) is not None


def is_axis_or_tick(text: str, w: float) -> bool:
    t = text.strip()
    if w < 80 and re.fullmatch(r"[-−]?\d+(\.\d+)?", t):
        return True
    if w < 120 and t in {
        "Efficiency",
        "Efficiency (%)",
        "Conc. (mM)",
        "C (mM)",
        "C/θ",
        "C/θ (mM)",
        "ln(CR)",
        "1/T (K−1)",
        "1/T (K⁻¹)",
    }:
        return True
    return False


def classify(text: str, x0: float, w: float, y0: float) -> str | None:
    t = text.strip()
    if not t or is_page_number(t, y0) or is_axis_or_tick(t, w):
        return None
    if t in {"Iron ore", "[Fe₂O₃](Ground", "state)", "Metal extraction,", "Smelting,",
             "(Energy", "given)", "Alloy formation,", "Steel (Excited", "Rusting happens,",
             "[Fe²⁺](Energy liberated)"}:
        return None
    if re.match(r"^CHAPTER\s+\d+", t, re.I):
        return "chapter"
    if re.match(r"^(INTRODUCTION|LITERATURE REVIEW|MATERIALS AND METHODS|RESULTS AND DISCUSSIONS?|CONCLUSION)$", t):
        return "chapter_title"
    if t.lower() == "abstract":
        return "heading"
    if re.match(r"^Keywords:", t, re.I):
        return "keywords"
    if re.match(r"^(Figure|Fig\.?|TABLE|Table)\s*[\d.]+", t):
        return "caption"
    if re.match(r"^\d+\.\d+(\.\d+)?\s", t) or re.match(r"^\d+\.\d+(\.\d+)?:?\s*$", t):
        return "heading"
    if t.startswith("•") or t.startswith("- "):
        return "bullet"
    if x0 > 160 and w < 380 and (
        re.search(r"\(\d+\.\d+\)\s*$", t) or "k =" in t or "ΔG" in t or "Δ𝑁" in t or "Ea" in t
    ):
        return "equation"
    if x0 > 160 and w < 250:
        # likely table cell / figure label
        return None
    if x0 < 135 and w >= 170:
        return "body"
    if x0 < 135 and w >= 90 and re.match(r"^(At various|Preparation of|Effect of|DFT |So, inhibitor|These observations|The Uniform|The Galvanic|The Pitting|The Crevice|The Intergranular|The Stress)", t):
        return "subhead"
    if x0 < 140 and w >= 90:
        return "body"
    return None


def extract_pdf(path: Path) -> list[dict]:
    doc = fitz.open(path)
    items: list[dict] = []
    for i, page in enumerate(doc):
        blocks = page.get_text("dict")["blocks"]
        page_items = []
        for b in blocks:
            if b.get("type") != 0:
                continue
            x0, y0, x1, y1 = b["bbox"]
            text = "".join(
                span["text"] for line in b.get("lines", []) for span in line.get("spans", [])
            ).strip()
            kind = classify(text, x0, x1 - x0, y0)
            if kind:
                page_items.append(
                    {"page": i + 1, "y": y0, "x": x0, "w": x1 - x0, "kind": kind, "text": text}
                )
        page_items.sort(key=lambda d: (d["y"], d["x"]))
        items.extend(page_items)
    return items


def merge_body(items: list[dict]) -> list[dict]:
    merged: list[dict] = []
    buf = None
    for it in items:
        if it["kind"] in {"body"}:
            t = it["text"].rstrip()
            if buf is None:
                buf = dict(it)
            else:
                # new paragraph if large vertical jump on a later page, or previous ended
                if it["page"] != buf["page"] and buf["text"].endswith((".", ":", ";")):
                    merged.append(buf)
                    buf = dict(it)
                else:
                    joiner = "" if buf["text"].endswith("-") else " "
                    buf["text"] = buf["text"].rstrip("-") + joiner + t
                    buf["page_end"] = it["page"]
        else:
            if buf is not None:
                merged.append(buf)
                buf = None
            merged.append(it)
    if buf is not None:
        merged.append(buf)
    # drop the duplicated industrialization paragraph (appears twice consecutively)
    cleaned = []
    prev = None
    for it in merged:
        if (
            prev
            and it["kind"] == "body"
            and prev["kind"] == "body"
            and it["text"][:80] == prev["text"][:80]
        ):
            continue
        cleaned.append(it)
        prev = it
    return cleaned


def extract_references() -> list[str]:
    doc = fitz.open(REF)
    lines = []
    for page in doc:
        text = page.get_text()
        for raw in text.splitlines():
            t = raw.strip()
            if not t or t.isdigit() or t == "REFERENCES":
                continue
            lines.append(t)
    refs = []
    cur = ""
    name_start = re.compile(r"^[A-Z][A-Za-z'’.\-]+,\s+[A-Z]")
    leftover_initial = re.compile(r"^[A-Z]\.,")
    for line in lines:
        new_ref = (
            bool(cur)
            and bool(re.search(r"\(\d{4}\)", cur))
            and bool(name_start.match(line))
            and not leftover_initial.match(line)
        )
        if new_ref:
            refs.append(cur)
            cur = line
        elif cur:
            cur = cur + " " + line
        else:
            cur = line
    if cur:
        refs.append(cur)
    return refs


def main() -> None:
    items = merge_body(extract_pdf(SRC))
    refs = extract_references()
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(json.dumps({"blocks": items, "references": refs}, ensure_ascii=False, indent=2))
    print(f"blocks={len(items)} refs={len(refs)} -> {OUT}")
    # preview kinds
    from collections import Counter
    print(Counter(i["kind"] for i in items))


if __name__ == "__main__":
    main()
