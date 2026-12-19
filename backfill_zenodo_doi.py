#!/usr/bin/env python3
"""Backfill the Zenodo DOI into CITATION.cff and all v5 submission documents.

Usage:
    python backfill_zenodo_doi.py 10.5281/zenodo.XXXXXXX

The script performs exact, in-place text replacements while preserving the
first run's formatting in each paragraph/cell. It refuses to run unless a
well-formed Zenodo DOI is supplied, and reports every replacement or miss.
"""

import os
import re
import sys

from docx import Document

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CODE = os.path.join(BASE, "Code")


def set_text(p, new):
    runs = p.runs
    if not runs:
        p.add_run(new)
        return
    runs[0].text = new
    for r in runs[1:]:
        r.text = ""


def replace_in_paragraph(p, old, new, label):
    if old not in p.text:
        print("MISS  ", label)
        return False
    set_text(p, p.text.replace(old, new, 1))
    print("OK    ", label)
    return True


def replace_in_cell(cell, old, new, label):
    for p in cell.paragraphs:
        if replace_in_paragraph(p, old, new, label):
            return True
    print("MISS  ", label)
    return False


def main():
    if len(sys.argv) != 2:
        raise SystemExit("Usage: python backfill_zenodo_doi.py 10.5281/zenodo.XXXXXXX")
    doi = sys.argv[1].strip()
    if not re.fullmatch(r"10\.5281/zenodo\.\d+", doi):
        raise SystemExit("DOI must look like 10.5281/zenodo.1234567")
    url = "https://doi.org/" + doi

    # 1. CITATION.cff
    cff = os.path.join(CODE, "CITATION.cff")
    with open(cff, "r", encoding="utf-8") as f:
        txt = f.read()
    for old, new, label in [
        ('doi: "DOI_PLACEHOLDER"', 'doi: "' + doi + '"', "CITATION.cff doi"),
        ('url: "DOI_PLACEHOLDER"', 'url: "' + url + '"', "CITATION.cff url"),
    ]:
        if old in txt:
            txt = txt.replace(old, new, 1)
            print("OK    ", label)
        else:
            print("MISS  ", label)
    with open(cff, "w", encoding="utf-8", newline="\n") as f:
        f.write(txt)

    # 2. Data availability statement in both manuscript copies
    da_old = ", and a Zenodo-archived release with a fixed DOI will be deposited before publication."
    da_new = ", and the archived release is available from Zenodo at " + url + "."
    for name in ["Manuscript.docx", "Manuscript_v5.docx"]:
        path = os.path.join(BASE, name)
        if not os.path.exists(path):
            print("SKIP  ", name + " (not found)")
            continue
        d = Document(path)
        done = False
        for p in d.paragraphs:
            if "The datasets analyzed in this study are publicly available" in p.text:
                done = replace_in_paragraph(p, da_old, da_new, name + " Data Availability")
                break
        if not done:
            for p in d.paragraphs:
                if "The datasets analyzed" in p.text:
                    print("CHECK ", name + " Data Availability (unexpected wording)")
        if done:
            try:
                d.save(path)
            except PermissionError:
                print("LOCKED", name + " (open in editor; save skipped)")

    # 3. Submission checklist
    path = os.path.join(BASE, "投稿清单.docx")
    if os.path.exists(path):
        d = Document(path)
        changed = False
        for p in d.paragraphs:
            if "代码已整理为 git 仓库" in p.text:
                t = p.text
                t = t.replace(
                    "【v5 待办】GitHub 推送与 Zenodo 归档需作者账号完成，固定 DOI 回填后方可提交。",
                    "GitHub 已推送并归档，固定 DOI 为 " + url + "。",
                )
                t = t.replace(
                    "但 GitHub 推送需你提供账号（本机未安装 gh、也无凭据），推送后登录 Zenodo 归档即得固定版本 DOI。",
                    "代码仓库为 https://github.com/Zhuchuanqi123/Chuanqi，tag v1.0.0；归档 DOI 见上。",
                )
                set_text(p, t)
                print("OK    ", "投稿清单.docx checklist item 2")
                changed = True
                break
        for t in d.tables:
            for row in t.rows:
                for cell in row.cells:
                    if cell.text == "GitHub push and Zenodo DOI steps (internal)":
                        replace_in_cell(cell, cell.text, "GitHub push and Zenodo DOI completed (internal)", "checklist table: GitHub/Zenodo")
                    elif cell.text == "Citation metadata (DOI placeholder pending)":
                        replace_in_cell(cell, cell.text, "Citation metadata (DOI recorded)", "checklist table: DOI metadata")
        if changed:
            try:
                d.save(path)
            except PermissionError:
                print("LOCKED", "投稿清单.docx (open in editor; save skipped)")

    # 4. Point-by-point response
    path = os.path.join(BASE, "逐条回应表.docx")
    if os.path.exists(path):
        d = Document(path)
        changed = False
        for p in d.paragraphs:
            if "代码仓库 DOI 尚未生成" in p.text:
                t = p.text.replace(
                    "残留：代码仓库 DOI 尚未生成（需作者推送 GitHub 并归档 Zenodo 后回填）；",
                    "已解决：代码已推送至 GitHub 并完成 Zenodo 归档，固定 DOI 为 " + url + "；",
                )
                set_text(p, t)
                print("OK    ", "逐条回应表.docx ORCID/DOI status")
                changed = True
            elif "固定 DOI 需作者推送 GitHub 并归档 Zenodo 后回填" in p.text:
                t = p.text.replace(
                    "状态：残留（投稿前必须）：固定 DOI 需作者推送 GitHub 并归档 Zenodo 后回填，不得由代理生成。",
                    "状态：已解决：固定 DOI 为 " + url + "，由作者完成 GitHub 推送与 Zenodo 归档后回填。",
                )
                set_text(p, t)
                print("OK    ", "逐条回应表.docx Data Availability status")
                changed = True
        if changed:
            try:
                d.save(path)
            except PermissionError:
                print("LOCKED", "逐条回应表.docx (open in editor; save skipped)")

    print("\nDone. DOI:", doi)
    print("Next: cd Code && git add -A && git commit -m 'chore: record Zenodo DOI' && git push")


if __name__ == "__main__":
    main()
