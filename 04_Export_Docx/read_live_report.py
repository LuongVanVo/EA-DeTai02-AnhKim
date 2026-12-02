#!/usr/bin/env python3
"""
Công cụ CHỈ ĐỌC (READ-ONLY) file báo cáo Word trực tiếp trên OneDrive của nhóm.
Tuyệt đối không mở ghi, không sửa file .docx để tránh xung đột đồng bộ OneDrive.

Cách dùng:
  python3 04_Export_Docx/read_live_report.py --toc
  python3 04_Export_Docx/read_live_report.py --section "CHƯƠNG 1"
  python3 04_Export_Docx/read_live_report.py --all
"""
import argparse
import os
import sys
import zipfile
import xml.etree.ElementTree as ET

LIVE_DOCX = "/Users/luongvanvo/Library/CloudStorage/OneDrive-TheUniversityofTechnology/BaoCao_KTDN_DeTai02_AnhKim.docx"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}


def extract_blocks(docx_path):
    if not os.path.exists(docx_path):
        print(f"ERROR: Không tìm thấy file báo cáo OneDrive tại: {docx_path}", file=sys.stderr)
        sys.exit(1)

    blocks = []
    with zipfile.ZipFile(docx_path, "r") as z:
        doc = ET.fromstring(z.read("word/document.xml"))
        body = doc.find("w:body", NS)
        for idx, el in enumerate(body):
            if idx == 0:
                continue  # Bỏ qua trang bìa
            tag = el.tag.split("}")[-1]
            if tag == "p":
                txt = "".join(t.text or "" for t in el.findall(".//w:t", NS)).strip()
                if not txt:
                    continue
                ps = el.find("w:pPr/w:pStyle", NS)
                st = ps.attrib.get(W + "val") if ps is not None else "Normal"
                blocks.append(("p", st, txt))
            elif tag == "tbl":
                rows = []
                for tr in el.findall("w:tr", NS):
                    cells = [
                        " ".join("".join(t.text or "" for t in tc.findall(".//w:t", NS)).split())
                        for tc in tr.findall("w:tc", NS)
                    ]
                    rows.append(cells)
                if rows:
                    blocks.append(("tbl", "Table", rows))
    return blocks


def format_table(rows):
    lines = []
    for r_i, row in enumerate(rows):
        lines.append("| " + " | ".join(row) + " |")
        if r_i == 0:
            lines.append("| " + " | ".join(["---"] * len(row)) + " |")
    return "\n".join(lines)


def main():
    parser = argparse.ArgumentParser(description="Đọc chỉ-đọc file báo cáo Word trực tiếp trên OneDrive.")
    parser.add_argument("--path", default=LIVE_DOCX, help="Đường dẫn file .docx")
    parser.add_argument("--toc", action="store_true", help="Chỉ liệt kê mục lục (Heading 1, 2, 3) và thống kê chữ")
    parser.add_argument("--section", type=str, help="Lọc nội dung theo tên chương/mục (vd: 'CHƯƠNG 1', '1.4')")
    parser.add_argument("--all", action="store_true", help="In toàn bộ nội dung báo cáo")
    args = parser.parse_args()

    blocks = extract_blocks(args.path)

    if args.toc or (not args.section and not args.all):
        total_words = sum(len(b[2].split()) for b in blocks if b[0] == "p")
        total_tables = sum(1 for b in blocks if b[0] == "tbl")
        print(f"FILE: {args.path}")
        print(f"THỐNG KÊ: ~{total_words:,} từ | {total_tables} bảng\n")
        for kind, st, val in blocks:
            if kind == "p" and st in ("Heading1", "Heading2", "Heading3"):
                indent = {"Heading1": "", "Heading2": "  ", "Heading3": "    "}[st]
                print(f"{indent}[{st}] {val}")
        return

    if args.section:
        key = args.section.lower()
        capturing = False
        cap_level = None
        level_map = {"Heading1": 1, "Heading2": 2, "Heading3": 3}
        out = []
        for kind, st, val in blocks:
            if kind == "p" and st in level_map:
                lvl = level_map[st]
                if not capturing and key in val.lower():
                    capturing = True
                    cap_level = lvl
                    out.append(f"\n{'#' * lvl} {val}")
                    continue
                elif capturing and lvl <= cap_level:
                    break
            if capturing:
                if kind == "p":
                    if st in level_map:
                        out.append(f"\n{'#' * level_map[st]} {val}")
                    else:
                        out.append(val)
                elif kind == "tbl":
                    out.append("\n" + format_table(val) + "\n")
        if not out:
            print(f"Không tìm thấy mục khớp với: {args.section!r}")
        else:
            print("\n".join(out))
        return

    # --all
    for kind, st, val in blocks:
        if kind == "p":
            if st == "Heading1":
                print(f"\n# {val}")
            elif st == "Heading2":
                print(f"\n## {val}")
            elif st == "Heading3":
                print(f"\n### {val}")
            else:
                print(val)
        elif kind == "tbl":
            print("\n" + format_table(val) + "\n")


if __name__ == "__main__":
    main()
