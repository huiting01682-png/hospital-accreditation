"""由衛福部公告的醫院評鑑基準 PDF 擷取條文，寫入 data/standards.csv。

用法：python3 tools/import_standards.py 基準.pdf
需要 pdfplumber。寫入前會與 PDF 內附表（條文分類統計表）逐章核對，數字不符即停止。
既有 CSV 中同條號、同條文名稱的評量項目會保留。
"""
import csv
import re
import sys
from collections import Counter
from pathlib import Path

import pdfplumber

CSV = Path(__file__).resolve().parent.parent / "data" / "standards.csv"
COLS = ["篇", "章", "條號", "條文名稱", "條文類別", "評量項目", "備註"]
LABELS = {"試": "試評", "必": "必要", "重": "重點", "可": "可免評"}
CHECKS = ["可免評", "必要", "重點", "試評"]
CJK = r"[\u3000-\u303f\u4e00-\u9fff\uff00-\uffef]"


def join(text):
    """接回 PDF 折行，並去除排版產生的中文字間空白。"""
    text = re.sub(r"\s*\n\s*", "", text or "")
    text = re.sub(rf"(?<={CJK})\s+|\s+(?={CJK})", "", text)
    return text.strip()


def note(text):
    """備註：折行接回，但保留 1. 與 (1) 等項次的換行。"""
    out = []
    for line in (text or "").split("\n"):
        line = line.strip()
        if out and not re.match(r"\d+\.|\(\d+\)", line):
            out[-1] += "\n" + line
        elif line:
            out.append(line)
    return "\n".join(join(x) for x in out)


def parse(path):
    rows, official = [], {}
    part = chapter = None
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            if "條文分類統計表" in text and "目錄" not in text:
                for m in re.finditer(r"(\d\.\d) (\S+) (\d+) (\d+) (\d+) (\d+) (\d+)", text):
                    official[m[1]] = (m[2], [int(x) for x in m.groups()[2:]])
                continue
            if "目錄" in text:
                continue
            m = re.search(r"第 ?(\d) ?篇、(\S+) +第 ?(\d\.\d) ?章 +(\S+)", text)
            if m:
                part, chapter = f"第{m[1]}篇 {m[2]}", f"{m[3]} {m[4]}"
            for table in page.extract_tables():
                for cells in table:
                    cells = [c or "" for c in cells]
                    idx = next((i for i, c in enumerate(cells)
                                if re.fullmatch(r"\d\.\d\.\d+", c.strip())), None)
                    if idx is None:
                        if rows and any(cells) and "條號" not in "".join(cells):
                            raise SystemExit(f"第 {page.page_number} 頁有無法辨識的列：{cells}")
                        continue
                    marks = re.sub(r"\s", "", "".join(cells[:idx]))
                    rows.append({
                        "篇": part, "章": chapter, "條號": cells[idx].strip(),
                        "條文名稱": join(cells[idx + 1]),
                        "條文類別": "、".join(LABELS[c] for c in marks) or "一般",
                        "評量項目": "", "備註": note(cells[idx + 2])})
    return rows, official


def verify(rows, official):
    if not official:
        raise SystemExit("找不到條文分類統計表，無法核對")
    errors = []
    for ch, (name, want) in official.items():
        sub = [r for r in rows if r["章"] == f"{ch} {name}"]
        got = [len(sub)] + [sum(c in r["條文類別"].split("、") for r in sub) for c in CHECKS]
        print(f"{ch} {name}：擷取 {got}，官方 {want}")
        if got != want:
            errors.append(ch)
        if [r["條號"] for r in sub] != [f"{ch}.{i}" for i in range(1, len(sub) + 1)]:
            errors.append(f"{ch} 條號不連續")
    if len(rows) != sum(w[0] for _, w in official.values()):
        errors.append("總條數")
    if errors:
        raise SystemExit(f"與官方統計表不符：{errors}")
    print(f"共 {len(rows)} 條，與官方統計表相符；類別組合 {dict(Counter(r['條文類別'] for r in rows))}")


def main():
    rows, official = parse(sys.argv[1])
    verify(rows, official)
    if CSV.exists():
        with open(CSV, encoding="utf-8-sig", newline="") as f:
            old = {(r["條號"], r["條文名稱"]): r.get("評量項目") or "" for r in csv.DictReader(f)}
        for r in rows:
            r["評量項目"] = old.get((r["條號"], r["條文名稱"]), "")
    with open(CSV, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, COLS, lineterminator="\n")
        w.writeheader()
        w.writerows(rows)


if __name__ == "__main__":
    main()
