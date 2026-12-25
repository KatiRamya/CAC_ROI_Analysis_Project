"""
verify_pages.py - renders the report to PDF, finds the real page of every TOC / LOF / LOT entry and
writes report/build/pages.json. Exit code 0 when the page numbers printed in the document already
match the rendered PDF (i.e. TOC, LOF and LOT are correct), 1 when a rebuild is needed.
"""
import json, re, subprocess, sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
DOCX = HERE / "CAC_ROI_Analysis_Report.docx"
PDF = HERE / "CAC_ROI_Analysis_Report.pdf"
HEADER = "Customer Acquisition Cost and ROI Analysis – Data Analytics Project"

subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(HERE), str(DOCX)],
               check=True, capture_output=True, timeout=300)
n = int(re.search(r"Pages:\s+(\d+)", subprocess.run(["pdfinfo", str(PDF)], capture_output=True, text=True).stdout).group(1))
pages = []
for i in range(1, n + 1):
    t = subprocess.run(["pdftotext", "-f", str(i), "-l", str(i), str(PDF), "-"], capture_output=True, text=True).stdout
    pages.append([re.sub(r"\s+", " ", l).strip() for l in t.splitlines() if l.strip()])

body_start = next(i for i, L in enumerate(pages) if any(HEADER in l for l in L))


def roman(k):
    vals = [(10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")]
    out = ""
    for v, s in vals:
        while k >= v: out += s; k -= v
    return out


def label(i):
    return roman(i + 1) if i < body_start else str(i - body_start + 1)


E = json.load(open(HERE / "build" / "entries.json"))
toc_page = next(i for i, L in enumerate(pages) if "TABLE OF CONTENTS" in L)
found, missing = {}, []


def find(pred, rng):
    for i in rng:
        if pred(pages[i]): return i
    return None


for e in E["toc"]:
    k = e["key"]
    if k == "ABS":
        i = find(lambda L: "ABSTRACT" in L, range(1, toc_page))
    elif k.startswith("CH"):
        ch, title = e["ch"], e["title"]
        i = find(lambda L: any(L[j] == f"CHAPTER {ch}" and " ".join(L[j + 1:j + 3]).startswith(title) for j in range(len(L))),
                 range(body_start, n))
    elif "exact" in e:
        i = find(lambda L: e["exact"] in L, range(body_start, n))
    else:
        i = find(lambda L: e["text"] in L, range(body_start, n))
    (found.__setitem__(k, label(i)) if i is not None else missing.append(k))
for f in E["lof"]:
    pre = f"Fig {f['num']} "
    i = find(lambda L: any(l.startswith(pre) for l in L), range(body_start, n))
    (found.__setitem__(f["key"], label(i)) if i is not None else missing.append(f["key"]))
for t in E["lot"]:
    pre = f"Table {t['num']}:"
    i = find(lambda L: any(l.startswith(pre) for l in L), range(body_start, n))
    (found.__setitem__(t["key"], label(i)) if i is not None else missing.append(t["key"]))

old = json.load(open(HERE / "build" / "pages.json")) if (HERE / "build" / "pages.json").exists() else {}
json.dump(found, open(HERE / "build" / "pages.json", "w"), indent=1)
changed = {k: (old.get(k), v) for k, v in found.items() if old.get(k) != v}
print(f"pages {n} | front {body_start} | entries {len(found)} | missing {missing} | changed {len(changed)}")
if changed and len(changed) < 15: print("changed:", changed)
sys.exit(0 if not changed and not missing else 1)
