---
name: do-parts
description: "DO PARTS" / E-DO — takes the D/Os that carry an "n/N PARTS" stamp (one container shared by several B/L, e.g. HASLC…5764 1/2 and HASLC…5764A 2/2) out of a Heung-A Cargo Delivery Order PDF (usually output/DO-DEM.pdf from the DO skill), CY/CY status only, and writes output/DO-PARTS.pdf (those D/Os with their ATTACHED / ใบเปิดตู้ pages) plus output/TOTAL DO PARTS.xlsx (NO. · B/L NO. · CNTR NO. · CONSIGNEE, one row per container, TOTAL B/L and TOTAL CNTR). Web: https://rattanao.github.io/E-DO/ (repo Rattanao/E-DO = this skill folder). Use whenever the user says "DO PARTS", "E-DO", "แยก DO PARTS", "แยก DO ที่ PARTS", "1/2 PARTS", "TOTAL DO PARTS", or points to a folder with input/ holding a D/O PDF and wants the PARTS D/Os split out.
---

# DO PARTS (E-DO)

Two tools, same rules — change both together:
- **Web** `index.html` (GitHub Pages https://rattanao.github.io/E-DO/, repo https://github.com/Rattanao/E-DO = this folder, logo `assets/hal-logo.png`, collapsible guide "📖 คู่มือ / กฎการทำงาน (กดเพื่อเปิด)" like the other sites). Runs in the browser (pdf.js, pdf-lib, SheetJS).
- **Script** (`pip install pymupdf openpyxl`):

```
python -X utf8 "<skill dir>/scripts/do_parts.py" "<job folder>" [--out <folder>]
```

Reads `<job>/input/*.pdf` (or `<job>/*.pdf`), writes `<job>/output`.
Reference job: `Downloads/21-DO_PARTS` (SAWASDEE MIMOSA 2611S, DO-DEM.pdf 271 pages → 8 sets, 25 B/L, 9 CNTR).

## Rules
- **The PARTS stamp is an image, not text** (`1/2 PARTS`, `2/5 PARTS`, `8/8 PARTS` …) placed just above `CY/CY`, bottom right of the goods box: image with x0 > 400 pt and top 450–650 pt from the top of an A4 page. Text search for "PARTS" finds goods descriptions (SPARE PARTS …), never the stamp — do not use it.
- A page is a D/O when it has `CARGO DELIVERY ORDER`; the pages after it up to the next D/O (ATTACHED RIDER, ใบเปิดตู้, คำร้อง) belong to it and go into DO-PARTS.pdf with it.
- **CY only**: D/O must show `CY/CY`. A stamped D/O with `CFS/CFS` is skipped and reported.
- **Set** = D/Os that share a container; **part n/N** = order in the PDF inside the set (matches the stamps — checked on all 25 of the reference job). The B/L numbers of a set need not be A/B suffixes (e.g. …22218 with …106386).
- B/L = the `HAS…` number in the B/L NO. box (not the `HASS…` D/O NO.); containers = `XXXX1234567`; CONSIGNEE = Consignee box text on one line.
- **Excel** `TOTAL DO PARTS.xlsx`, sheet `DO PARTS`: title `DO PARTS (CY/CY)`, columns `NO. | B/L NO. | CNTR NO. | CONSIGNEE` only (the user cut the rest); a B/L with several containers takes one row per container with NO./B/L/CONSIGNEE on the first row only; under the table `TOTAL B/L` and `TOTAL CNTR` (distinct containers).
- **Check**: a CY container shared by more than one D/O but without a stamp on one of them → `!!` line (web: red box). Clean → `CHECK: every CY container shared by more than one D/O has a PARTS stamp`.

Report to the user: the sets with part / B/L / consignee, the totals and the CHECK line, and the two output files.
