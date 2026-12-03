"""DO PARTS: take the CY/CY D/Os that carry an "n/N PARTS" stamp out of a Heung-A D/O PDF.

usage: python -X utf8 do_parts.py "<job folder>" [--out <folder>]
reads <job>/input/*.pdf (or <job>/*.pdf), writes <out or job/output>/DO-PARTS.pdf and TOTAL DO PARTS.xlsx
"""
import argparse, glob, os, re, sys
import pymupdf
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

CNTR = re.compile(r'\b[A-Z]{4}\d{7}\b')


def is_do(text):
    return 'CARGO DELIVERY ORDER' in text


def stamp_on(page):
    # the "n/N PARTS" stamp is an image just above CY/CY, bottom right of the goods box
    return any(i['bbox'][0] > 400 and 450 < i['bbox'][1] < 650 for i in page.get_image_info())


def read_do(page):
    t = page.get_text()
    m = re.search(r'\n(HAS(?!S)[A-Z0-9]+)\nD/O NO', t) or re.search(r'\b(HAS(?!S)[A-Z0-9]{8,})\b', t)
    bl = m.group(1) if m else '?'
    cn = []
    for c in CNTR.findall(t):
        if c not in cn and not c.startswith('HASS'):
            cn.append(c)
    cnee = re.sub(r'^Consignee\s*', '', ' '.join(page.get_textbox(pymupdf.Rect(50, 128, 380, 178)).split()))
    status = 'CY' if 'CY/CY' in t else ('CFS' if 'CFS/CFS' in t else 'OTHER')
    return dict(bl=bl, cntr=cn, cnee=cnee, status=status)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('job')
    ap.add_argument('--out')
    a = ap.parse_args()
    src = os.path.join(a.job, 'input') if os.path.isdir(os.path.join(a.job, 'input')) else a.job
    out = a.out or os.path.join(a.job, 'output')
    os.makedirs(out, exist_ok=True)
    pdfs = sorted(glob.glob(os.path.join(src, '*.pdf')))
    if not pdfs:
        sys.exit('no PDF in ' + src)

    rows, outpdf = [], pymupdf.open()
    other_shared = {}  # cntr -> D/Os (CY, not stamped) for the cross-check
    for f in pdfs:
        d = pymupdf.open(f)
        n = len(d)
        starts = [i for i in range(n) if is_do(d[i].get_text())]
        for k, i in enumerate(starts):
            end = (starts[k + 1] if k + 1 < len(starts) else n) - 1  # D/O + its ATTACHED / ใบเปิด pages
            r = read_do(d[i])
            r.update(file=os.path.basename(f), page=i + 1, last=end + 1, stamp=stamp_on(d[i]))
            if r['stamp'] and r['status'] == 'CY':
                rows.append(r)
                outpdf.insert_pdf(d, from_page=i, to_page=end)
            elif r['status'] == 'CY':
                for c in r['cntr']:
                    other_shared.setdefault(c, []).append(r['bl'])
            if r['stamp'] and r['status'] != 'CY':
                print(f"   skip {r['bl']} (p.{i+1}): PARTS stamp but status {r['status']}")
    if not rows:
        sys.exit('no CY D/O with a PARTS stamp found')

    # group = D/Os that share a container; part = order inside the group (1/N, 2/N …)
    groups = []
    for r in rows:
        g = next((g for g in groups if set(r['cntr']) & g['cntr']), None)
        if g:
            g['rows'].append(r); g['cntr'] |= set(r['cntr'])
        else:
            groups.append(dict(rows=[r], cntr=set(r['cntr'])))
    for g in groups:
        for k, r in enumerate(g['rows'], 1):
            r['part'] = f"{k}/{len(g['rows'])}"

    outpdf.save(os.path.join(out, 'DO-PARTS.pdf'))

    wb = Workbook(); ws = wb.active; ws.title = 'DO PARTS'
    t = Side(style='thin', color='999999'); B = Border(left=t, right=t, top=t, bottom=t)
    ws['A1'] = 'DO PARTS (CY/CY)'; ws['A1'].font = Font(bold=True, size=14)
    for j, h in enumerate(['NO.', 'B/L NO.', 'CNTR NO.', 'CONSIGNEE'], 1):
        c = ws.cell(3, j, h); c.font = Font(bold=True, color='FFFFFF'); c.border = B
        c.fill = PatternFill('solid', fgColor='1F4E78'); c.alignment = Alignment(horizontal='center')
    rr = 4
    for no, r in enumerate(rows, 1):
        for k, cn in enumerate(r['cntr'] or ['']):
            for j, v in enumerate([no if k == 0 else None, r['bl'] if k == 0 else None, cn, r['cnee'] if k == 0 else None], 1):
                c = ws.cell(rr, j, v); c.border = B; c.alignment = Alignment(horizontal='left' if j == 4 else 'center')
            rr += 1
    allc = {c for r in rows for c in r['cntr']}
    rr += 1
    for k, v in [('TOTAL B/L', len(rows)), ('TOTAL CNTR', len(allc))]:
        for j, val in ((2, k), (3, v)):
            c = ws.cell(rr, j, val); c.font = Font(bold=True); c.border = B
            c.fill = PatternFill('solid', fgColor='FFF2CC'); c.alignment = Alignment(horizontal='center')
        rr += 1
    for col, w in zip('ABCD', [6, 22, 16, 40]):
        ws.column_dimensions[col].width = w
    wb.save(os.path.join(out, 'TOTAL DO PARTS.xlsx'))

    for gi, g in enumerate(groups, 1):
        print(f"SET {gi}: " + ', '.join(sorted(g['cntr'])))
        for r in g['rows']:
            print(f"   {r['part']:>5} PARTS  {r['bl']:<20} p.{r['page']}{'-'+str(r['last']) if r['last'] > r['page'] else ''}  {r['cnee']}")
    print(f"TOTAL: {len(groups)} sets, {len(rows)} B/L, {len(allc)} CNTR, {len(outpdf)} pages")
    miss = {c: v for c, v in other_shared.items() if c in allc}
    for c, v in miss.items():
        print(f"!! {c} is also on CY D/O without a PARTS stamp: {', '.join(v)}")
    dup = {c: v for c, v in other_shared.items() if len(v) > 1 and c not in allc}
    for c, v in dup.items():
        print(f"!! {c} shared by CY D/Os with no PARTS stamp: {', '.join(v)}")
    if not miss and not dup:
        print('CHECK: every CY container shared by more than one D/O has a PARTS stamp')
    print('->', os.path.join(out, 'DO-PARTS.pdf'))
    print('->', os.path.join(out, 'TOTAL DO PARTS.xlsx'))


if __name__ == '__main__':
    main()
