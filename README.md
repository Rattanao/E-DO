# E-DO — แยก D/O ที่มีตรา PARTS (CY/CY)

เว็บ: https://rattanao.github.io/E-DO/

ใส่ไฟล์ D/O (PDF เช่น DO-DEM.pdf) แล้วกด Process → ได้

- **DO-PARTS.pdf** — เฉพาะ D/O ที่มีตรา `n/N PARTS` และเป็น `CY/CY` (พร้อมหน้า ATTACHED / ใบเปิดตู้ ที่ต่อท้าย)
- **TOTAL DO PARTS.xlsx** — `NO.` · `B/L NO.` · `CNTR NO.` · `CONSIGNEE` + สรุป `TOTAL B/L` · `TOTAL CNTR`

## กฎ

- ตรา PARTS เป็นรูปภาพเหนือ `CY/CY` (ไม่ใช่ตัวอักษร) — ค้นคำว่า PARTS จะเจอแค่ชื่อสินค้า
- เอาเฉพาะ STATUS CY · D/O CFS ที่มีตราจะถูกข้ามและแจ้งให้ทราบ
- D/O ที่ใช้ตู้เดียวกัน = ชุดเดียวกัน · เลข PART = ลำดับในชุด (1/2, 2/2 …)
- ตู้ CY ที่ใช้ร่วมหลาย D/O แต่ไม่มีตรา → เตือนสีแดง

ไฟล์ถูกประมวลผลในเบราว์เซอร์เท่านั้น ไม่มีการอัปโหลด

## สคริปต์ (Claude skill `do-parts`)

```
pip install pymupdf openpyxl
python -X utf8 scripts/do_parts.py "<job folder>"
```
