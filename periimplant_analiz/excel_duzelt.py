"""Excel'deki 3-NT konsantrasyon hatasını düzeltir (biçimlendirme korunur).
Kullanım: python3 excel_duzelt.py girdi.xlsx cikti.xlsx

Düzeltme: 3NT KONSANTRASYON (ng/µl) = 3NT total (ng/site) / hastanın kendi hacmi (µl), 2 ondalık.
Yalnızca mevcut değerle >%2 fark eden hücreler değiştirilir; sarıyla işaretlenir, eski değer
hücre notuna yazılır ve tüm değişiklikler "Düzeltme_Notları" sayfasında listelenir.
"""
import sys
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.comments import Comment

src, dst = sys.argv[1], sys.argv[2]
wb = openpyxl.load_workbook(src)
ws = wb['Sayfa1']
hdr = [str(c.value).strip() if c.value is not None else None for c in ws[1]]
cg = hdr.index('GRUP') + 1
cv = hdr.index('uL DÖNÜŞTÜRÜLMÜŞ DEĞER HACMİ') + 1
ct = hdr.index('3NT result DOS/PİOS TOTAL MİKTAR ng/site') + 1
cc = hdr.index('3NT KONSANTRASYON ng/µl') + 1

def num(v):
    return float(v) if isinstance(v, (int, float)) else float(str(v).strip().replace(',', '.'))

SARI = PatternFill('solid', fgColor='FFFF00')
GN = {1: 'Periimplantitis', 2: 'Periodontitis', 3: 'Periimplant sağlık', 4: 'Klinik sağlık'}
log = []
for r in range(2, ws.max_row + 1):
    if ws.cell(r, cg).value is None:
        continue
    g = int(num(ws.cell(r, cg).value))
    vol, tot = num(ws.cell(r, cv).value), num(ws.cell(r, ct).value)
    old_raw = ws.cell(r, cc).value
    old = num(old_raw)
    new = round(tot / vol, 2)
    if abs(old / new - 1) > 0.02:
        cell = ws.cell(r, cc)
        # orijinal biçimi koru: metin (virgüllü) ise metin, sayı ise sayı yaz
        cell.value = f'{new:.2f}'.replace('.', ',') if isinstance(old_raw, str) else new
        cell.fill = SARI
        cell.comment = Comment(f'Eski değer: {old_raw}\nDüzeltilmiş = {tot:g} / {vol:g} µl'.replace('.', ','), 'Düzeltme')
        log.append((r, g, vol, tot, old, new, round(tot / old, 3)))

# Değişiklik listesi sayfası
if 'Düzeltme_Notları' in wb.sheetnames:
    del wb['Düzeltme_Notları']
wn = wb.create_sheet('Düzeltme_Notları')
wn['A1'] = '3-NT KONSANTRASYON düzeltmeleri'
wn['A1'].font = Font(bold=True, size=12)
wn['A2'] = ('Grup 1 ve Grup 3\'te 3-NT konsantrasyonu, karşı gruptaki aynı sıradaki hastanın hacmiyle hesaplanmıştı. '
            'Düzeltilmiş değer = 3NT total miktar (ng/site) ÷ hastanın kendi hacmi (µl). Düzeltilen hücreler Sayfa1\'de sarıyla işaretlidir.')
wn['A2'].alignment = Alignment(wrap_text=True, vertical='top')
wn.merge_cells('A2:H2'); wn.row_dimensions[2].height = 45
head = ['Excel satırı', 'Grup', 'Grup adı', 'Hacim (µl)', '3NT total (ng/site)', 'Eski konsantrasyon (ng/µl)',
        'Düzeltilmiş konsantrasyon (ng/µl)', 'Eski değerde kullanılmış hacim (µl)']
for j, h in enumerate(head, 1):
    c = wn.cell(4, j, h); c.font = Font(bold=True); c.alignment = Alignment(wrap_text=True)
for i, (r, g, vol, tot, old, new, usedv) in enumerate(log, 5):
    for j, v in enumerate([r, g, GN[g], vol, tot, old, new, usedv], 1):
        wn.cell(i, j, v)
for j, w in enumerate([11, 7, 20, 11, 16, 18, 20, 20], 1):
    wn.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
wn.row_dimensions[4].height = 45
wb.save(dst)
print(f'{len(log)} hücre düzeltildi; gruplar: {sorted(set(x[1] for x in log))}')
