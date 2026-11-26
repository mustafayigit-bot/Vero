"""sonuclar.json -> iki Word dosyası.
Kullanım: python3 rapor.py cikti_klasoru
  1) Makale_Istatistik_Bolumu.docx   (Yöntem + Bulgular + Tablolar + Şekiller)
  2) Analiz_Aciklama_Raporu.docx     (sade dille adım adım açıklama)
Tüm sayılar sonuclar.json'dan okunur.
"""
import sys, os, json
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

out = sys.argv[1]
R = json.load(open(os.path.join(out, 'sonuclar.json'), encoding='utf-8'))
FIG = os.path.join(out, 'sekiller')
G = [1, 3, 2, 4]
GN = {1: 'Periimplantitis', 2: 'Periodontitis', 3: 'Periimplant sağlık', 4: 'Klinik sağlık'}
LET = {'a': (1, 3), 'b': (2, 4), 'c': (1, 2), 'd': (3, 4), 'e': (1, 4), 'f': (2, 3)}
LAB = R['tanim']['etiket']; CLAB = R['tanim']['klinik_etiket']
MN = {'rankl': 'RANKL', 'opg': 'OPG', 'il1b': 'IL-1β', 'nqo1': 'NQO1', 'nt3': '3-NT', 'oran': 'RANKL/OPG'}
SETS = {'t': ['rankl_t', 'opg_t', 'il1b_t', 'nqo1_t', 'nt3_t'],
        'c': ['rankl_c', 'opg_c', 'il1b_c', 'nqo1_c', 'nt3_c', 'oran_c'],
        's': ['rankl_s', 'opg_s', 'il1b_s', 'nqo1_s', 'nt3_s', 'oran_s']}
ALLB = SETS['t'] + SETS['c'] + SETS['s']
CLIN = ['hacim', 'pi', 'sd', 'tsd', 'gi', 'kas', 'sk']
MED = {'t': 'DOS/PİOS total miktar', 'c': 'DOS/PİOS konsantrasyon', 's': 'Tükürük'}
def medium(v): return MED[v.rsplit('_', 1)[1]]
MEDL = {'t': 'DOS/PİOS total', 'c': 'DOS/PİOS konsantrasyon', 's': 'tükürük'}
def mlow(v): return MEDL[v.rsplit('_', 1)[1]]
def trlow(x): return x.replace('İ', 'i').replace('I', 'ı').lower() if not x.startswith('3B') else x

# ------------------------------------------------------------ biçimlendirme
def num(x, dec=None):
    if x is None: return '–'
    a = abs(x)
    if dec is None:
        dec = 1 if a >= 1000 else 2 if a >= 1 else 3 if a >= 0.1 else 4 if a >= 0.001 else 5
        if a == 0: dec = 2
    return f'{x:.{dec}f}'.replace('.', ',')
def pf(p, eq=False):
    if p < 0.001: return '< 0,001' if not eq else 'p < 0,001'
    s = f'{p:.3f}'.replace('.', ',')
    return s if not eq else f'p = {s}'
def ms(ds, dec=None): return f"{num(ds['ort'], dec)} ± {num(ds['ss'], dec)}"
def mm(ds, dec=None): return f"({num(ds['min'], dec)}–{num(ds['max'], dec)})"
def mq(ds, dec=None): return f"{num(ds['medyan'], dec)} ({num(ds['q1'], dec)}–{num(ds['q3'], dec)})"
def stars(q): return '***' if q < 0.001 else '**' if q < 0.01 else '*' if q < 0.05 else ''
def vname(v):  # biyobelirteç adı
    return MN[v.rsplit('_', 1)[0]]
def lab(v): return LAB.get(v) or CLAB.get(v, v)

# ------------------------------------------------------------ docx yardımcıları
def new_doc():
    doc = Document()
    st = doc.styles['Normal']; st.font.name = 'Times New Roman'; st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    for s in doc.sections:
        s.page_height, s.page_width = Cm(29.7), Cm(21.0)
        s.left_margin = s.right_margin = Cm(2.2); s.top_margin = s.bottom_margin = Cm(2.0)
    for h, sz in [('Heading 1', 14), ('Heading 2', 12), ('Heading 3', 11)]:
        hs = doc.styles[h]; hs.font.name = 'Times New Roman'; hs.font.size = Pt(sz); hs.font.color.rgb = RGBColor(0, 0, 0)
        hs.element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    return doc

def para(doc, text, bold=False, italic=False, size=None, align=WD_ALIGN_PARAGRAPH.JUSTIFY, after=6, color=None, parse=True):
    p = doc.add_paragraph(); p.alignment = align; p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.15
    # **kalın** desteği
    parts = text.split('**') if parse else [text]
    for i, t in enumerate(parts):
        if not t: continue
        r = p.add_run(t); r.bold = bold or (i % 2 == 1); r.italic = italic
        if size: r.font.size = Pt(size)
        if color: r.font.color.rgb = RGBColor.from_string(color)
    return p

def bullet(doc, text, level=0):
    p = doc.add_paragraph(style='List Bullet'); p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.left_indent = Cm(0.63 + level * 0.63)
    parts = text.split('**')
    for i, t in enumerate(parts):
        if t: p.add_run(t).bold = (i % 2 == 1)
    return p

def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr(); sh = OxmlElement('w:shd')
    sh.set(qn('w:val'), 'clear'); sh.set(qn('w:color'), 'auto'); sh.set(qn('w:fill'), hexcolor); tcPr.append(sh)

def set_borders(table):
    """Akademik (üç çizgili) tablo görünümü: üst, başlık altı ve alt çizgi."""
    tbl = table._tbl; tblPr = tbl.tblPr
    b = OxmlElement('w:tblBorders')
    for edge, val in [('top', 'single'), ('bottom', 'single'), ('left', 'nil'), ('right', 'nil'), ('insideH', 'nil'), ('insideV', 'nil')]:
        e = OxmlElement(f'w:{edge}'); e.set(qn('w:val'), val); e.set(qn('w:sz'), '8'); e.set(qn('w:space'), '0'); e.set(qn('w:color'), '000000'); b.append(e)
    tblPr.append(b)

def head_rule(row):
    for c in row.cells:
        tcPr = c._tc.get_or_add_tcPr(); bd = OxmlElement('w:tcBorders'); e = OxmlElement('w:bottom')
        e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), '6'); e.set(qn('w:color'), '000000'); bd.append(e); tcPr.append(bd)

def table(doc, header, rows, widths, size=8, title=None, notes=None, first_left=True, group_rows=None):
    if title:
        p = para(doc, title, size=10, align=WD_ALIGN_PARAGRAPH.LEFT, after=3)
        p.paragraph_format.keep_with_next = True
    hdrs = header if isinstance(header[0], list) else [header]
    assert all(len(h) == len(widths) for h in hdrs), 'başlık/genişlik uyumsuz'
    t = doc.add_table(rows=0, cols=len(widths)); t.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_borders(t)
    for hi, h in enumerate(hdrs):
        r = t.add_row()
        for i, txt in enumerate(h):
            c = r.cells[i]; c.text = ''
            pp = c.paragraphs[0]; run = pp.add_run(txt); run.bold = True; run.font.size = Pt(size)
            pp.alignment = WD_ALIGN_PARAGRAPH.LEFT if (i == 0 and first_left) else WD_ALIGN_PARAGRAPH.CENTER
        if hi == len(hdrs) - 1: head_rule(r)
        # yinelenen başlık
        trPr = r._tr.get_or_add_trPr(); th = OxmlElement('w:tblHeader'); th.set(qn('w:val'), 'true'); trPr.append(th)
    for ri, row in enumerate(rows):
        assert isinstance(row, str) or len(row) == len(widths), row
        r = t.add_row()
        trPr = r._tr.get_or_add_trPr(); cs = OxmlElement('w:cantSplit'); cs.set(qn('w:val'), 'true'); trPr.append(cs)
        if isinstance(row, str):  # alt başlık satırı
            m = r.cells[0].merge(r.cells[-1]); m.text = ''
            run = m.paragraphs[0].add_run(row); run.bold = True; run.italic = True; run.font.size = Pt(size)
            shade(m, 'F2F2F2'); continue
        for i, txt in enumerate(row):
            c = r.cells[i]; c.text = ''
            lines = str(txt).split('\n')
            for li, ln in enumerate(lines):
                pp = c.paragraphs[0] if li == 0 else c.add_paragraph()
                pp.paragraph_format.space_after = Pt(0)
                pp.alignment = WD_ALIGN_PARAGRAPH.LEFT if (i == 0 and first_left) else WD_ALIGN_PARAGRAPH.CENTER
                bold = ln.startswith('**') and ln.endswith('**')
                run = pp.add_run(ln.strip('*') if bold else ln); run.font.size = Pt(size); run.bold = bold
                if li > 0 and i > 0: run.font.color.rgb = RGBColor(0x44, 0x44, 0x44)
    t.autofit = False
    grid = t._tbl.tblGrid
    for i, gc in enumerate(grid.findall(qn('w:gridCol'))): gc.set(qn('w:w'), str(int(widths[i] * 567)))
    for i, w in enumerate(widths): t.columns[i].width = Cm(w)
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)
            for pp in row.cells[i].paragraphs:
                pp.paragraph_format.space_before = Pt(1); pp.paragraph_format.space_after = Pt(1)
    nh = len(hdrs)
    for row in t.rows[:nh + 1]:
        for c in row.cells:
            for pp in c.paragraphs: pp.paragraph_format.keep_with_next = True
    if notes:
        for n in notes:
            para(doc, n, size=8, align=WD_ALIGN_PARAGRAPH.LEFT, after=1, parse=False)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)
    return t

def landscape(doc):
    s = doc.add_section(); s.orientation = WD_ORIENT.LANDSCAPE
    s.page_width, s.page_height = Cm(29.7), Cm(21.0)
    s.left_margin = s.right_margin = Cm(1.8); s.top_margin = s.bottom_margin = Cm(1.8)
def portrait(doc):
    s = doc.add_section(); s.orientation = WD_ORIENT.PORTRAIT
    s.page_width, s.page_height = Cm(21.0), Cm(29.7)
    s.left_margin = s.right_margin = Cm(2.2); s.top_margin = s.bottom_margin = Cm(2.0)

def figure(doc, path, caption, width=16.5):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(path, width=Cm(width))
    para(doc, caption, size=9, align=WD_ALIGN_PARAGRAPH.LEFT, after=10)

# ------------------------------------------------------------ türetilmiş özetler
def sig_letters(res):
    return ', '.join(l for l, v in res['dunn'].items() if v['p_bonf'] < 0.05) or '–'

def direction(res, a, b):
    da, db = res['desc'][str(a)]['medyan'], res['desc'][str(b)]['medyan']
    return 'daha yüksekti' if da > db else 'daha düşüktü'

def pair_sentence(v, res, letter):
    a, b = LET[letter]; dn = res['dunn'][letter]
    if dn['p_bonf'] < 0.05:
        return f"{GN[a].lower()} grubunda {GN[b].lower()} grubuna göre anlamlı olarak {direction(res, a, b)} ({pf(dn['p_bonf'], True)})"
    return f"{GN[a].lower()} ile {GN[b].lower()} grupları arasında anlamlı fark yoktu ({pf(dn['p_bonf'], True)})"

def group_desc_table(vars_, getres, dec_map=None):
    rows = []
    for v in vars_:
        res = getres(v)
        dec = (dec_map or {}).get(v)
        cells = [lab(v)]
        for g in G:
            ds = res['desc'][str(g)]
            cells.append(f"{ms(ds, dec)}\n{mm(ds, dec)}\n{mq(ds, dec)}")
        cells += [pf(res['p']), num(res['eps2'], 2), sig_letters(res)]
        rows.append(cells)
    return rows

GROUP_HDR = ['', 'Periimplantitis\n(n = 22)', 'Periimplant sağlık\n(n = 22)', 'Periodontitis\n(n = 22)', 'Klinik sağlık\n(n = 22)', 'p*', 'ε²', 'İkili farklar†']
GROUP_HDR = [[''] + ['Dental implant', '', 'Doğal diş', ''] + ['', '', ''],
             ['Değişken', 'Periimplantitis\n(n = 22)', 'Periimplant sağlık\n(n = 22)', 'Periodontitis\n(n = 22)', 'Klinik sağlık\n(n = 22)', 'p*', 'ε²', 'İkili farklar†']]
GW = [4.4, 3.9, 3.9, 3.9, 3.9, 1.6, 1.2, 2.0]
LETTER_NOTE = ('† Bonferroni düzeltmeli Dunn testinde p < 0,05 olan ikili karşılaştırmalar: '
               'a: periimplantitis – periimplant sağlık; b: periodontitis – klinik sağlık; c: periimplantitis – periodontitis; '
               'd: periimplant sağlık – klinik sağlık; e: periimplantitis – klinik sağlık; f: periodontitis – periimplant sağlık. '
               'Düzeltilmiş p değerlerinin tamamı Ek Tablo 2\'de verilmiştir.')
CELL_NOTE = 'Hücrelerde sırasıyla: ortalama ± standart sapma; (minimum–maksimum); medyan (1. çeyrek–3. çeyrek).'
KW_NOTE = '* Kruskal-Wallis H testi (sd = 3). ε²: Kruskal-Wallis etki büyüklüğü (epsilon-kare).'

def fix_merge_header(t):
    # "Dental implant" ve "Doğal diş" başlıklarını birleştir
    r0 = t.rows[0]
    a = r0.cells[1].merge(r0.cells[2]); b = r0.cells[3].merge(r0.cells[4])
    for c, txt in [(a, 'Dental implant'), (b, 'Doğal diş')]:
        c.text = ''; run = c.paragraphs[0].add_run(txt); run.bold = True; run.font.size = Pt(8)
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

# ============================================================ 1) MAKALE BÖLÜMÜ
doc = new_doc()
para(doc, 'İSTATİSTİKSEL ANALİZ VE BULGULAR', bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, after=2)
para(doc, 'Periimplantitis, periodontitis, periimplant sağlık ve klinik sağlık gruplarında DOS/PİOS ve tükürük '
          'RANKL, OPG, IL-1β, NQO1 ve 3-NT düzeylerinin değerlendirilmesi', italic=True, size=11, align=WD_ALIGN_PARAGRAPH.CENTER, after=14)

# ---------------- Yöntem
doc.add_heading('2.X. İstatistiksel analiz', level=2)
allnonnormal = all(any(p is not None and p < 0.05 for p in R['biyo'][v]['shapiro_p'].values()) for v in ALLB)
n_clin_nonnorm = sum(any(p is not None and p < 0.05 for p in R['klinik'][v]['shapiro_p'].values()) or R['klinik'][v]['levene_p'] < 0.05 for v in CLIN)
para(doc, 'İstatistiksel analizler Python programlama dili (sürüm 3.13; SciPy 1.18 ve statsmodels 0.15 kütüphaneleri) kullanılarak '
          'gerçekleştirildi. Sürekli değişkenlerin normal dağılıma uygunluğu her grupta Shapiro-Wilk testi ile, varyansların homojenliği '
          'medyan temelli Levene testi ile incelendi. '
          + ('Biyokimyasal parametrelerin tamamında en az bir grupta normal dağılım varsayımı sağlanmadığından ' if allnonnormal else '')
          + f've klinik parametrelerin çoğunda ({len(CLIN)} parametreden {n_clin_nonnorm} tanesinde) normallik ya da varyans homojenliği varsayımlarından en az biri karşılanmadığından, '
          'grupların karşılaştırılmasında parametrik olmayan yöntemler tercih edildi. Sürekli değişkenler ortalama ± standart sapma '
          '(minimum–maksimum) ve medyan (1. çeyrek–3. çeyrek) olarak; kategorik değişkenler sayı (%) olarak sunuldu.')
para(doc, 'Dört çalışma grubu (periimplantitis, periimplant sağlık, periodontitis ve klinik sağlık) arasındaki farklılıklar Kruskal-Wallis H '
          'testi ile değerlendirildi ve etki büyüklüğü epsilon-kare (ε²) ile hesaplandı. Kruskal-Wallis testinde anlamlı fark saptanan '
          'parametrelerde ikili karşılaştırmalar Dunn testi ile yapıldı; çoklu karşılaştırmalar için p değerleri Bonferroni yöntemiyle '
          '(altı ikili karşılaştırma) düzeltildi. Kategorik değişkenlerin karşılaştırılmasında Pearson ki-kare testi; beklenen değeri 5\'in altında '
          'olan hücre oranı %20\'yi aştığında Fisher-Freeman-Halton kesin testi (100 000 tekrarlı Monte Carlo yaklaşımı) ve 2 × 2 tablolarda '
          'Fisher kesin testi kullanıldı. Periimplantitis ve periimplant sağlık gruplarına özgü implant ve protez özellikleri Fisher kesin testi '
          've Mann-Whitney U testi ile karşılaştırıldı.')
para(doc, 'Biyobelirteçlerin DOS/PİOS konsantrasyonları, toplam miktarın (pg/site veya ng/site) örneğin periotron ile ölçülüp mikrolitreye '
          'dönüştürülmüş hacmine bölünmesiyle hesaplandı. RANKL/OPG oranı, her iki belirteç aynı birime (pg) dönüştürülerek DOS/PİOS '
          'konsantrasyonları ve tükürük düzeyleri için ayrı ayrı hesaplandı.')
para(doc, 'Biyokimyasal ve klinik parametreler arasındaki ilişkiler ile biyobelirteçlerin kendi aralarındaki ilişkiler Spearman sıra '
          'korelasyon katsayısı (rho) ile tüm örneklemde ve ayrıca implant (periimplantitis + periimplant sağlık) ve diş '
          '(periodontitis + klinik sağlık) alt gruplarında ve her grubun kendi içinde incelendi. Çoklu korelasyon testleri için Benjamini-Hochberg yanlış keşif '
          'oranı (FDR) düzeltmesi uygulandı.')
para(doc, 'Biyobelirteçlerin hastalığı sağlıktan ayırt etme yeteneği, periimplantitis ile periimplant sağlık ve periodontitis ile '
          'klinik sağlık grupları için ayrı ayrı alıcı işletim karakteristiği (ROC) analizi ile değerlendirildi. Eğri altındaki alan (AUC) '
          've DeLong yöntemiyle %95 güven aralığı (GA) hesaplandı; AUC\'nin 0,5\'ten farkı Mann-Whitney U testi ile sınandı. Optimum eşik '
          'değerler Youden indeksi (duyarlılık + özgüllük − 1) en yüksek olacak şekilde belirlendi. Hastalık grubunda daha düşük medyana sahip '
          'belirteçlerde (ör. OPG) ROC eğrisi ters yönde (düşük değer = hastalık) hesaplandı.')
para(doc, f"Hastalık ve sağlık grupları arasındaki farkları saptamaya yönelik post-hoc istatistiksel güç, gözlenen veriden her grupta n = 22 "
          f"olacak şekilde yerine koyarak {R['guc_nsim']:,} kez yeniden örnekleme (bootstrap) yapılması ve her örneklemde Mann-Whitney U testinin "
          "uygulanması ile benzetim yoluyla hesaplandı; güç, iki yönlü α = 0,05 ve Bonferroni düzeltmeli α = 0,0083 düzeylerinde anlamlı sonuç "
          "veren örneklem oranı olarak raporlandı. Tüm analizlerde p < 0,05 istatistiksel olarak anlamlı kabul edildi.".replace(',000', '.000'))

# ---------------- Bulgular
doc.add_heading('3. Bulgular', level=1)
doc.add_heading('3.1. Demografik özellikler', level=2)
dm = R['demografi']
para(doc, f"Çalışmaya her grupta 22 olmak üzere toplam {R['n_toplam']} birey dahil edildi. Gruplar arasında yaş "
          f"({pf(dm['yas']['p'], True)}) ve cinsiyet dağılımı ({pf(dm['cinsiyet']['p'], True)}) açısından istatistiksel olarak anlamlı fark "
          f"saptanmadı (Tablo 1). Örnek alınan bölgenin (diş/implant tipi) dağılımı gruplar arasında farklıydı ({pf(dm['bolge']['p'], True)}); "
          f"implant gruplarında örneklerin çoğunluğu molar bölgeden, klinik sağlık grubunda ise premolar bölgeden alınmıştı. "
          f"Günlük diş fırçalama sıklığı ({pf(dm['fircalama']['p'], True)}) ve ağızdaki diş sayısı ({pf(dm['dis_sayisi']['p'], True)}) "
          f"da gruplar arasında anlamlı farklılık gösterdi; diş fırçalama sıklığı hastalık gruplarında sağlıklı gruplara göre daha düşüktü "
          f"ve periimplantitis grubunda ağızdaki diş sayısı en düşük düzeydeydi.")
doc.add_heading('3.2. Klinik parametreler', level=2)
K = R['klinik']
clin_ab = all(K[v]['dunn']['a']['p_bonf'] < 0.05 and K[v]['dunn']['b']['p_bonf'] < 0.05 for v in CLIN)
clin_cd = [v for v in CLIN if K[v]['dunn']['c']['p_bonf'] < 0.05 or K[v]['dunn']['d']['p_bonf'] < 0.05]
para(doc, 'Klinik parametrelerin gruplara göre karşılaştırması Tablo 2\'de sunulmuştur. DOS/PİOS hacmi, PI, SD, Total SD, GI, KAS ve SK '
          'değerlerinin tümü gruplar arasında anlamlı farklılık gösterdi (tümü için p < 0,001). '
          + ('İkili karşılaştırmalarda bu parametrelerin tamamı periimplantitis grubunda periimplant sağlık grubuna göre ve periodontitis '
             'grubunda klinik sağlık grubuna göre anlamlı olarak daha yüksek bulundu. ' if clin_ab else '')
          + ('Buna karşın aynı klinik duruma sahip implant ve diş grupları (periimplantitis – periodontitis ve periimplant sağlık – klinik sağlık) '
             'arasında hiçbir klinik parametrede anlamlı fark saptanmadı.' if not clin_cd else
             'Aynı klinik duruma sahip implant ve diş grupları arasında anlamlı fark gösteren parametreler: ' + ', '.join(lab(v) for v in clin_cd) + '.'))

doc.add_heading('3.3. Biyokimyasal parametreler', level=2)
B = R['biyo']
def marker_paragraph(sk, tabno):
    sents = []
    for v in SETS[sk]:
        res = B[v]; m = vname(v)
        s = (f"{m} düzeyleri gruplar arasında " + ('anlamlı farklılık gösterdi' if res['p'] < 0.05 else 'anlamlı farklılık göstermedi')
             + f" ({pf(res['p'], True)}, ε² = {num(res['eps2'], 2)}).")
        if res['p'] < 0.05:
            s += f" {m} düzeyi " + pair_sentence(v, res, 'a') + '; ' + pair_sentence(v, res, 'b') + '.'
            cd = [l for l in ['c', 'd'] if res['dunn'][l]['p_bonf'] < 0.05]
            if cd:
                s += f" Aynı klinik durumdaki implant ve diş grupları karşılaştırıldığında {m} düzeyi " + '; '.join(pair_sentence(v, res, l) for l in cd) + '.'
        sents.append(s)
    return ' '.join(sents)

para(doc, f"**DOS/PİOS total miktarları.** Tablo 3 ve Şekil 1'de sunulmuştur. " + marker_paragraph('t', 3))
para(doc, f"**DOS/PİOS konsantrasyonları.** Tablo 4 ve Şekil 2'de sunulmuştur. " + marker_paragraph('c', 4))
para(doc, f"**Tükürük düzeyleri.** Tablo 5 ve Şekil 3'te sunulmuştur. " + marker_paragraph('s', 5))

doc.add_heading('3.4. Periimplantitis ve periimplant sağlık gruplarında implant özellikleri', level=2)
IM = R['implant']
sigimp = [k for k, v in IM.items() if v['p'] < 0.05]
nsimp = [k for k, v in IM.items() if v['p'] >= 0.05]
para(doc, 'İmplant gruplarına özgü özellikler Tablo 6\'da karşılaştırılmıştır. Periimplantitis grubunda periimplant sağlık grubuna göre '
          + ', '.join(f"{IM[k]['ad'].lower()} ({IM[k]['gosterilen'].lower()}; sırasıyla %{100*IM[k]['n1']/22:.1f} ve %{100*IM[k]['n3']/22:.1f}; {pf(IM[k]['p'], True)})".replace('.', ',', 2)
                      for k in sigimp if 'n1' in IM[k])
          + ' anlamlı olarak daha sık görüldü. '
          + ', '.join(trlow(IM[k]['ad']) for k in nsimp) + ' açısından gruplar arasında anlamlı fark saptanmadı. '
          'Süpürasyon ve perisimantitis periimplantitis tanı ölçütleriyle ilişkili olduğundan bu farklar beklenen bulgulardır.')

doc.add_heading('3.5. Korelasyonlar', level=2)
KT = R['korelasyon']
def cnt(blk, k): L = KT[k][blk]; return sum(r['q_fdr'] < 0.05 for r in L), len(L)
st, nt = cnt('biyo_klinik', 'tum'); si, ni = cnt('biyo_klinik', 'implant'); sd_, nd = cnt('biyo_klinik', 'dis')
top = sorted(KT['tum']['biyo_klinik'], key=lambda r: -abs(r['rho']))[:3]
def rr(r): return f"rho = {num(r['rho'], 3)}, {pf(r['p'], True)}"
para(doc, f"Tüm örneklemde (n = 88) biyobelirteçler ile klinik parametreler arasında incelenen {nt} ilişkinin {st} tanesi FDR düzeltmesi "
          f"sonrasında anlamlıydı (Tablo 7, Şekil 5). Anlamlı ilişkilerin tamamında RANKL, NQO1, 3-NT, IL-1β ve RANKL/OPG oranı klinik "
          f"parametrelerle pozitif, OPG ise negatif yönde ilişkiliydi. En güçlü ilişkiler " + '; '.join(f"{mlow(r['x'])} {vname(r['x'])} ile {CLAB[r['y']]} ({rr(r)})" for r in top)
          + f" arasında gözlendi. Benzer şekilde implant alt grubunda (n = 44) {si}/{ni}, diş alt grubunda (n = 44) {sd_}/{nd} ilişki FDR "
          "düzeltmesi sonrası anlamlıydı (Ek Tablo 3a-b). Bu örneklemler hasta ve sağlıklı bireyleri birlikte içerdiğinden ilişkilerin önemli bir "
          "kısmı gruplar arasındaki farkları yansıtmaktadır. Bu nedenle korelasyonlar her grup içinde ayrıca incelendi (n = 22); grup içi "
          + ', '.join(f"{GN[g].lower()} grubunda {cnt('biyo_klinik', f'g{g}')[0]}" for g in G)
          + f" ilişki FDR düzeltmesi sonrası anlamlıydı (ham p < 0,05 olan grup içi ilişkiler Ek Tablo 4'te verilmiştir).")
bb = KT['tum']
def strongest(blk):
    r = max(bb[blk], key=lambda r: abs(r['rho'])); return r
r1 = strongest('biyo_biyo_t'); r2 = strongest('biyo_biyo_s')
dt = bb['dos_tukuruk']
para(doc, f"Biyobelirteçler arasındaki korelasyonlar Tablo 8'de sunulmuştur. DOS/PİOS'ta en güçlü ilişki {vname(r1['x'])} ile {vname(r1['y'])} "
          f"arasında ({rr(r1)}), tükürükte ise {vname(r2['x'])} ile {vname(r2['y'])} arasında ({rr(r2)}) saptandı. Aynı belirtecin DOS/PİOS ve "
          "tükürük düzeyleri arasında " + ', '.join(f"{vname(r['x'])} için rho = {num(r['rho'], 3)}" for r in dt) + " olmak üzere pozitif "
          "korelasyon bulundu.")

doc.add_heading('3.6. ROC analizi', level=2)
RO = R['roc']
def best(kar, k=4):
    return sorted(RO[kar].items(), key=lambda kv: -kv[1]['auc'])[:k]
def rocs(v, r): return f"{mlow(v)} {vname(v)} (AUC = {num(r['auc'], 3)})"
perf_i = [v for v, r in RO['implant'].items() if r['auc'] >= 0.999]; perf_d = [v for v, r in RO['dis'].items() if r['auc'] >= 0.999]
weak_i = [v for v, r in RO['implant'].items() if r['p'] >= 0.05]; weak_d = [v for v, r in RO['dis'].items() if r['p'] >= 0.05]
para(doc, 'ROC analizi sonuçları Tablo 9 ve Şekil 4\'te sunulmuştur. Periimplantitisin periimplant sağlıktan ayırt edilmesinde en yüksek AUC '
          'değerleri ' + ', '.join(rocs(v, r) for v, r in best('implant')) + ' için elde edildi'
          + (('; ' + ' ve '.join(f'{mlow(v)} {vname(v)}' for v in perf_i) + ' iki grubu tam olarak ayırdı') if perf_i else '') + '. '
          'Periodontitisin klinik sağlıktan ayırt edilmesinde ise ' + ', '.join(f'{mlow(v)} {vname(v)}' for v in perf_d)
          + ' iki grubu tam olarak ayırdı (AUC = 1,000). '
          + ('Anlamlı ayırt edicilik göstermeyen ölçümler: implant karşılaştırmasında ' + (', '.join(f'{mlow(v)} {vname(v)}' for v in weak_i) or 'yok')
             + '; diş karşılaştırmasında ' + (', '.join(f'{mlow(v)} {vname(v)}' for v in weak_d) or 'yok') + '.'))

doc.add_heading('3.7. Post-hoc güç analizi', level=2)
GU = R['guc']
g80i = [v for v in ALLB if GU['implant'][v]['guc_005'] >= 0.80]; g80d = [v for v in ALLB if GU['dis'][v]['guc_005'] >= 0.80]
low_i = [v for v in ALLB if GU['implant'][v]['guc_005'] < 0.80]; low_d = [v for v in ALLB if GU['dis'][v]['guc_005'] < 0.80]
def lst(L, kar): return ', '.join(f"{mlow(v)} {vname(v)} (%{100*GU[kar][v]['guc_005']:.0f})" for v in L)
para(doc, f"Post-hoc güç analizi sonuçları Tablo 10'da sunulmuştur. α = 0,05 düzeyinde periimplantitis – periimplant sağlık karşılaştırmasında "
          f"{len(ALLB)} ölçümün {len(g80i)} tanesinde, periodontitis – klinik sağlık karşılaştırmasında {len(g80d)} tanesinde istatistiksel güç "
          f"%80 veya üzerindeydi. Gücün %80'in altında kaldığı ölçümler implant karşılaştırmasında {lst(low_i, 'implant')}; diş karşılaştırmasında "
          f"{lst(low_d, 'dis')} idi.")

# ---------------- TABLOLAR (yatay sayfa)
landscape(doc)
doc.add_heading('Tablolar', level=1)
# Tablo 1
rows = []
for v in ['yas']:
    res = dm[v]; rows.append([CLAB[v]] + [f"{ms(res['desc'][str(g)], 2)}\n{mm(res['desc'][str(g)], 0)}" for g in G] + [pf(res['p']), 'Kruskal-Wallis'])
cs = dm['cinsiyet']
for i, lv in enumerate(['Erkek', 'Kadın']):
    rows.append([f'Cinsiyet – {lv}, n (%)'] + [f"{cs['tablo'][i][j]} ({100*cs['tablo'][i][j]/22:.1f})".replace('.', ',') for j in range(4)]
                + ([pf(cs['p']), 'Ki-kare'] if i == 0 else ['', '']))
bl = dm['bolge']
for i, lv in enumerate(['Kesici', 'Kanin', 'Premolar', 'Molar']):
    rows.append([f'Örnek bölgesi – {lv}, n (%)'] + [f"{bl['tablo'][i][j]} ({100*bl['tablo'][i][j]/22:.1f})".replace('.', ',') for j in range(4)]
                + ([pf(bl['p']), 'Fisher-Freeman-Halton'] if i == 0 else ['', '']))
for v in ['fircalama', 'dis_sayisi']:
    res = dm[v]; rows.append([CLAB[v]] + [f"{ms(res['desc'][str(g)], 2)}\n{mq(res['desc'][str(g)], 0 if v=='dis_sayisi' else 1)}" for g in G]
                             + [pf(res['p']) + ('\n(' + sig_letters(res) + ')' if res['p'] < 0.05 else ''), 'Kruskal-Wallis'])
t = table(doc, [[''] + ['Dental implant', '', 'Doğal diş', ''] + ['', ''],
                ['Değişken', 'Periimplantitis\n(n = 22)', 'Periimplant sağlık\n(n = 22)', 'Periodontitis\n(n = 22)', 'Klinik sağlık\n(n = 22)', 'p', 'Test']],
          rows, [5.5, 3.6, 3.6, 3.6, 3.6, 2.0, 3.4], title='**Tablo 1.** Grupların demografik özellikleri.',
          notes=['Yaş: ortalama ± SS (minimum–maksimum). Diş fırçalama sıklığı ve diş sayısı: ortalama ± SS ve medyan (1.–3. çeyrek).',
                 'Parantez içindeki harfler Bonferroni düzeltmeli Dunn testinde anlamlı ikili farkları gösterir (harf tanımları Tablo 2 dipnotunda).'])
fix_merge_header(t)
# Tablo 2
dec = {'hacim': 2, 'pi': 2, 'sd': 2, 'tsd': 2, 'gi': 2, 'kas': 2, 'sk': 1}
t = table(doc, GROUP_HDR, group_desc_table(CLIN, lambda v: K[v], dec), GW, title='**Tablo 2.** Klinik parametrelerin gruplara göre karşılaştırılması.',
          notes=[CELL_NOTE, KW_NOTE, LETTER_NOTE, 'PI: plak indeksi; SD: sondalama derinliği; GI: gingival indeks; KAS: klinik ataşman seviyesi; SK: sondalamada kanama.'])
fix_merge_header(t)
for no, sk, ttl in [(3, 't', 'DOS/PİOS total biyobelirteç miktarlarının'), (4, 'c', 'DOS/PİOS biyobelirteç konsantrasyonlarının'), (5, 's', 'Tükürük biyobelirteç düzeylerinin')]:
    extra = []
    if sk == 'c': extra = ['RANKL/OPG: RANKL (pg/µl) / OPG (pg/µl), birimsiz.']
    if sk == 's': extra = ['RANKL/OPG: tükürük RANKL (pg/ml) / OPG (pg/ml), birimsiz.']
    t = table(doc, GROUP_HDR, group_desc_table(SETS[sk], lambda v: B[v]), GW, title=f'**Tablo {no}.** {ttl} gruplara göre karşılaştırılması.',
              notes=[CELL_NOTE, KW_NOTE, LETTER_NOTE] + extra)
    fix_merge_header(t)
# Tablo 6
rows = []
for k, v in IM.items():
    if 'n1' in v:
        rows.append([f"{v['ad']} – {v['gosterilen']}, n (%)", f"{v['n1']} ({100*v['n1']/22:.1f})".replace('.', ','),
                     f"{v['n3']} ({100*v['n3']/22:.1f})".replace('.', ','), pf(v['p']), v['test']])
    else:
        rows.append([v['ad'], f"{ms(v['desc1'], 2)}\n{mq(v['desc1'], 1)}", f"{ms(v['desc3'], 2)}\n{mq(v['desc3'], 1)}", pf(v['p']), v['test']])
table(doc, ['Özellik', 'Periimplantitis (n = 22)', 'Periimplant sağlık (n = 22)', 'p', 'Test'], rows, [7.5, 4.5, 4.5, 2.2, 4.0],
      title='**Tablo 6.** Periimplantitis ve periimplant sağlık gruplarında implant ve protez özellikleri.',
      notes=['Sürekli değişkenler: ortalama ± SS ve medyan (1.–3. çeyrek).'])
# Tablo 7: biyobelirteç–klinik korelasyon (tüm örneklem)
def corr_table(k, title, notes_extra=''):
    L = {(r['x'], r['y']): r for r in KT[k]['biyo_klinik']}
    rows = []
    for sk in ['t', 'c', 's']:
        rows.append(MED[sk])
        for v in SETS[sk]:
            rows.append([lab(v)] + [num(L[(v, c)]['rho'], 3) + stars(L[(v, c)]['q_fdr']) for c in CLIN])
    table(doc, ['Biyobelirteç'] + [CLAB[c] for c in CLIN], rows, [5.2] + [2.9] * 7, title=title,
          notes=['Değerler Spearman korelasyon katsayısıdır (rho). Benjamini-Hochberg FDR düzeltmesi sonrası: * q < 0,05; ** q < 0,01; *** q < 0,001.' + notes_extra])
corr_table('tum', '**Tablo 7.** Biyobelirteçler ile klinik parametreler arasındaki Spearman korelasyonları (tüm örneklem, n = 88).')
# Tablo 8
rows = []
for blk, ttl in [('biyo_biyo_t', 'DOS/PİOS total miktarlar arasında'), ('biyo_biyo_s', 'Tükürük düzeyleri arasında'), ('dos_tukuruk', 'Aynı belirtecin DOS/PİOS ve tükürük düzeyleri arasında')]:
    rows.append(ttl)
    for i, r in enumerate(KT['tum'][blk]):
        cells = [f"{vname(r['x'])} – {vname(r['y'])}" if blk != 'dos_tukuruk' else f"{vname(r['x'])} (DOS/PİOS) – {vname(r['y'])} (tükürük)"]
        for k in ['tum', 'implant', 'dis']:
            rk = KT[k][blk][i]; assert rk['x'] == r['x'] and rk['y'] == r['y']
            cells.append(f"{num(rk['rho'], 3)}{stars(rk['q_fdr'])}\n{pf(rk['p'], True)}")
        rows.append(cells)
table(doc, ['Belirteç çifti', 'Tüm örneklem (n = 88)', 'İmplant alt grubu (n = 44)', 'Diş alt grubu (n = 44)'], rows, [8.0, 4.5, 4.5, 4.5],
      title='**Tablo 8.** Biyobelirteçler arasındaki Spearman korelasyonları.',
      notes=['rho ve ham p değeri. Benjamini-Hochberg FDR düzeltmesi (her blok içinde) sonrası: * q < 0,05; ** q < 0,01; *** q < 0,001. '
             'DOS/PİOS – tükürük satırında RANKL/OPG için DOS/PİOS konsantrasyon oranı kullanılmıştır.'])
# Tablo 9: ROC
rows = []
for sk in ['t', 'c', 's']:
    rows.append(MED[sk])
    for v in SETS[sk]:
        cells = [lab(v)]
        for kar in ['implant', 'dis']:
            r = RO[kar][v]
            ci = '(tam ayrım)‡' if r['auc'] >= 0.999 else f"({num(r['ci_alt'], 3)}–{num(r['ci_ust'], 3)})"
            cells += [f"{num(r['auc'], 3)}\n{ci}", pf(r['p']), f"{r['yon']} {num(r['esik'])}", f"{100*r['duyarlilik']:.1f} / {100*r['ozgulluk']:.1f}".replace('.', ',')]
        rows.append(cells)
t = table(doc, [['', 'Periimplantitis – periimplant sağlık', '', '', '', 'Periodontitis – klinik sağlık', '', '', ''],
                ['Biyobelirteç', 'AUC (%95 GA)', 'p', 'Eşik değer', 'Duyarlılık / Özgüllük (%)', 'AUC (%95 GA)', 'p', 'Eşik değer', 'Duyarlılık / Özgüllük (%)']],
          rows, [4.6, 2.6, 1.5, 2.6, 2.6, 2.6, 1.5, 2.6, 2.6], title='**Tablo 9.** Biyobelirteçlerin hastalık ve sağlığı ayırt etmedeki ROC analizi sonuçları.',
          notes=['AUC: eğri altındaki alan; GA: güven aralığı (DeLong). p: H0: AUC = 0,5 (Mann-Whitney U). Eşik değer Youden indeksine göre belirlenmiştir; '
                 '"≥" eşik ve üzeri değerlerin, "≤" eşik ve altı değerlerin hastalık lehine olduğunu gösterir (≤: düşük değer hastalıkla ilişkili).',
                 '‡ AUC = 1,000: iki grup tam olarak ayrılmıştır; bu durumda DeLong standart hatası sıfır olduğundan güven aralığı hesaplanamaz.',
                 'Eşik değerler aynı örneklemde belirlendiğinden iyimser olabilir; bağımsız bir örneklemde doğrulanmaları gerekir.'])
r0 = t.rows[0]; a = r0.cells[1].merge(r0.cells[4]); b = r0.cells[5].merge(r0.cells[8])
for c, txt in [(a, 'Periimplantitis – periimplant sağlık'), (b, 'Periodontitis – klinik sağlık')]:
    c.text = ''; run = c.paragraphs[0].add_run(txt); run.bold = True; run.font.size = Pt(8); c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
# Tablo 10: güç
rows = []
for sk in ['t', 'c', 's']:
    rows.append(MED[sk])
    for v in SETS[sk]:
        cells = [lab(v)]
        for kar, l in [('implant', 'a'), ('dis', 'b')]:
            cells += [pf(B[v]['dunn'][l]['p_bonf']), f"{100*GU[kar][v]['guc_005']:.1f}".replace('.', ','), f"{100*GU[kar][v]['guc_bonf']:.1f}".replace('.', ',')]
        rows.append(cells)
t = table(doc, [['', 'Periimplantitis – periimplant sağlık', '', '', 'Periodontitis – klinik sağlık', '', ''],
                ['Biyobelirteç', 'Dunn p (Bonferroni)', 'Güç (%), α = 0,05', 'Güç (%), α = 0,0083', 'Dunn p (Bonferroni)', 'Güç (%), α = 0,05', 'Güç (%), α = 0,0083']],
          rows, [5.5, 3.3, 3.3, 3.3, 3.3, 3.3, 3.3], title='**Tablo 10.** Hastalık ve sağlık grupları arasındaki farklar için post-hoc istatistiksel güç.',
          notes=[f"Güç, gözlenen verilerden her grupta n = 22 olacak şekilde {R['guc_nsim']} bootstrap örneklemi alınarak Mann-Whitney U testinin anlamlı "
                 "sonuç verme oranı olarak hesaplanmıştır. α = 0,0083 = 0,05/6 (Bonferroni)."])
r0 = t.rows[0]; a = r0.cells[1].merge(r0.cells[3]); b = r0.cells[4].merge(r0.cells[6])
for c, txt in [(a, 'Periimplantitis – periimplant sağlık'), (b, 'Periodontitis – klinik sağlık')]:
    c.text = ''; run = c.paragraphs[0].add_run(txt); run.bold = True; run.font.size = Pt(8); c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

# ---------------- EK TABLOLAR
doc.add_heading('Ek tablolar', level=1)
rows = []
allv = [('Klinik', CLIN, K)] + [(MED[sk], SETS[sk], B) for sk in ['t', 'c', 's']]
for ttl, vs, src in allv:
    rows.append(ttl)
    for v in vs:
        r = src[v]
        rows.append([lab(v)] + [pf(r['shapiro_p'][str(g)]) if r['shapiro_p'][str(g)] is not None else '–' for g in G] + [pf(r['levene_p'])])
table(doc, ['Değişken', 'Periimplantitis', 'Periimplant sağlık', 'Periodontitis', 'Klinik sağlık', 'Levene p'], rows, [6.5, 3.3, 3.3, 3.3, 3.3, 3.0],
      title='**Ek Tablo 1.** Normallik (Shapiro-Wilk p) ve varyans homojenliği (medyan temelli Levene p) test sonuçları.',
      notes=['p < 0,05: ilgili grupta normal dağılım (veya varyans homojenliği) varsayımı sağlanmamaktadır.'])
rows = []
for ttl, vs, src in allv:
    rows.append(ttl)
    for v in vs:
        r = src[v]; rows.append([lab(v)] + [pf(r['dunn'][l]['p_bonf']) + ('' if r['dunn'][l]['p_bonf'] >= 0.05 else ' *') for l in 'abcdef'])
table(doc, ['Değişken', 'a: PİT – PİS', 'b: PD – KS', 'c: PİT – PD', 'd: PİS – KS', 'e: PİT – KS', 'f: PD – PİS'], rows, [6.5] + [3.0] * 6,
      title='**Ek Tablo 2.** Bonferroni düzeltmeli Dunn testi ikili karşılaştırma p değerleri.',
      notes=['PİT: periimplantitis; PİS: periimplant sağlık; PD: periodontitis; KS: klinik sağlık. * p < 0,05.'])
corr_table('implant', '**Ek Tablo 3a.** Biyobelirteçler ile klinik parametreler arasındaki Spearman korelasyonları – implant alt grubu (periimplantitis + periimplant sağlık, n = 44).')
corr_table('dis', '**Ek Tablo 3b.** Biyobelirteçler ile klinik parametreler arasındaki Spearman korelasyonları – diş alt grubu (periodontitis + klinik sağlık, n = 44).')

rows = []
for g in G:
    L = [r for r in KT[f'g{g}']['biyo_klinik'] if r['p'] < 0.05]
    rows.append(f"{GN[g]} (n = 22) – ham p < 0,05 olan {len(L)} ilişki")
    for r in sorted(L, key=lambda r: r['p']):
        rows.append([f"{medium(r['x'])} {lab(r['x'])}", CLAB[r['y']], num(r['rho'], 3), pf(r['p']), pf(r['q_fdr'])])
table(doc, ['Biyobelirteç', 'Klinik parametre', 'rho', 'p', 'q (FDR)'], rows, [9.5, 4.5, 2.5, 2.5, 2.5],
      title='**Ek Tablo 4.** Grup içi Spearman korelasyonları (biyobelirteç – klinik parametre; yalnızca ham p < 0,05 olanlar).',
      notes=['Her grupta 119 korelasyon test edilmiştir; q: Benjamini-Hochberg FDR düzeltmeli p değeri (grup içinde).'])

# ---------------- ŞEKİLLER
portrait(doc)
doc.add_heading('Şekiller', level=1)
figure(doc, os.path.join(FIG, 'sekil1_dos_total.png'), '**Şekil 1.** Gruplara göre DOS/PİOS total biyobelirteç miktarları. Kutular medyan ve çeyrekler arası aralığı, '
       'noktalar bireysel değerleri göstermektedir. Köprüler Bonferroni düzeltmeli Dunn testinde anlamlı farkları belirtir (* p < 0,05; ** p < 0,01; *** p < 0,001).')
figure(doc, os.path.join(FIG, 'sekil2_dos_konsantrasyon.png'), '**Şekil 2.** Gruplara göre DOS/PİOS biyobelirteç konsantrasyonları ve RANKL/OPG oranı.')
figure(doc, os.path.join(FIG, 'sekil3_tukuruk.png'), '**Şekil 3.** Gruplara göre tükürük biyobelirteç düzeyleri ve RANKL/OPG oranı.')
figure(doc, os.path.join(FIG, 'sekil4_roc.png'), '**Şekil 4.** Periimplantitis – periimplant sağlık (sol) ve periodontitis – klinik sağlık (sağ) ayrımında biyobelirteçlerin ROC eğrileri.', width=15)
figure(doc, os.path.join(FIG, 'sekil5_korelasyon.png'), '**Şekil 5.** DOS/PİOS total miktarları ve tükürük düzeyleri ile klinik parametreler arasındaki Spearman korelasyon katsayıları (tüm örneklem).', width=14)
doc.save(os.path.join(out, 'Makale_Istatistik_Bolumu.docx'))

# ============================================================ 2) AÇIKLAMA RAPORU
doc = new_doc()
para(doc, 'İSTATİSTİKSEL ANALİZ – ADIM ADIM AÇIKLAMA', bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, after=4)
para(doc, 'Bu dosya, analizde neyin, neden ve nasıl yapıldığını sade bir dille anlatır. Makaleye girecek metin ve tablolar ayrı dosyadadır '
          '(Makale_Istatistik_Bolumu.docx).', italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, after=12)

doc.add_heading('1. Kısa özet', level=1)
bullet(doc, f"{R['n_toplam']} birey analiz edildi; her grupta 22 kişi vardı. Gruplar yaş ve cinsiyet açısından benzerdi.")
bullet(doc, 'Tüm klinik parametreler (PI, SD, GI, KAS, SK vb.) hastalık gruplarında sağlıklı gruplara göre belirgin şekilde yüksekti. '
            'Aynı klinik durumdaki implant ve diş grupları ise birbirine benziyordu.')
bullet(doc, 'Genel olarak RANKL, NQO1, 3-NT ve RANKL/OPG oranı hastalık gruplarında daha yüksek, OPG daha düşüktü (her ölçüm ve karşılaştırma için anlamlılık tablolarda ayrı ayrı verilmiştir). IL-1β\'nın sonucu ölçüm ortamına göre değişti: '
            'DOS/PİOS\'ta periimplantitisi, tükürükte ise periodontitisi sağlıktan ayırdı.')
bullet(doc, 'Tükürük RANKL ve RANKL/OPG oranı her iki karşılaştırmada da hasta ve sağlıklı bireyleri tam olarak ayırdı (AUC = 1,00).')
bullet(doc, '**Excel\'de bir hesaplama hatası bulundu ve düzeltildi** (3-NT konsantrasyonu; ayrıntılar Bölüm 3\'te).')

doc.add_heading('2. Veri ve gruplar', level=1)
para(doc, 'Excel dosyasının "Sayfa1" sayfası kullanıldı ("Sayfa2" ELISA kit bilgilerini içerdiği için analize alınmadı). Her satır bir hastadır. Gruplar:')
for g in [1, 2, 3, 4]: bullet(doc, f'Grup {g} = {GN[g]} (n = {R["n_grup"][str(g)]})')
para(doc, 'Tablolarda gruplar örnek makaledeki gibi "Dental implant" (periimplantitis, periimplant sağlık) ve "Doğal diş" (periodontitis, '
          'klinik sağlık) başlıkları altında sıralandı. Biyobelirteçler (RANKL, OPG, IL-1β, NQO1, 3-NT) üç ayrı biçimde analiz edildi: '
          '(1) DOS/PİOS total miktar (örnek başına miktar), (2) DOS/PİOS konsantrasyonu (total miktar ÷ sıvı hacmi) ve (3) tükürük düzeyi.')

doc.add_heading('3. Veri kontrolü – bulunan sorunlar ve yapılanlar', level=1)
para(doc, 'Analizden önce verinin iç tutarlılığı kontrol edildi. Her biyobelirteç için "konsantrasyon = total miktar ÷ hacim" eşitliğinin '
          'sağlanıp sağlanmadığına bakıldı.')
n3 = R['kontrol']['nt3']; ex = n3['ornek'][0]
para(doc, f"**Sorun 1 – 3-NT konsantrasyonu hatalı hesaplanmış (düzeltildi).** RANKL, OPG, IL-1β ve NQO1'de eşitlik tüm hastalarda sağlanıyordu. "
          f"3-NT'de ise {n3['uyumsuz_satir_sayisi']} hastada (Grup 1 ve Grup 3'ün tamamı) sağlanmıyordu. İnceleme sonucunda, Grup 1'deki her "
          f"hastanın 3-NT konsantrasyonunun Grup 3'te aynı sıradaki hastanın hacmiyle hesaplandığı (ve tersi) anlaşıldı; bu varsayımla "
          f"yeniden hesaplanan değerler Excel'dekilerle birebir (%0,3'ten küçük yuvarlama farkıyla) örtüştü. Örnek: Excel satır {ex['satir']}'de "
          f"hacim {num(ex['hacim'], 2)} µl, 3-NT total {num(ex['nt3_t'], 2)} ng iken Excel'deki konsantrasyon {num(ex['nt3_c_excel'], 2)} ng/µl'dir; "
          f"bu değer {num(ex['kullanilan_hacim'], 2)} µl hacimle (Grup 3'ün ilk hastası) elde edilir. Doğru değer {num(ex['nt3_t'], 2)} ÷ "
          f"{num(ex['hacim'], 2)} = {num(ex['dogru_kons'], 2)} ng/µl'dir.")
ne = R['nt3_excel_duyarlilik']
para(doc, f"**Yapılan:** Analizde 3-NT konsantrasyonu her hasta için kendi hacmiyle yeniden hesaplandı. Hatalı değerlerle analiz yapılsaydı "
          f"da genel sonuç değişmeyecekti (Kruskal-Wallis {pf(ne['p'], True)}; düzeltilmiş verilerde {pf(B['nt3_c']['p'], True)}), ancak "
          "ortalama ve medyan değerler farklı olacaktı. **Lütfen ham Excel dosyanızdaki 3-NT konsantrasyon sütununu da düzeltiniz.**")
para(doc, f"**Not 2 – RANKL/OPG oranı.** Excel'deki oran 4 ondalık basamağa yuvarlandığı için çok küçük değerlerde %4'e varan yuvarlama "
          f"farkı vardı (en büyük mutlak fark {R['kontrol']['oran']['max_mutlak_fark']:.5f}). Oran, konsantrasyonlardan tam hassasiyetle "
          "yeniden hesaplandı. Tükürük için Excel'de oran bulunmadığından aynı şekilde (RANKL pg/ml ÷ OPG pg/ml) hesaplanarak eklendi.".replace('0.0', '0,0'))
te = R['kontrol']['tekrar_eden_degerler']['nt3_t']
para(doc, '**Not 3 – Tekrarlayan değerler.** 3-NT total miktarında bazı değerler birçok hastada birebir aynıdır (' +
          ', '.join(f"{k.replace('.', ',')} ng/site: {v} hasta" for k, v in te.items()) + '). Bu durum genellikle ölçüm alt sınırının altında kalan '
          'örneklere sabit bir değer atandığını düşündürür. Bu bir hata değildir, ancak yönteme "saptama sınırının altındaki değerler için … '
          'değeri atanmıştır" şeklinde bir cümle eklemeniz gerekebilir. Ayrıca sağlıklı gruplarda RANKL değerleri (yaklaşık 100–110 pg) kit ölçüm '
          'aralığının alt sınırına yakındır.')
para(doc, '**Not 4 – İmplanta özgü değişkenler** (bruksizm, keratinize mukoza, protez tipi vb.) yalnızca Grup 1 ve Grup 3\'te doludur; bu '
          'beklenen bir durumdur. Bunlar yalnızca bu iki grup arasında karşılaştırıldı. Diğer sütunlarda eksik veri ve tekrarlanan satır yoktu; '
          'yaş, cinsiyet, bölge kodları ve yüzdeler beklenen aralıklardaydı.')

doc.add_heading('4. Analiz adımları', level=1)
EPS_MIN = min(r['eps2'] for r in list(B.values()) + [K[v] for v in CLIN]); EPS_MAX = max(r['eps2'] for r in list(B.values()) + [K[v] for v in CLIN])
steps = [
    ('Adım 1 – Dağılım kontrolü',
     'Her grupta verilerin normal dağılıp dağılmadığı Shapiro-Wilk testiyle, grupların varyanslarının benzer olup olmadığı Levene testiyle incelendi. '
     'Biyobelirteçlerin hepsinde en az bir grupta normal dağılım bozuktu (değerler çarpık, birkaç aşırı yüksek değer var). Bu nedenle, örnek makaledeki gibi '
     'parametrik olmayan testler kullanıldı. Sonuçlar Ek Tablo 1\'dedir.'),
    ('Adım 2 – Tanımlayıcı istatistikler',
     'Her değişken için ortalama ± standart sapma, en küçük–en büyük değer (makaledeki gibi) ve ayrıca medyan (çeyrekler arası aralık) verildi. '
     'Çarpık verilerde ortalama, birkaç aşırı değerden çok etkilendiği için medyan daha güvenilir bir özettir; bu yüzden ikisi birlikte sunuldu.'),
    ('Adım 3 – Dört grubun karşılaştırılması (Kruskal-Wallis)',
     'Dört grubun aynı dağılımdan gelip gelmediği Kruskal-Wallis testiyle sınandı. Fark büyüklüğü ε² (epsilon-kare) ile verildi: yaklaşık 0,01 küçük, '
     '0,08 orta, 0,26 ve üzeri büyük etki olarak yorumlanır. Bu çalışmada klinik ve biyokimyasal parametrelerde ε² değerleri ' + num(EPS_MIN, 2) + ' ile ' + num(EPS_MAX, 2) + ' arasındaydı; yani gruplar arası farklar çoğunlukla büyüktü.'),
    ('Adım 4 – Hangi gruplar farklı? (Dunn testi + Bonferroni)',
     'Kruskal-Wallis yalnızca "en az bir grup farklı" der. Hangi grupların farklı olduğunu bulmak için altı ikili karşılaştırma Dunn testiyle yapıldı. Çok sayıda '
     'test yapıldığında yanlışlıkla "anlamlı" sonuç bulma riski arttığı için p değerleri 6 ile çarpıldı (Bonferroni düzeltmesi). Tablolarda a–f harfleri '
     'anlamlı çıkan ikilileri gösterir; tüm düzeltilmiş p değerleri Ek Tablo 2\'dedir. Sonuçlar ayrıca bağımsız bir yazılım kütüphanesiyle '
     '(scikit-posthocs) kontrol edildi ve birebir aynı bulundu.'),
    ('Adım 5 – Kategorik değişkenler',
     'Cinsiyet ki-kare testiyle karşılaştırıldı. Örnek bölgesi tablosunda bazı hücreler çok küçük olduğundan ki-kare yerine Fisher-Freeman-Halton '
     'kesin testi kullanıldı. İmplant özellikleri (Grup 1 – Grup 3) Fisher kesin testi ile, fonksiyon süresi ve implant sayısı Mann-Whitney U testi ile karşılaştırıldı.'),
    ('Adım 6 – Korelasyonlar (Spearman)',
     'Biyobelirteçlerin klinik parametrelerle ve birbirleriyle ilişkisi, makaledeki gibi Spearman korelasyonuyla incelendi. Çok sayıda (119) korelasyon test '
     'edildiği için Benjamini-Hochberg (FDR) düzeltmesi uygulandı; tablolardaki yıldızlar düzeltme sonrası anlamlılığı gösterir. Önemli uyarı: Tüm örneklemde '
     '(n = 88) hasta ve sağlıklı bireyler bir arada olduğundan korelasyonların çoğu "hasta gruplarda hem klinik değerler hem biyobelirteçler yüksek" olmasından '
     'kaynaklanır. Bu nedenle analizler implant ve diş alt gruplarında (Ek Tablo 3a-b) ve en önemlisi her grubun kendi içinde (n = 22, Ek Tablo 4) tekrarlandı. Grup içinde de görülen ilişkiler, biyobelirteç ile klinik bulgu arasındaki gerçek ilişkiyi daha iyi yansıtır; grup içi analizde örneklem küçük olduğundan anlamlı ilişki sayısı doğal olarak azdır.'),
    ('Adım 7 – ROC analizi (ek analiz)',
     'Her biyobelirtecin hastayı sağlıklıdan ne kadar iyi ayırdığı ROC eğrisi ile incelendi. AUC 0,5 şans düzeyini, 1,0 kusursuz ayrımı gösterir (0,7–0,8 kabul '
     'edilebilir, 0,8–0,9 iyi, > 0,9 mükemmel). En iyi eşik değer duyarlılık + özgüllük toplamını en yüksek yapan değer (Youden indeksi) olarak seçildi. OPG gibi hastalıkta '
     'azalan belirteçlerde "eşik değerin altı = hastalık" kabul edildi (tabloda "≤" ile gösterildi). AUC = 1 olan durumlarda iki grup hiç çakışmadığı için güven aralığı '
     'hesaplanamaz; bu tabloda dipnotla belirtildi.'),
    ('Adım 8 – Post-hoc güç analizi (ek analiz)',
     'Makaledeki gibi, hastalık ve sağlık grupları arasındaki farkı yakalama gücü hesaplandı. Veriler çarpık olduğundan klasik formüller yerine benzetim '
     f"kullanıldı: gerçek verilerden {R['guc_nsim']} kez 22'şer kişilik yeni örneklemler çekilip Mann-Whitney testi uygulandı ve anlamlı çıkma oranı hesaplandı. "
     '%80 ve üzeri güç yeterli kabul edilir.'),
]
for h, txt in steps:
    doc.add_heading(h, level=2); para(doc, txt)

doc.add_heading('5. Örnek makaleye göre farklar ve eklemeler', level=1)
for t_ in ['Makaledeki temel yöntem (Kruskal-Wallis + Dunn, Spearman, post-hoc güç) aynen uygulandı.',
           'Eklenenler: normallik/varyans testleri, medyan (çeyrekler arası aralık), etki büyüklüğü (ε²), Dunn testinde Bonferroni düzeltmesi, '
           'korelasyonlarda FDR düzeltmesi, alt grup korelasyonları, ROC analizi, implant özelliklerinin karşılaştırılması.',
           'Makalede ikili farklar yalnızca seçilmiş karşılaştırmalar için verilmişti; burada altı ikili karşılaştırmanın tamamı raporlandı.',
           'Makaledeki "Dental implant / Doğal diş" tablo düzeni korundu.']:
    bullet(doc, t_)

doc.add_heading('6. Sizin kontrol etmeniz gereken noktalar', level=1)
for t_ in ['**3-NT konsantrasyonu:** Düzeltmenin doğru olduğunu (ve ham verinizdeki hatanın kaynağını) teyit ediniz.',
           '**"TOTAL SD" değişkeni:** Excel\'de "SD" ve "TOTAL SD" olarak iki sütun vardır. Tablolarda "SD" ve "Total SD" olarak bırakıldı. '
           '"Total SD"nin tüm ağız ortalama sondalama derinliği mi, yoksa başka bir ölçüm mü olduğunu yöntem bölümünde tanımlayınız.',
           '**Bağımsızlık varsayımı:** Analiz her satırın farklı bir kişi olduğunu varsayar. Aynı hasta hem implant hem diş grubuna örnek verdiyse '
           '(ör. Grup 1 ve Grup 2) bu durum yöntemde belirtilmelidir.',
           '**Örnek bölgesi farkı:** İmplant grupları ağırlıklı olarak molar, klinik sağlık grubu ağırlıklı olarak premolar bölgeden örneklendi. Bu durum, özellikle '
           'sağlıklı implant ve diş grupları arasındaki farkları etkileyebilir; tartışma bölümünde kısıtlılık olarak belirtilmesi önerilir. Diş fırçalama sıklığı ve diş '
           'sayısı da gruplar arasında farklıydı.',
           '**Yazılım cümlesi:** Yöntemde analizlerin Python (SciPy, statsmodels) ile yapıldığı yazıldı. SPSS ile yeniden yapmak isterseniz aynı testler '
           '(Kruskal-Wallis, Bonferroni düzeltmeli ikili karşılaştırma, Spearman, ROC) aynı ya da çok yakın sonuçları verecektir (ROC güven aralıkları yöntem farkı nedeniyle küçük farklılık gösterebilir); yalnızca güç analizi cümlesini buna göre uyarlayınız.',
           '**Bölüm numarası:** Yöntem başlığı "2.X" olarak bırakıldı; makalenizdeki numaraya göre düzenleyiniz.']:
    bullet(doc, t_)

doc.add_heading('7. Yorumlarken dikkat', level=1)
for t_ in ['Post-hoc güç, gözlenen sonuçtan hesaplandığı için anlamlı çıkan farklarda doğal olarak yüksek çıkar. Asıl bilgi değeri, anlamlı çıkmayan '
           'karşılaştırmalarda (ör. DOS/PİOS OPG implant karşılaştırması, IL-1β diş karşılaştırması) "örneklem büyüklüğü yetersiz olabilir" yorumuna destek olmasıdır.',
           'ROC eşik değerleri aynı veriden belirlendiği için iyimser olabilir; klinik kullanım için bağımsız bir örneklemde doğrulanmalıdır.',
           'Tasarım kesitseldir; neden-sonuç ilişkisi kurulamaz.']:
    bullet(doc, t_)

doc.add_heading('8. Dosyalar', level=1)
for t_ in ['**Makale_Istatistik_Bolumu.docx:** Makaleye girecek yöntem ve bulgular metni, Tablo 1–10, Ek Tablo 1–4 ve Şekil 1–5.',
           '**Analiz_Aciklama_Raporu.docx:** Bu dosya.',
           '**analiz.py / rapor.py:** Analizi ve raporları yeniden üreten programlar (python3 analiz.py veri.xlsx cikti; python3 rapor.py cikti).',
           '**cikti/sonuclar.json:** Tüm ham sonuçlar (her test istatistiği ve p değeri). **cikti/sekiller/:** Şekillerin yüksek çözünürlüklü PNG dosyaları.']:
    bullet(doc, t_)
doc.save(os.path.join(out, 'Analiz_Aciklama_Raporu.docx'))
print('Raporlar yazıldı.')
