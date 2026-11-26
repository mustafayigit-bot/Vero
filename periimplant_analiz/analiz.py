"""Periimplantitis / periodontitis / periimplant sağlık / klinik sağlık – 4 grup istatistiksel analiz.

Kullanım:  python3 analiz.py veri.xlsx cikti_klasoru

Tüm sonuçlar cikti_klasoru/sonuclar.json içine, şekiller cikti_klasoru/sekiller/ içine yazılır.
Rapor metinleri (rapor.py) sayıları yalnızca bu JSON'dan okur; elle kopyalama yapılmaz.
"""
import sys, os, json, warnings
import numpy as np, pandas as pd
from scipy import stats
from statsmodels.stats.multitest import multipletests
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.colors import LinearSegmentedColormap

warnings.filterwarnings('ignore', category=RuntimeWarning)
src, out = sys.argv[1], sys.argv[2]
FIG = os.path.join(out, 'sekiller'); os.makedirs(FIG, exist_ok=True)
SEED = 20261126
rng = np.random.default_rng(SEED)

# ------------------------------------------------------------------ 1. VERİ OKUMA / TEMİZLEME
raw = pd.read_excel(src, sheet_name='Sayfa1', header=0, dtype=object)
raw.columns = [str(c).strip() for c in raw.columns]

def to_num(v):
    if v is None or (isinstance(v, float) and np.isnan(v)): return np.nan
    if isinstance(v, (int, float, np.integer, np.floating)): return float(v)
    s = str(v).strip()
    if s == '' or s.lower() == 'nan': return np.nan
    assert not ('.' in s and ',' in s), f'Belirsiz ondalık biçimi: {s!r}'
    return float(s.replace(',', '.'))

d = raw.apply(lambda col: col.map(to_num))
COLS = {
    'GRUP': 'grup', 'YAŞ': 'yas', 'CİNSİYET ERKEK 1 KADIN 2': 'cinsiyet',
    'PÜ (PERİOTRON ÜNİTESİ)': 'pu', 'uL DÖNÜŞTÜRÜLMÜŞ DEĞER HACMİ': 'hacim',
    'ÖRNEK ALINAN BÖLGE KESİCİ:1 KANİN:2 PREMOLAR:3 MOLAR 4': 'bolge',
    'DİŞ FIRÇALAMA SIKLIĞI GÜNDE': 'fircalama', 'PI': 'pi', 'SD': 'sd', 'TOTAL SD': 'tsd', 'GI': 'gi',
    'KAS': 'kas', 'SONDALAMADA KANAMA %': 'sk', 'AĞIZDAKİ DİŞ SAYISI': 'dis_sayisi',
    'PERİODONTİTİS ÖYKÜSÜ VAR 1 YOK 2': 'perio_oyku', 'BRUKSİZM VAR 1 YOK 2': 'bruksizm',
    'SÜPÜRASYON VAR 1 YOK 2': 'supurasyon', 'PERİSİMANTİTİS VAR 1 YOK 2': 'perisimantitis',
    '3D KONUM DOĞRU 1 YANLIŞ 2': 'konum3d', 'KERATİNİZE DİŞETİ MİKTARI 2MMDEN AZ 1 ÇOK 2': 'keratinize',
    'VESTİBÜL DERİNLİK SIĞ 1 NORMAL 2': 'vestibul', 'PROTEZ ÖZELLİKLERİ SİMANTE 1 VİDALI 2': 'protez',
    'FONKSİYON SÜRESİ YIL': 'fonksiyon_yil', 'KANTİLEVER VAR 1 YOK 2': 'kantilever',
    'ÇIKIŞ PROFİLİ %15-30 :1  30DAN FAZLA :2': 'cikis_profili', 'AGIZDAKİ İMPLANT SAYISI': 'implant_sayisi',
    'RANKL result DOS/PİOS TOTAL MİKTAR pg/site': 'rankl_t', 'RANKL KONSANTRASYON pg/µl': 'rankl_c',
    'RANKL TÜKÜRÜK TOTAL MİKTAR pg/ml': 'rankl_s', 'OPG result DOS/PİOS TOTAL MİKTAR ng/site': 'opg_t',
    'OPG KONSANTRASYON ng/µl': 'opg_c', 'OPG TÜKÜRÜK TOTAL MİKTAR ng/ml': 'opg_s',
    'RANKL ( pg/µl)/OPG (ng/µl)': 'oran_excel', 'IL1B result DOS/PİOS TOTAL MİKTAR pg/site': 'il1b_t',
    'IL1B KONSANTRASYON pg/µl': 'il1b_c', 'IL1B TÜKÜRÜK TOTAL MİKTAR pg/ml': 'il1b_s',
    'NQO1 result DOS/PİOS TOTAL MİKTAR ng/site': 'nqo1_t', 'NQO1 KONSANTRASYON ng/µl': 'nqo1_c',
    'NQO1 TÜKÜRÜK TOTAL MİKTAR ng/ml': 'nqo1_s', '3NT result DOS/PİOS TOTAL MİKTAR ng/site': 'nt3_t',
    '3NT KONSANTRASYON ng/µl': 'nt3_c_excel', '3NT TÜKÜRÜK TOTAL MİKTAR ng/ml': 'nt3_s',
}
missing = set(COLS) - set(d.columns)
assert not missing, f'Beklenen sütun bulunamadı: {missing}'
d = d[list(COLS)].rename(columns=COLS)
d = d[d.grup.notna()].reset_index(drop=True)
d['satir'] = np.arange(len(d)) + 2          # Excel satır numarası
R = {'n_toplam': int(len(d)), 'n_grup': {int(k): int(v) for k, v in d.grup.value_counts().sort_index().items()}}

# ------------------------------------------------------------------ 2. VERİ KONTROLLERİ
kontrol = {}
for m in ['rankl', 'opg', 'il1b', 'nqo1']:
    r = (d[f'{m}_t'] / d.hacim) / d[f'{m}_c']
    kontrol[m] = {'oran_min': float(r.min()), 'oran_max': float(r.max()), 'uyumsuz_satir': d.satir[(r - 1).abs() > 0.02].tolist()}
    assert not kontrol[m]['uyumsuz_satir'], m
# 3-NT: Excel'deki konsantrasyon total/hacim ile uyuşmuyor mu?
r3 = (d.nt3_t / d.hacim) / d.nt3_c_excel
bad3 = d.satir[(r3 - 1).abs() > 0.02].tolist()
# hipotez: Grup 1'in i. hastası Grup 3'ün i. hastasının hacmiyle hesaplanmış (ve tersi)
i1, i3 = d.index[d.grup == 1], d.index[d.grup == 3]
vsw = d.hacim.copy(); vsw[i1] = d.hacim[i3].values; vsw[i3] = d.hacim[i1].values
rsw = (d.nt3_t / vsw) / d.nt3_c_excel
kontrol['nt3'] = {'uyumsuz_satir_sayisi': len(bad3), 'uyumsuz_gruplar': sorted(d.grup[(r3 - 1).abs() > 0.02].unique().astype(int).tolist()),
                  'hacim_takasi_hipotezi_min': float(rsw.min()), 'hacim_takasi_hipotezi_max': float(rsw.max()),
                  'ornek': d.loc[i1[:3], ['satir', 'hacim', 'nt3_t', 'nt3_c_excel']].assign(
                      kullanilan_hacim=vsw[i1[:3]].values, dogru_kons=(d.nt3_t / d.hacim)[i1[:3]].round(2).values).to_dict('records')}
assert abs(rsw.max() - 1) < 0.01 and abs(rsw.min() - 1) < 0.01
d['nt3_c'] = d.nt3_t / d.hacim           # DÜZELTİLMİŞ 3-NT konsantrasyonu
d['oran_c'] = d.rankl_c / (d.opg_c * 1000)  # RANKL/OPG (pg/pg) – Excel'deki 4 basamaklı değerin hassas hali
ro = d.oran_c / d.oran_excel
kontrol['oran'] = {'min': float(ro.min()), 'max': float(ro.max()),
                   'max_mutlak_fark': float((d.oran_c - d.oran_excel).abs().max())}
d['oran_s'] = d.rankl_s / (d.opg_s * 1000)  # tükürük RANKL/OPG (hesaplandı)
kontrol['eksik_hucre'] = {c: int(d[c].isna().sum()) for c in d.columns if d[c].isna().any()}
kontrol['tekrarlanan_satir'] = int(d.drop(columns='satir').duplicated().sum())
kontrol['pu_hacim_spearman'] = float(stats.spearmanr(d.pu, d.hacim)[0])
# aralık kontrolleri
kontrol['aralik'] = {
    'yas': [float(d.yas.min()), float(d.yas.max())], 'cinsiyet_degerleri': sorted(d.cinsiyet.unique().tolist()),
    'bolge_degerleri': sorted(d.bolge.unique().tolist()), 'sk_aralik': [float(d.sk.min()), float(d.sk.max())],
    'negatif_biyobelirtec': int((d[[c for c in d.columns if c.endswith(('_t', '_c', '_s'))]] < 0).sum().sum())}
# kit alt ölçüm sınırına yakın tekrar eden değerler (RANKL)
tekr = {}
for c in ['rankl_t', 'rankl_s', 'nt3_t', 'il1b_t']:
    vc = d[c].round(2).value_counts(); tekr[c] = {str(k): int(v) for k, v in vc[vc > 2].items()}
kontrol['tekrar_eden_degerler'] = tekr
R['kontrol'] = kontrol

# ------------------------------------------------------------------ 3. TANIMLAR
GORDER = [1, 3, 2, 4]
GNAME = {1: 'Periimplantitis', 2: 'Periodontitis', 3: 'Periimplant sağlık', 4: 'Klinik sağlık'}
GCOL = {1: '#257de0', 3: '#f47230', 2: '#00b894', 4: '#f2a600'}
GEDGE = {1: '#1757ac', 3: '#b8501a', 2: '#007a62', 4: '#a06e00'}
PAIRS = [(1, 3, 'a'), (2, 4, 'b'), (1, 2, 'c'), (3, 4, 'd'), (1, 4, 'e'), (2, 3, 'f')]
MARK = ['rankl', 'opg', 'il1b', 'nqo1', 'nt3']
MNAME = {'rankl': 'RANKL', 'opg': 'OPG', 'il1b': 'IL-1β', 'nqo1': 'NQO1', 'nt3': '3-NT', 'oran': 'RANKL/OPG'}
UNIT = {'rankl_t': 'pg/site', 'opg_t': 'ng/site', 'il1b_t': 'pg/site', 'nqo1_t': 'ng/site', 'nt3_t': 'ng/site',
        'rankl_c': 'pg/µl', 'opg_c': 'ng/µl', 'il1b_c': 'pg/µl', 'nqo1_c': 'ng/µl', 'nt3_c': 'ng/µl', 'oran_c': '',
        'rankl_s': 'pg/ml', 'opg_s': 'ng/ml', 'il1b_s': 'pg/ml', 'nqo1_s': 'ng/ml', 'nt3_s': 'ng/ml', 'oran_s': ''}
SETS = {'t': [f'{m}_t' for m in MARK], 'c': [f'{m}_c' for m in MARK] + ['oran_c'], 's': [f'{m}_s' for m in MARK] + ['oran_s']}
def lab(v):
    m = v.rsplit('_', 1)[0]; u = UNIT.get(v, '')
    return f'{MNAME[m]} ({u})' if u else MNAME[m]
CLIN = ['hacim', 'pi', 'sd', 'tsd', 'gi', 'kas', 'sk']
CLAB = {'hacim': 'DOS/PİOS hacmi (µl)', 'pi': 'PI', 'sd': 'SD (mm)', 'tsd': 'Total SD (mm)', 'gi': 'GI',
        'kas': 'KAS (mm)', 'sk': 'SK (%)', 'yas': 'Yaş (yıl)', 'fircalama': 'Diş fırçalama (günde)',
        'dis_sayisi': 'Ağızdaki diş sayısı', 'pu': 'Periotron birimi'}
R['tanim'] = {'grup_sira': GORDER, 'grup_ad': {str(k): v for k, v in GNAME.items()},
              'ikililer': [[a, b, l] for a, b, l in PAIRS], 'etiket': {v: lab(v) for s in SETS.values() for v in s}, 'klinik_etiket': CLAB}

# ------------------------------------------------------------------ 4. YARDIMCI FONKSİYONLAR
def desc(x):
    x = np.asarray(x, float); x = x[~np.isnan(x)]
    q1, med, q3 = np.quantile(x, [.25, .5, .75], method='weibull')  # SPSS "weighted average" tanımı
    return {'n': int(len(x)), 'ort': float(x.mean()), 'ss': float(x.std(ddof=1)), 'min': float(x.min()), 'max': float(x.max()),
            'medyan': float(med), 'q1': float(q1), 'q3': float(q3)}

def dunn(vals, labels):
    """Dunn testi (bağ düzeltmeli), Bonferroni (6 karşılaştırma)."""
    N = len(vals); rk = stats.rankdata(vals)
    _, cnt = np.unique(vals, return_counts=True)
    tie = (cnt ** 3 - cnt).sum() / (12 * (N - 1))
    res = {}
    for a, b, l in PAIRS:
        ra, rb = rk[labels == a], rk[labels == b]
        se = np.sqrt((N * (N + 1) / 12 - tie) * (1 / len(ra) + 1 / len(rb)))
        z = (ra.mean() - rb.mean()) / se
        p = 2 * stats.norm.sf(abs(z))
        res[l] = {'g1': a, 'g2': b, 'z': float(z), 'p_ham': float(p), 'p_bonf': float(min(1, p * len(PAIRS))),
                  'r': float(abs(z) / np.sqrt(len(ra) + len(rb)))}
    return res

def compare(var, df=d):
    vals = df[var].values.astype(float); g = df.grup.values
    groups = [vals[g == k] for k in GORDER]
    H, p = stats.kruskal(*groups)
    N = len(vals)
    sw = {int(k): float(stats.shapiro(vals[g == k])[1]) if np.ptp(vals[g == k]) > 0 else None for k in GORDER}
    lev = stats.levene(*groups, center='median')[1]
    return {'var': var, 'desc': {int(k): desc(vals[g == k]) for k in GORDER}, 'toplam': desc(vals),
            'H': float(H), 'df': 3, 'p': float(p), 'eps2': float(H / (N - 1)),
            'shapiro_p': sw, 'levene_p': float(lev), 'dunn': dunn(vals, g)}

def ffh_mc(tab, nsim=100000):
    """Fisher-Freeman-Halton kesin testi (Monte Carlo). tab: satır=kategori, sütun=grup."""
    tab = np.asarray(tab, int)
    rows = np.repeat(np.arange(tab.shape[0]), tab.sum(1))
    cols = np.repeat(np.arange(tab.shape[1]), tab.sum(0))
    from scipy.special import gammaln
    def logp(t): return -gammaln(t + 1).sum()
    obs = logp(tab); cnt = 0
    for _ in range(nsim):
        t = np.zeros_like(tab); np.add.at(t, (rows, rng.permutation(cols)), 1)
        cnt += logp(t) <= obs + 1e-9
    return float((cnt + 1) / (nsim + 1))

def categorical(var, groups, levels, df=d):
    sub = df[df.grup.isin(groups)]
    tab = np.array([[int(((sub.grup == k) & (sub[var] == lv)).sum()) for k in groups] for lv in levels])
    chi2, p_chi, dof, exp = stats.chi2_contingency(tab, correction=False)
    out = {'tablo': tab.tolist(), 'seviye': levels, 'gruplar': groups, 'chi2': float(chi2), 'df': int(dof),
           'p_chi2': float(p_chi), 'min_beklenen': float(exp.min()), 'beklenen_5_alti_oran': float((exp < 5).mean())}
    if tab.shape == (2, 2):
        out['p_fisher'] = float(stats.fisher_exact(tab)[1]); out['test'] = 'Fisher kesin'
        out['p'] = out['p_fisher']
    elif (exp < 5).mean() > 0.2 or exp.min() < 1:
        out['p_ffh'] = ffh_mc(tab); out['test'] = 'Fisher-Freeman-Halton (Monte Carlo)'; out['p'] = out['p_ffh']
    else:
        out['test'] = 'Pearson ki-kare'; out['p'] = out['p_chi2']
    n = tab.sum(); out['cramer_v'] = float(np.sqrt(chi2 / (n * (min(tab.shape) - 1))))
    return out

# ------------------------------------------------------------------ 5. DEMOGRAFİ ve KLİNİK
R['demografi'] = {
    'yas': compare('yas'), 'fircalama': compare('fircalama'), 'dis_sayisi': compare('dis_sayisi'),
    'cinsiyet': categorical('cinsiyet', GORDER, [1.0, 2.0]),
    'bolge': categorical('bolge', GORDER, [1.0, 2.0, 3.0, 4.0]),
}
R['klinik'] = {v: compare(v) for v in ['pu'] + CLIN}

# ------------------------------------------------------------------ 6. BİYOBELİRTEÇLER
R['biyo'] = {v: compare(v) for s in SETS.values() for v in s}
# 3-NT konsantrasyonu – Excel'deki hatalı değerlerle yapılsaydı (yalnızca karşılaştırma için)
R['nt3_excel_duyarlilik'] = compare('nt3_c_excel')

# ------------------------------------------------------------------ 7. İMPLANT ÖZELLİKLERİ (Grup 1 vs 3)
IMPL_BIN = {'perio_oyku': ('Periodontitis öyküsü', 1, 'Var'), 'bruksizm': ('Bruksizm', 1, 'Var'),
            'supurasyon': ('Süpürasyon', 1, 'Var'), 'perisimantitis': ('Perisimantitis', 1, 'Var'),
            'konum3d': ('3B implant konumu', 2, 'Yanlış'), 'keratinize': ('Keratinize mukoza', 1, '< 2 mm'),
            'vestibul': ('Vestibül derinliği', 1, 'Sığ'), 'protez': ('Protez tutuculuğu', 1, 'Simante'),
            'kantilever': ('Kantilever', 1, 'Var'), 'cikis_profili': ('Çıkış profili', 2, '> %30')}
imp = {}
for v, (ad, lv, lvad) in IMPL_BIN.items():
    c = categorical(v, [1, 3], [1.0, 2.0])
    i = c['seviye'].index(float(lv))
    c.update({'ad': ad, 'gosterilen': lvad, 'n1': c['tablo'][i][0], 'n3': c['tablo'][i][1]})
    imp[v] = c
for v, ad in [('fonksiyon_yil', 'Fonksiyon süresi (yıl)'), ('implant_sayisi', 'Ağızdaki implant sayısı')]:
    a, b = d.loc[d.grup == 1, v].values, d.loc[d.grup == 3, v].values
    U, p = stats.mannwhitneyu(a, b, alternative='two-sided')
    imp[v] = {'ad': ad, 'desc1': desc(a), 'desc3': desc(b), 'U': float(U), 'p': float(p), 'test': 'Mann-Whitney U',
              'r': float(abs(stats.norm.isf(p / 2)) / np.sqrt(len(a) + len(b)))}
R['implant'] = imp

# ------------------------------------------------------------------ 8. SPEARMAN KORELASYONLARI
def corr_block(xs, ys, df):
    res = []
    for x in xs:
        for y in ys:
            if x == y: continue
            rho, p = stats.spearmanr(df[x], df[y])
            res.append({'x': x, 'y': y, 'rho': float(rho), 'p': float(p), 'n': int(len(df))})
    if res:
        q = multipletests([r['p'] for r in res], method='fdr_bh')[1]
        for r, qq in zip(res, q): r['q_fdr'] = float(qq)
    return res
ALLB = SETS['t'] + SETS['c'] + SETS['s']
alt = {'tum': d, 'implant': d[d.grup.isin([1, 3])], 'dis': d[d.grup.isin([2, 4])]}
for _g in [1, 2, 3, 4]: alt[f'g{_g}'] = d[d.grup == _g]
R['korelasyon'] = {}
for k, df in alt.items():
    R['korelasyon'][k] = {
        'biyo_klinik': corr_block(ALLB, CLIN, df),
        'biyo_biyo_t': [r for r in corr_block(SETS['t'], SETS['t'], df) if SETS['t'].index(r['x']) < SETS['t'].index(r['y'])],
        'biyo_biyo_s': [r for r in corr_block(SETS['s'][:5], SETS['s'][:5], df) if SETS['s'].index(r['x']) < SETS['s'].index(r['y'])],
        'dos_tukuruk': [dict(zip(['x', 'y', 'rho', 'p', 'n'], [f'{m}_t', f'{m}_s', *map(float, stats.spearmanr(df[f'{m}_t'], df[f'{m}_s'])), len(df)]))
                        for m in MARK] + [dict(zip(['x', 'y', 'rho', 'p', 'n'], ['oran_c', 'oran_s', *map(float, stats.spearmanr(df['oran_c'], df['oran_s'])), len(df)]))],
    }
# biyo-biyo bloklarında FDR yeniden hesaplandı (filtre sonrası)
for k in R['korelasyon']:
    for blk in ['biyo_biyo_t', 'biyo_biyo_s', 'dos_tukuruk']:
        L = R['korelasyon'][k][blk]; q = multipletests([r['p'] for r in L], method='fdr_bh')[1]
        for r, qq in zip(L, q): r['q_fdr'] = float(qq)

# ------------------------------------------------------------------ 9. ROC ANALİZİ
def roc(x_dis, x_hlt):
    """Hastalık = pozitif. Yön: hastalık medyanı >= sağlık medyanı ise yüksek değer pozitif."""
    yuksek = np.median(x_dis) >= np.median(x_hlt)
    a, b = (x_dis, x_hlt) if yuksek else (-x_dis, -x_hlt)
    m, n = len(a), len(b)
    psi = (a[:, None] > b[None, :]) + 0.5 * (a[:, None] == b[None, :])
    auc = psi.mean(); V10 = psi.mean(1); V01 = psi.mean(0)
    se = np.sqrt(V10.var(ddof=1) / m + V01.var(ddof=1) / n)       # DeLong
    p = stats.mannwhitneyu(x_dis, x_hlt, alternative='two-sided')[1]
    # Youden: aday eşikler = sıralı benzersiz değerlerin orta noktaları
    u = np.unique(np.r_[a, b]); cuts = np.r_[u[0] - 1, (u[:-1] + u[1:]) / 2, u[-1] + 1]
    best = None; curve = []
    for c in cuts:
        se_ = (a >= c).mean(); sp_ = (b < c).mean(); curve.append((1 - sp_, se_))
        if best is None or se_ + sp_ - 1 > best[0] + 1e-12: best = (se_ + sp_ - 1, c, se_, sp_)
    curve = sorted(set(curve))
    cut = best[1] if yuksek else -best[1]
    return {'auc': float(auc), 'se': float(se), 'ci_alt': float(max(0, auc - 1.96 * se)), 'ci_ust': float(min(1, auc + 1.96 * se)),
            'p': float(p), 'yon': '≥' if yuksek else '≤', 'esik': float(cut), 'duyarlilik': float(best[2]),
            'ozgulluk': float(best[3]), 'youden': float(best[0]), 'egri': curve}
R['roc'] = {}
for kar, (gd, gh) in {'implant': (1, 3), 'dis': (2, 4)}.items():
    R['roc'][kar] = {v: roc(d.loc[d.grup == gd, v].values.astype(float), d.loc[d.grup == gh, v].values.astype(float)) for v in ALLB}

# ------------------------------------------------------------------ 10. POST-HOC GÜÇ (bootstrap benzetimi)
NSIM = 5000
def power(a, b, alphas=(0.05, 0.05 / 6)):
    hits = np.zeros(len(alphas))
    for _ in range(NSIM):
        x = rng.choice(a, len(a), replace=True); y = rng.choice(b, len(b), replace=True)
        if np.ptp(np.r_[x, y]) == 0: continue
        p = stats.mannwhitneyu(x, y, alternative='two-sided')[1]
        hits += np.array([p < al for al in alphas])
    return (hits / NSIM).tolist()
R['guc'] = {}
for kar, (gd, gh) in {'implant': (1, 3), 'dis': (2, 4)}.items():
    R['guc'][kar] = {}
    for v in ALLB:
        pw = power(d.loc[d.grup == gd, v].values.astype(float), d.loc[d.grup == gh, v].values.astype(float))
        R['guc'][kar][v] = {'guc_005': pw[0], 'guc_bonf': pw[1]}
R['guc_nsim'] = NSIM

# ------------------------------------------------------------------ 11. ŞEKİLLER
plt.rcParams.update({'font.family': 'DejaVu Sans', 'font.size': 9, 'axes.spines.top': False, 'axes.spines.right': False,
                     'axes.edgecolor': '#8a8a8a', 'axes.labelcolor': '#333333', 'xtick.color': '#555555', 'ytick.color': '#555555',
                     'axes.titlesize': 10, 'axes.titleweight': 'bold', 'savefig.dpi': 250, 'savefig.bbox': 'tight'})
SHORT = {1: 'Periimplantitis', 3: 'Periimplant\nsağlık', 2: 'Periodontitis', 4: 'Klinik\nsağlık'}

def sig_bars(ax, res, ylog):
    """Anlamlı (Bonferroni p<0.05) ikili farkları köprü ile göster."""
    xs = {k: i for i, k in enumerate(GORDER)}
    sig = [(r['g1'], r['g2'], r['p_bonf']) for r in res['dunn'].values() if r['p_bonf'] < 0.05]
    sig.sort(key=lambda t: abs(xs[t[0]] - xs[t[1]]))
    lo, hi = ax.get_ylim(); step = (np.log10(hi) - np.log10(lo)) * 0.075 if ylog else (hi - lo) * 0.075
    top = np.log10(hi) if ylog else hi
    for j, (a, b, p) in enumerate(sig):
        y = top + step * (j + 0.4); yy = 10 ** y if ylog else y; yt = 10 ** (y + step * 0.2) if ylog else y + step * 0.2
        x1, x2 = sorted([xs[a], xs[b]])
        ax.plot([x1, x1, x2, x2], [yy * (0.97 if ylog else 1), yy, yy, yy * (0.97 if ylog else 1)], color='#555555', lw=0.8)
        star = '***' if p < 0.001 else '**' if p < 0.01 else '*'
        ax.text((x1 + x2) / 2, yy, star, ha='center', va='bottom', fontsize=8, color='#333333')
    if sig:
        newtop = top + step * (len(sig) + 0.6)
        ax.set_ylim(lo, 10 ** newtop if ylog else newtop)

def boxgrid(vars_, fname, title):
    n = len(vars_); ncol = 3; nrow = int(np.ceil(n / ncol))
    fig, axs = plt.subplots(nrow, ncol, figsize=(10, 3.4 * nrow))
    for ax, v in zip(axs.flat, vars_):
        data = [d.loc[d.grup == k, v].values for k in GORDER]
        bp = ax.boxplot(data, positions=range(4), widths=0.55, patch_artist=True, showfliers=False,
                        medianprops={'color': '#222222', 'lw': 1.6}, whiskerprops={'color': '#777777', 'lw': 1},
                        capprops={'color': '#777777', 'lw': 1}, boxprops={'lw': 1})
        for patch, k in zip(bp['boxes'], GORDER):
            patch.set_facecolor(GCOL[k]); patch.set_alpha(0.35); patch.set_edgecolor(GEDGE[k])
        for i, (k, x) in enumerate(zip(GORDER, data)):
            ax.scatter(i + rng.uniform(-0.17, 0.17, len(x)), x, s=11, color=GCOL[k], edgecolor=GEDGE[k], lw=0.5, zorder=3)
        ylog = np.nanmin(d[v]) > 0 and np.nanmax(d[v]) / np.nanmin(d[v]) > 30
        if ylog: ax.set_yscale('log')
        ax.set_xticks(range(4)); ax.set_xticklabels([SHORT[k] for k in GORDER], fontsize=7.5)
        ax.grid(axis='y', color='#e6e6e6', lw=0.6); ax.set_axisbelow(True)
        p = R['biyo'][v]['p']
        ax.set_title(lab(v) + ('  [log ölçek]' if ylog else '') +
                     f"\nKruskal-Wallis p {'< 0,001' if p < 0.001 else '= ' + f'{p:.3f}'.replace('.', ',')}", fontsize=9)
        sig_bars(ax, R['biyo'][v], ylog)
    for ax in list(axs.flat)[n:]: ax.axis('off')
    fig.suptitle(title, fontsize=11, fontweight='bold', y=1.0)
    fig.text(0.5, -0.01, 'Kutu: medyan ve çeyrekler arası aralık; noktalar: bireysel değerler. '
             'Köprüler: Bonferroni düzeltmeli Dunn testinde anlamlı farklar (* p<0,05; ** p<0,01; *** p<0,001).',
             ha='center', fontsize=7.5, color='#444444')
    fig.tight_layout(); fig.savefig(os.path.join(FIG, fname)); plt.close(fig)

boxgrid(SETS['t'], 'sekil1_dos_total.png', 'DOS/PİOS total biyobelirteç miktarları')
boxgrid(SETS['c'], 'sekil2_dos_konsantrasyon.png', 'DOS/PİOS biyobelirteç konsantrasyonları')
boxgrid(SETS['s'], 'sekil3_tukuruk.png', 'Tükürük biyobelirteç düzeyleri')

# ROC şekli
MCOL = ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#6a4ce2']
fig, axs = plt.subplots(3, 2, figsize=(9, 12.5))
for r_, (sk, sn) in enumerate([('t', 'DOS/PİOS total miktar'), ('c', 'DOS/PİOS konsantrasyon'), ('s', 'Tükürük')]):
    for c_, (kar, kn) in enumerate([('implant', 'Periimplantitis vs periimplant sağlık'), ('dis', 'Periodontitis vs klinik sağlık')]):
        ax = axs[r_, c_]; ax.plot([0, 1], [0, 1], color='#bbbbbb', lw=0.8, ls='--')
        for j, v in enumerate(SETS[sk]):
            rr = R['roc'][kar][v]; e = np.array(rr['egri'])
            nm = MNAME[v.rsplit('_', 1)[0]] + (' (↓)' if rr['yon'] == '≤' else '')
            ax.plot(e[:, 0], e[:, 1], color=MCOL[j], lw=1.8, drawstyle='steps-post' if False else 'default',
                    label=f"{nm}: AUC {rr['auc']:.2f}".replace('.', ','))
        ax.set_xlim(-0.02, 1.02); ax.set_ylim(-0.02, 1.02); ax.set_aspect('equal')
        ax.set_xlabel('1 − Özgüllük'); ax.set_ylabel('Duyarlılık'); ax.grid(color='#eeeeee', lw=0.6)
        ax.set_title(f'{sn}\n{kn}', fontsize=9); ax.legend(fontsize=7, loc='lower right', frameon=False)
fig.text(0.5, -0.012, '(↓): düşük değer hastalık lehine (eğri ters yönde hesaplandı).', ha='center', fontsize=7.5, color='#444444')
fig.tight_layout(); fig.savefig(os.path.join(FIG, 'sekil4_roc.png')); plt.close(fig)

# Korelasyon ısı haritası (tüm örneklem, biyobelirteç × klinik)
div = LinearSegmentedColormap.from_list('div', ['#1757ac', '#84b9f3', '#efefef', '#f39a9a', '#c22a2b'])
rows = SETS['t'] + SETS['s']
M = np.array([[next(r['rho'] for r in R['korelasyon']['tum']['biyo_klinik'] if r['x'] == x and r['y'] == y) for y in CLIN] for x in rows])
P = np.array([[next(r['q_fdr'] for r in R['korelasyon']['tum']['biyo_klinik'] if r['x'] == x and r['y'] == y) for y in CLIN] for x in rows])
fig, ax = plt.subplots(figsize=(7.6, 7.2))
im = ax.imshow(M, cmap=div, vmin=-1, vmax=1)
for i in range(M.shape[0]):
    for j in range(M.shape[1]):
        ax.text(j, i, f"{M[i, j]:.2f}".replace('.', ',') + ('*' if P[i, j] < 0.05 else ''), ha='center', va='center', fontsize=7,
                color='white' if abs(M[i, j]) > 0.6 else '#222222')
ax.set_xticks(range(len(CLIN))); ax.set_xticklabels([CLAB[c].replace(' (', '\n(') for c in CLIN], fontsize=7.5)
ax.set_yticks(range(len(rows))); ax.set_yticklabels([('DOS ' if v.endswith('_t') else 'Tükürük ') + lab(v) for v in rows], fontsize=7.5)
ax.axhline(len(SETS['t']) - 0.5, color='white', lw=3)
for s in ax.spines.values(): s.set_visible(False)
cb = fig.colorbar(im, ax=ax, shrink=0.7); cb.set_label('Spearman rho')
ax.set_title('Biyobelirteçler ile klinik parametreler arasındaki Spearman korelasyonları (n = 88)', fontsize=9)
fig.text(0.5, -0.03, '* Benjamini-Hochberg FDR düzeltmesi sonrası q < 0,05', ha='center', fontsize=7.5, color='#444444')
fig.tight_layout(); fig.savefig(os.path.join(FIG, 'sekil5_korelasyon.png')); plt.close(fig)

with open(os.path.join(out, 'sonuclar.json'), 'w', encoding='utf-8') as f:
    json.dump(R, f, ensure_ascii=False, indent=1, default=float)
print('Tamam:', R['n_toplam'], R['n_grup'])
