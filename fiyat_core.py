# -*- coding: utf-8 -*-
"""
Teklif Hazırla - çekirdek işlemler
(Excel okuma, çok sayfa/marka desteği, sütun tanıma, fiyat hesaplama,
 Excel / PDF / Word-şablon çıktısı)
Arayüzden bağımsızdır; fiyat_listesi.pyw bu modülü kullanır.
"""
import copy
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

# ----------------------------------------------------------------------------
# Sabitler
# ----------------------------------------------------------------------------
PRICE_KEYS = ["pesin", "bayi", "dt", "ihale"]
PRICE_LABELS = {
    "pesin": "Peşin",
    "bayi": "Bayi",
    "dt": "Doğrudan Temin",
    "ihale": "İhale",
}
FIELD_KEYS = ["kod", "ubb", "ad"] + PRICE_KEYS
FIELD_LABELS = {
    "kod": "Ürün Kodu",
    "ubb": "UBB / Barkod",
    "ad": "Ürün Adı",
    **PRICE_LABELS,
}

CONFIG_PATH = Path(os.environ.get("APPDATA") or Path.home()) / "FiyatListesi_ayarlar.json"


# ----------------------------------------------------------------------------
# Metin / sayı yardımcıları
# ----------------------------------------------------------------------------
def tr_lower(s) -> str:
    return str(s).replace("I", "ı").replace("İ", "i").lower()


def tr_upper(s) -> str:
    return str(s).replace("i", "İ").replace("ı", "I").upper()


_TR_ASCII = str.maketrans("çğıöşüâîû", "cgiosuaiu")


def norm_header(s) -> str:
    """Başlık eşleştirmesi için: küçük harf, Türkçe karaktersiz, sadece harf/rakam."""
    if s is None:
        return ""
    s = tr_lower(s).translate(_TR_ASCII)
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def fold(s) -> str:
    """Arama için: küçük harf + Türkçe karaktersiz ('Çocuk' -> 'cocuk')."""
    return tr_lower(s).translate(_TR_ASCII)


def cell_text(v) -> str:
    """Hücre değerini ekranda/çıktıda gösterilecek metne çevirir."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "Evet" if v else "Hayır"
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return ("%.6f" % v).rstrip("0").rstrip(".").replace(".", ",")
    if isinstance(v, (datetime, date)):
        return v.strftime("%d.%m.%Y")
    return str(v).strip()


def norm_key(v) -> str:
    """Kod / barkod aramalarında kullanılan normalize anahtar."""
    s = re.sub(r"\s+", "", cell_text(v))
    return fold(s)      # I/ı/İ/i farkı önemsiz: "is-101" = "IS-101"


def parse_number(v):
    """'1.234,56 TL', '1234.56', 1234.56 gibi değerleri float'a çevirir. Olmazsa None."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if not s:
        return None
    s = re.sub(r"[^\d,.\-]", "", s)  # TL, ₺, boşluk vb. at
    if not s or not re.search(r"\d", s):
        return None
    neg = s.startswith("-")
    s = s.replace("-", "")
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):      # 1.234,56
            s = s.replace(".", "").replace(",", ".")
        else:                                 # 1,234.56
            s = s.replace(",", "")
    elif "," in s:
        if re.fullmatch(r"\d{1,3}(,\d{3}){2,}", s):   # 1,234,567
            s = s.replace(",", "")
        else:                                         # 12,5
            s = s.replace(",", ".")
    elif "." in s:
        if re.fullmatch(r"\d{1,3}(\.\d{3})+", s):     # 1.234 / 1.234.567
            s = s.replace(".", "")
    try:
        x = float(s)
    except ValueError:
        return None
    return -x if neg else x


def fmt_money(x, suffix="") -> str:
    """1234.5 -> '1.234,50'"""
    if x is None:
        return ""
    s = "{:,.2f}".format(x)
    s = s.replace(",", "X").replace(".", ",").replace("X", ".")
    return s + suffix


def parse_qty(v):
    """Adet: sadece tam sayı (1, 2, 3, 100, 1.000). Küsuratlı veya geçersizse None."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return int(v) if float(v).is_integer() and v > 0 else None
    s = str(v).strip().replace(" ", "")
    if re.fullmatch(r"\d+", s) or re.fullmatch(r"\d{1,3}(\.\d{3})+", s):
        n = int(s.replace(".", ""))
        return n if n > 0 else None
    return None


def fmt_qty(q) -> str:
    if q is None:
        return ""
    if float(q).is_integer():
        return str(int(q))
    return ("%.3f" % q).rstrip("0").rstrip(".").replace(".", ",")


def col_letter(i: int) -> str:
    """0 -> A, 25 -> Z, 26 -> AA"""
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


# ----------------------------------------------------------------------------
# Para birimi
# ----------------------------------------------------------------------------
CURRENCIES = ["TL", "USD", "EUR"]
CURRENCY_NAMES = {"TL": "TL", "USD": "Dolar ($)", "EUR": "Euro (€)"}
CURRENCY_SYMBOLS = {"TL": "TL", "USD": "$", "EUR": "€"}


def sym(cur):
    """Ekranda / belgede gösterilecek para birimi işareti: TL, $, €"""
    return CURRENCY_SYMBOLS.get(cur, cur)


def guess_currency(texts):
    """Metinlerden ($, USD, dolar, €, EUR, euro, TL, ₺) para birimini tahmin eder."""
    texts = [str(t) for t in texts if t not in (None, "")]
    for t in texts:
        h = " " + re.sub(r"[^a-z0-9$€₺]+", " ", fold(t)) + " "
        if "$" in t or " usd " in h or "dolar" in h or "dollar" in h:
            return "USD"
        if "€" in t or " eur " in h or "euro" in h or "avro" in h:
            return "EUR"
    for t in texts:
        h = " " + re.sub(r"[^a-z0-9₺]+", " ", fold(t)) + " "
        if "₺" in t or " tl " in h or " try " in h or "turk lirasi" in h:
            return "TL"
    return None


def format_currency(fmt):
    """Excel sayı biçiminden ('[$$-409]#,##0.00', '#,##0.00 [$€-1]', '#,##0 "TL"') para birimi."""
    if not fmt or fmt == "General":
        return None
    f = re.sub(r"\[\$-[0-9A-Fa-f]+\]", "", fmt)                # yerel ayar kodları
    tokens = re.findall(r"\[\$([^\]\-]+)", f) + re.findall(r'"([^"]+)"', f)
    rest = re.sub(r'\[[^\]]*\]|"[^"]*"', "", f)
    for sym in ("$", "€", "₺"):
        if sym in rest:
            tokens.append(sym)
    return guess_currency(tokens)


@dataclass
class Money:
    """Gösterim para birimi ve kurlar. to_tl=True ise her şey TL'ye çevrilir."""
    to_tl: bool = False
    rates: dict = field(default_factory=lambda: {"TL": 1.0})   # 1 birim = x TL

    def display_cur(self, cur):
        return "TL" if self.to_tl else cur

    def convert(self, amount, frm, to):
        if amount is None:
            return None
        if frm == to:
            return amount
        a, b = self.rates.get(frm), self.rates.get(to)
        if not a or not b:
            return None
        return amount * a / b


def fetch_tcmb(timeout=12):
    """TCMB günlük kurları: {'tarih': '01.12.2026', 'rates': {'USD': {'doviz_satis': ..}, 'EUR': {...}}}"""
    import urllib.request
    req = urllib.request.Request("https://www.tcmb.gov.tr/kurlar/today.xml",
                                 headers={"User-Agent": "Mozilla/5.0 FiyatListesi"})
    import ag
    with ag.urlopen(req, timeout=timeout) as r:
        data = r.read()
    return parse_tcmb(data)


def parse_tcmb(data):
    import xml.etree.ElementTree as ET
    root = ET.fromstring(data)
    out = {"tarih": root.get("Tarih", ""), "bulten": root.get("Bulten_No", ""), "rates": {}}
    for c in root.iter("Currency"):
        code = c.get("Kod") or c.get("CurrencyCode")
        if code not in ("USD", "EUR"):
            continue
        try:
            unit = float((c.findtext("Unit") or "1").strip() or 1)
        except ValueError:
            unit = 1.0
        d = {}
        for tag, key in (("ForexBuying", "doviz_alis"), ("ForexSelling", "doviz_satis"),
                         ("BanknoteBuying", "efektif_alis"), ("BanknoteSelling", "efektif_satis")):
            t = (c.findtext(tag) or "").strip()
            if t:
                d[key] = float(t) / unit
        out["rates"][code] = d
    if not out["rates"]:
        raise ValueError("TCMB kur bilgisi okunamadı.")
    return out


RATE_TYPES = [("doviz_satis", "Döviz Satış"), ("doviz_alis", "Döviz Alış"),
              ("efektif_satis", "Efektif Satış"), ("efektif_alis", "Efektif Alış")]


def fmt_rate(x):
    return ("{:,.4f}".format(x)).replace(",", "X").replace(".", ",").replace("X", ".") if x else ""


# ----------------------------------------------------------------------------
# Sütun tanıma
# ----------------------------------------------------------------------------
def _is_ubb(h):
    t = h.split()
    return "ubb" in t or "barkod" in h or "barcode" in h or "gtin" in t or "ean" in t


def _is_kod(h):
    if _is_ubb(h):
        return False
    t = h.split()
    return ("kod" in h or "code" in t or "sku" in t or "stok no" in h
            or "urun no" in h or "malzeme no" in h or "ref" in t or "referans" in t)


def _is_pesin(h):
    return "pesin" in h or "nakit" in h


def _is_bayi(h):
    return "bayi" in h or "bayii" in h


def _is_dt(h):
    t = h.split()
    return "dogrudan" in h or "dt" in t or h.replace(" ", "") == "dt" or "22d" in h.replace(" ", "")


def _is_ihale(h):
    return "ihale" in h


_AD_PRIORITY = [
    lambda h: "urun adi" in h or "malzeme adi" in h or "urun ismi" in h,
    lambda h: "aciklama" in h or "tanim" in h or "tanimi" in h,
    lambda h: h.split()[:1] == ["adi"] or h in ("ad", "isim", "name", "urun", "malzeme", "cins", "cinsi"),
    lambda h: "adi" in h.split() or "urun" in h.split() or "malzeme" in h.split(),
]


def guess_mapping(headers):
    """Başlık listesinden alan -> sütun indeksi tahmini yapar."""
    norm = [norm_header(h) for h in headers]
    used = set()
    mapping = {k: None for k in FIELD_KEYS}

    def pick(key, test):
        for i, h in enumerate(norm):
            if i in used or not h:
                continue
            if test(h):
                mapping[key] = i
                used.add(i)
                return True
        return False

    pick("ubb", _is_ubb)
    pick("kod", _is_kod)
    pick("pesin", _is_pesin)
    pick("bayi", _is_bayi)
    pick("dt", _is_dt)
    pick("ihale", _is_ihale)
    for test in _AD_PRIORITY:
        if pick("ad", test):
            break
    return mapping


def _header_score(row):
    score = 0
    texts = 0
    for v in row:
        if isinstance(v, str) and v.strip():
            texts += 1
            h = norm_header(v)
            if any(f(h) for f in (_is_ubb, _is_kod, _is_pesin, _is_bayi, _is_dt, _is_ihale)):
                score += 3
            elif any(f(h) for f in _AD_PRIORITY):
                score += 2
    return score, texts


def detect_header_row(rows, scan=25):
    """Başlık satırının indeksini (0 tabanlı) bulur."""
    best_i, best = 0, (-1, -1)
    for i, row in enumerate(rows[:scan]):
        sc = _header_score(row)
        if sc > best:
            best_i, best = i, sc
    if best[0] <= 0:
        for i, row in enumerate(rows[:scan]):
            if _header_score(row)[1] >= 2:
                return i
        return 0
    return best_i


def mapping_from_names(headers, names):
    """Kaydedilmiş başlık adlarından sütun indekslerini bulur."""
    out = {}
    normed = [norm_header(h) for h in headers]
    for k in FIELD_KEYS:
        n = names.get(k) if names else None
        if n is None:
            out[k] = None
            continue
        nn = norm_header(n)
        out[k] = normed.index(nn) if nn in normed else None
    return out


# ----------------------------------------------------------------------------
# Excel okuma
# ----------------------------------------------------------------------------
def _trim(r):
    r = list(r)
    while r and (r[-1] is None or (isinstance(r[-1], str) and not r[-1].strip())):
        r.pop()
    return r


def read_all_sheets(path):
    """[(sayfa_adı, satırlar, ilk_satırların_sayı_biçimleri)] döndürür. Gizli sayfalar atlanır."""
    ext = Path(path).suffix.lower()
    if ext == ".xls":
        raise ValueError(
            "Eski .xls biçimi desteklenmiyor.\n"
            "Dosyayı Excel'de açıp 'Farklı Kaydet > Excel Çalışma Kitabı (.xlsx)' "
            "olarak kaydedin ve o dosyayı seçin.")
    if ext == ".csv":
        import csv
        with open(path, "r", encoding="utf-8-sig", newline="") as f:
            sample = f.read(4096)
            f.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=";,\t")
            except csv.Error:
                class dialect(csv.excel):
                    delimiter = ";"
            rows = [_trim(r) for r in csv.reader(f, dialect)]
        return [("CSV", rows, [])]
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = []
    try:
        for ws in wb.worksheets:
            if getattr(ws, "sheet_state", "visible") != "visible":
                continue
            rows, fmts = [], []
            for n, row in enumerate(ws.iter_rows()):
                rows.append(_trim([c.value for c in row]))
                if n < 80:
                    fmts.append([getattr(c, "number_format", None) for c in row])
            while rows and not rows[-1]:
                rows.pop()
            out.append((ws.title, rows, fmts))
    finally:
        wb.close()
    return out


@dataclass
class SheetData:
    name: str
    header_row: int            # 0 tabanlı
    headers: list
    mapping: dict              # alan -> sütun indeksi / None
    manual: bool = False       # kullanıcı elle ayarladı mı
    rows: list = field(default_factory=list, repr=False)
    fmts: list = field(default_factory=list, repr=False)
    currency_guess: str = None
    _norm_idx: dict = field(default=None, repr=False)

    def usable(self):
        has_id = self.mapping.get("kod") is not None or self.mapping.get("ubb") is not None
        has_price = any(self.mapping.get(k) is not None for k in PRICE_KEYS)
        return has_id and has_price

    def col_by_norm(self, norm):
        if self._norm_idx is None:
            self._norm_idx = {}
            for i, h in enumerate(self.headers):
                n = norm_header(h)
                if n and n not in self._norm_idx:
                    self._norm_idx[n] = i
        return self._norm_idx.get(norm)

    def label(self, i):
        h = cell_text(self.headers[i]) if i < len(self.headers) else ""
        return h if h else "Sütun " + col_letter(i)


@dataclass(eq=False)
class Product:
    sheet: str
    values: list


def detect_sheet_currency(name, rows, fmts, header_row, headers, mapping):
    pcols = [mapping.get(k) for k in PRICE_KEYS if mapping.get(k) is not None]
    # 1) fiyat başlıkları: "Peşin ($)", "Bayi USD" ...
    g = guess_currency([headers[i] for i in pcols if i < len(headers)])
    if g:
        return g
    # 2) fiyat hücrelerinin Excel biçimi
    votes = {}
    for r in fmts[header_row + 1:]:
        for i in pcols:
            if i < len(r):
                c = format_currency(r[i])
                if c:
                    votes[c] = votes.get(c, 0) + 1
    if votes:
        return max(votes, key=votes.get)
    # 3) başlığın üstündeki satırlar / tüm başlıklar / sayfa adı
    texts = [v for r in rows[:header_row] for v in r if isinstance(v, str)]
    texts += [h for h in headers if isinstance(h, str)]
    g = guess_currency(texts + [name])
    if g:
        return g
    # 4) metin olarak yazılmış fiyatlar: "120 $"
    for r in rows[header_row + 1:header_row + 40]:
        for i in pcols:
            if i < len(r) and isinstance(r[i], str):
                g = guess_currency([r[i]])
                if g:
                    return g
    return None


def build_sheet(name, rows, header_row=None, mapping=None, manual=False, fmts=None):
    if header_row is None or header_row >= len(rows):
        header_row = detect_header_row(rows) if rows else 0
    headers = list(rows[header_row]) if rows else []
    width = max((len(r) for r in rows[header_row:]), default=0)
    headers += [None] * (width - len(headers))
    if mapping is None:
        mapping = guess_mapping(headers)
    else:
        mapping = {k: mapping.get(k) for k in FIELD_KEYS}
        for k, v in mapping.items():
            if v is not None and v >= len(headers):
                mapping[k] = None
    fmts = fmts or []
    cur = detect_sheet_currency(name, rows, fmts, header_row, headers, mapping) if rows else None
    return SheetData(name=name, header_row=header_row, headers=headers,
                     mapping=mapping, manual=manual, rows=rows, fmts=fmts, currency_guess=cur)


class Catalog:
    """Bir Excel dosyasındaki tüm (kullanılabilir) sayfalardaki ürünler."""

    def __init__(self, path, sheets, enabled=None):
        self.path = str(path)
        self.all_sheets = sheets                       # SheetData listesi (tüm sayfalar)
        self.sheets = {s.name: s for s in sheets if s.usable()}
        self.order = [s.name for s in sheets if s.usable()]
        self.skipped = [s.name for s in sheets if not s.usable()]
        en = set(enabled) & set(self.order) if enabled else set()
        self.enabled = en or set(self.order)
        self.products = []
        for s in sheets:
            if not s.usable():
                continue
            width = len(s.headers)
            for r in s.rows[s.header_row + 1:]:
                r = list(r) + [None] * (width - len(r))
                p = Product(s.name, r)
                if self.text(p, "kod") or self.text(p, "ubb"):
                    self.products.append(p)
        self.build_index()

    # -- değer okuma -------------------------------------------------------
    def raw(self, prod, key):
        sd = self.sheets.get(prod.sheet)
        if sd is None:
            return None
        if key == "marka":
            return prod.sheet
        if key.startswith("col:"):
            i = sd.col_by_norm(key[4:])
        else:
            i = sd.mapping.get(key)
        if i is None or i >= len(prod.values):
            return None
        return prod.values[i]

    def text(self, prod, key):
        return cell_text(self.raw(prod, key))

    def price(self, prod, source):
        return parse_number(self.raw(prod, source))

    def sheet_currency(self, name):
        sd = self.sheets.get(name)
        return (getattr(self, "cur_override", {}).get(name)
                or (sd.currency_guess if sd else None) or "TL")

    def currency(self, prod):
        return self.sheet_currency(prod.sheet)

    def multi(self):
        return len(self.order) > 1

    def extra_columns(self):
        """Eşleştirilmemiş ve başlığı olan sütunlar: [(key, etiket)] (tüm sayfaların birleşimi)."""
        out, seen = [], set()
        for name in self.order:
            sd = self.sheets[name]
            mapped = {i for i in sd.mapping.values() if i is not None}
            for i, h in enumerate(sd.headers):
                n = norm_header(h)
                if i in mapped or not n or n in seen:
                    continue
                seen.add(n)
                out.append(("col:" + n, sd.label(i)))
        return out

    def available_sources(self):
        names = [n for n in self.order if n in self.enabled] or self.order
        return [k for k in PRICE_KEYS
                if any(self.sheets[n].mapping.get(k) is not None for n in names)]

    # -- arama -------------------------------------------------------------
    def build_index(self):
        self.by_kod, self.by_ubb = {}, {}
        for idx, p in enumerate(self.products):
            k = norm_key(self.raw(p, "kod"))
            if k:
                self.by_kod.setdefault(k, []).append(idx)
            u = norm_key(self.raw(p, "ubb"))
            if u:
                # barkodun başındaki sıfırlar bir tarafta kaybolmuş olabilir
                for key in {u, u.lstrip("0")}:
                    if key:
                        self.by_ubb.setdefault(key, []).append(idx)

    def find_all(self, query):
        """Kod veya UBB ile birebir eşleşen (seçili markalardaki) ürünler."""
        q = norm_key(query)
        if not q:
            return []
        out = []
        for key in (q, q.lstrip("0")):
            if not key:
                continue
            for d in (self.by_kod, self.by_ubb):
                for i in d.get(key, []):
                    if i not in out and self.products[i].sheet in self.enabled:
                        out.append(i)
            if out:
                break
        return out

    def find(self, query, prefer_sheet=None):
        res = self.find_all(query)
        if not res:
            return None
        if prefer_sheet:
            for i in res:
                if self.products[i].sheet == prefer_sheet:
                    return i
        return res[0]

    def find_any_sheet(self, kod, ubb, sheet):
        """Liste yeniden yüklenirken: önce aynı sayfada, sonra her yerde ara (marka filtresi yok)."""
        for q in (kod, ubb):
            k = norm_key(q)
            if not k:
                continue
            for d in (self.by_kod, self.by_ubb):
                cands = d.get(k, []) or d.get(k.lstrip("0"), [])
                for i in cands:
                    if self.products[i].sheet == sheet:
                        return i
                if cands:
                    return cands[0]
        return None

    def search(self, query, limit=300):
        """Kod, UBB veya ürün adında geçen (tüm kelimeleri içeren) ürünler."""
        words = fold(query).split()
        if not words:
            return []
        out = []
        for idx, p in enumerate(self.products):
            if p.sheet not in self.enabled:
                continue
            hay = fold(" ".join(self.text(p, k) for k in ("kod", "ubb", "ad")))
            if all(w in hay for w in words):
                out.append(idx)
                if len(out) >= limit:
                    break
        return out

    def products_in_enabled(self):
        return [i for i, p in enumerate(self.products) if p.sheet in self.enabled]


def load_catalog(path, overrides=None, enabled=None, currencies=None):
    """
    overrides: {sayfa_adı: {"header_row": int|None, "mapping": {alan: indeks}|None,
                            "mapping_names": {alan: başlık}|None}}
    """
    overrides = overrides or {}
    sheets = []
    for name, rows, fmts in read_all_sheets(path):
        if not rows:
            continue
        ov = overrides.get(name) or {}
        if ov.get("exclude"):
            sheets.append(build_sheet(name, rows, mapping={}, manual=True, fmts=fmts))
            continue
        hr = ov.get("header_row")
        sd = build_sheet(name, rows, header_row=hr, mapping=ov.get("mapping"),
                         manual=bool(ov.get("mapping") or ov.get("mapping_names")), fmts=fmts)
        if ov.get("mapping") is None and ov.get("mapping_names"):
            m = mapping_from_names(sd.headers, ov["mapping_names"])
            if m.get("kod") is not None or m.get("ubb") is not None:
                sd = build_sheet(name, rows, header_row=sd.header_row, mapping=m, manual=True, fmts=fmts)
        sheets.append(sd)
    if not sheets:
        raise ValueError("Dosyada veri bulunan sayfa yok.")
    cat = Catalog(path, sheets, enabled=enabled)
    cat.cur_override = {k: v for k, v in (currencies or {}).items() if v in CURRENCIES}
    return cat


def mapping_names(sd):
    return {k: (cell_text(sd.headers[i]) if i is not None else None) for k, i in sd.mapping.items()}


# ----------------------------------------------------------------------------
# Liste satırları ve hesap
# ----------------------------------------------------------------------------
@dataclass
class Line:
    prod: Product
    qty: float = 1.0
    manual_price: float = None   # elle girilen birim fiyat (varsa)
    manual_cur: str = None       # elle girilen fiyatın para birimi
    kod_override: str = None     # bu kalemde belgede görünecek farklı ürün kodu (varsa)


def line_text(cat, line, key):
    """Kalemin bir bilgisini döndürür (elle değiştirilmiş ürün kodu dahil)."""
    if key == "kod" and line.kod_override:
        return line.kod_override
    return cat.text(line.prod, key)


def line_currency(cat, line, money=None):
    """Satırın gösterileceği para birimi (TL'ye çevir açıksa TL)."""
    cur = cat.currency(line.prod)
    return money.display_cur(cur) if money else cur


def unit_price(cat, line, source, discount=0.0, money=None):
    """İskonto uygulanmış, (gerekirse TL'ye çevrilmiş), 2 haneye yuvarlanmış birim fiyat.
    Fiyat veya kur yoksa None."""
    cur = cat.currency(line.prod)
    disp = money.display_cur(cur) if money else cur
    if line.manual_price is not None:
        mcur = line.manual_cur or cur
        if mcur == disp:
            return round(line.manual_price, 2)
        v = money.convert(line.manual_price, mcur, disp) if money else None
        return round(v, 2) if v is not None else None
    p = cat.price(line.prod, source)
    if p is None:
        return None
    if discount:
        p = p * (1 - discount / 100.0)
    if disp != cur:
        p = money.convert(p, cur, disp)
        if p is None:
            return None
    return round(p, 2)


def line_total(cat, line, source, discount=0.0, money=None):
    u = unit_price(cat, line, source, discount, money)
    if u is None:
        return None
    return round(u * line.qty, 2)


def totals(cat, lines, source, discount=0.0, kdv_rate=None, money=None):
    """Para birimi başına toplamlar: [{'cur','ara','kdv','genel'}] (ilk görünme sırasıyla)."""
    sums = {}
    for l in lines:
        cur = line_currency(cat, l, money)
        sums.setdefault(cur, 0.0)
        sums[cur] += line_total(cat, l, source, discount, money) or 0.0
    out = []
    for cur, ara in sums.items():
        ara = round(ara, 2)
        kdv = round(ara * kdv_rate / 100.0, 2) if kdv_rate else 0.0
        out.append({"cur": cur, "ara": ara, "kdv": kdv, "genel": round(ara + kdv, 2)})
    return out or [{"cur": "TL", "ara": 0.0, "kdv": 0.0, "genel": 0.0}]


def used_foreign(cat, lines):
    """Listede TL dışı para birimli ürün var mı? -> {'USD','EUR'}"""
    return {cat.currency(l.prod) for l in lines} - {"TL"}


# Belge sütunları
BASE_COLUMNS = [
    ("sira", "Sıra No"),
    ("kod", "Ürün Kodu"),
    ("ubb", "UBB / Barkod"),
    ("ad", "Ürün Adı"),
    ("marka", "Marka"),
]
TAIL_COLUMNS = [
    ("adet", "Adet"),
    ("birim_fiyat", "Birim Fiyat"),
    ("tutar", "Tutar"),
]
DOCX_LABELS = {
    "sira": "S.NO", "kod": "ÜRÜN KODU", "ubb": "UBB", "ad": "ÜRÜN ADI", "marka": "MARKA",
    "adet": "ADET", "birim_fiyat": "BİRİM FİYAT", "tutar": "TOPLAM FİYAT",
}


def all_columns(cat):
    cols = list(BASE_COLUMNS)
    if cat is not None:
        cols += cat.extra_columns()
    cols += TAIL_COLUMNS
    return cols


def build_table(cat, lines, source, discount, columns, money=None):
    """columns: [(key,label)] -> (headers, rows, curs)
    rows hücreleri ham değer (sayı/metin/None), curs her satırın para birimi."""
    headers = [lbl for _, lbl in columns]
    rows, curs = [], []
    for n, l in enumerate(lines, 1):
        r = []
        for key, _ in columns:
            if key == "sira":
                r.append(n)
            elif key == "adet":
                r.append(l.qty)
            elif key == "birim_fiyat":
                r.append(unit_price(cat, l, source, discount, money))
            elif key == "tutar":
                r.append(line_total(cat, l, source, discount, money))
            else:
                r.append(line_text(cat, l, key))
        rows.append(r)
        curs.append(line_currency(cat, l, money))
    return headers, rows, curs


# ----------------------------------------------------------------------------
# Dışa aktarma - ortak
# ----------------------------------------------------------------------------
@dataclass
class DocInfo:
    firma: str = ""
    baslik: str = "FİYAT TEKLİFİ"
    musteri: str = ""
    notlar: str = ""
    tarih: str = ""               # gg.aa.yyyy
    show_totals: bool = True
    kdv_rate: float = None        # None -> KDV satırı yok
    money: Money = None           # TL'ye çevirme / kurlar

    def note_list(self):
        return [s.strip() for s in re.split(r"[;\n]", self.notlar or "") if s.strip()]

    def date_str(self):
        return self.tarih or date.today().strftime("%d.%m.%Y")


def _wants_totals(doc, keys, lines):
    return bool(doc.show_totals and lines and "tutar" in keys)


def _total_rows(doc, tots, upper=False):
    """[(etiket, tutar, para_birimi)]"""
    rows = []
    multi = len(tots) > 1
    for t in tots:
        sfx = (" (%s)" % sym(t["cur"])) if multi else ""
        if doc.kdv_rate:
            rows.append(("Ara Toplam" + sfx, t["ara"], t["cur"]))
            rows.append(("KDV %%%s%s" % (fmt_qty(doc.kdv_rate), sfx), t["kdv"], t["cur"]))
            rows.append(("Genel Toplam" + sfx, t["genel"], t["cur"]))
        else:
            rows.append(("Genel Toplam" + sfx, t["ara"], t["cur"]))
    if upper:
        rows = [(tr_upper(a), b, c) for a, b, c in rows]
    return rows


# ----------------------------------------------------------------------------
# Excel (formülsüz, sadece değerler)
# ----------------------------------------------------------------------------
def export_xlsx(path, cat, lines, source, discount, columns, doc):
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    headers, rows, curs = build_table(cat, lines, source, discount, columns, doc.money if doc else None)
    keys = [k for k, _ in columns]
    ncol = max(len(headers), 2)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Fiyat Listesi"
    def money_fmt(cur):
        return '#,##0.00 "%s"' % sym(cur)
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    r = 1
    if doc.firma:
        ws.cell(r, 1, doc.firma).font = Font(bold=True, size=13)
        r += 1
    c = ws.cell(r, 1, doc.baslik)
    c.font = Font(bold=True, size=15)
    c.alignment = Alignment(horizontal="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
    r += 1
    if doc.musteri:
        ws.cell(r, 1, "Sayın: " + doc.musteri).font = Font(size=11)
    t = ws.cell(r, ncol, "Tarih: " + doc.date_str())
    t.alignment = Alignment(horizontal="right")
    r += 1
    for n in doc.note_list():
        ws.cell(r, 1, "• " + n).font = Font(italic=True, size=10)
        r += 1
    r += 1

    head_row = r
    fill = PatternFill("solid", fgColor="DDE6F0")
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    r += 1
    for row, cur in zip(rows, curs):
        for j, v in enumerate(row, 1):
            key = keys[j - 1]
            c = ws.cell(r, j, v)          # her zaman düz değer, formül yok
            c.border = border
            if key in ("birim_fiyat", "tutar"):
                if v is None:
                    c.value = "-"
                    c.alignment = Alignment(horizontal="center")
                else:
                    c.number_format = money_fmt(cur)
            elif key == "adet":
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="center")
            elif key == "sira":
                c.alignment = Alignment(horizontal="center")
            elif key in ("kod", "ubb"):
                c.number_format = "@"
                c.alignment = Alignment(vertical="top")
            else:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1

    if _wants_totals(doc, keys, lines):
        tot = totals(cat, lines, source, discount, doc.kdv_rate, doc.money)
        val_col = len(headers)
        lbl_col = max(1, val_col - 1)
        for lbl, val, cur in _total_rows(doc, tot):
            a = ws.cell(r, lbl_col, lbl)
            a.font = Font(bold=True)
            a.alignment = Alignment(horizontal="right")
            a.border = border
            b = ws.cell(r, val_col, val)
            b.font = Font(bold=True)
            b.number_format = money_fmt(cur)
            b.border = border
            r += 1

    widths = {"sira": 7, "kod": 16, "ubb": 18, "ad": 45, "marka": 12, "adet": 9,
              "birim_fiyat": 15, "tutar": 16}
    for j, key in enumerate(keys, 1):
        w = widths.get(key)
        if w is None:
            longest = max([len(str(headers[j - 1]))] + [len(str(rr[j - 1] or "")) for rr in rows])
            w = min(max(10, longest + 2), 30)
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(head_row + 1, 1)
    ws.print_title_rows = "%d:%d" % (head_row, head_row)
    ws.page_setup.orientation = "landscape" if len(keys) > 7 else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(path)


# ----------------------------------------------------------------------------
# PDF (şablonsuz, düz)
# ----------------------------------------------------------------------------
def _register_pdf_fonts():
    """Türkçe karakterleri destekleyen bir TTF yazı tipi bulup kaydeder."""
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    windir = os.environ.get("WINDIR", r"C:\Windows")
    candidates = [
        (os.path.join(windir, "Fonts", "arial.ttf"), os.path.join(windir, "Fonts", "arialbd.ttf")),
        (os.path.join(windir, "Fonts", "calibri.ttf"), os.path.join(windir, "Fonts", "calibrib.ttf")),
        (os.path.join(windir, "Fonts", "tahoma.ttf"), os.path.join(windir, "Fonts", "tahomabd.ttf")),
        ("/Library/Fonts/Arial.ttf", "/Library/Fonts/Arial Bold.ttf"),
        ("/System/Library/Fonts/Supplemental/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        ("/usr/share/fonts/TTF/DejaVuSans.ttf", "/usr/share/fonts/TTF/DejaVuSans-Bold.ttf"),
    ]
    for reg, bold in candidates:
        if os.path.exists(reg):
            try:
                pdfmetrics.registerFont(TTFont("TRFont", reg))
                pdfmetrics.registerFont(TTFont("TRFont-Bold", bold if os.path.exists(bold) else reg))
                return "TRFont", "TRFont-Bold"
            except Exception:
                continue
    return "Helvetica", "Helvetica-Bold"


def export_pdf(path, cat, lines, source, discount, columns, doc):
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    font, bold = _register_pdf_fonts()
    headers, rows, curs = build_table(cat, lines, source, discount, columns, doc.money if doc else None)
    keys = [k for k, _ in columns]
    land = len(keys) > 7
    pagesize = landscape(A4) if land else A4
    margin = 12 * mm
    avail = pagesize[0] - 2 * margin

    st_cell = ParagraphStyle("c", fontName=font, fontSize=8.5, leading=10.5, alignment=TA_LEFT)
    st_cell_c = ParagraphStyle("cc", parent=st_cell, alignment=TA_CENTER)
    st_cell_r = ParagraphStyle("cr", parent=st_cell, alignment=TA_RIGHT)
    st_head = ParagraphStyle("h", fontName=bold, fontSize=8.5, leading=10.5, alignment=TA_CENTER)
    st_title = ParagraphStyle("t", fontName=bold, fontSize=15, leading=19, alignment=TA_CENTER)
    st_firm = ParagraphStyle("f", fontName=bold, fontSize=12, leading=15)
    st_info = ParagraphStyle("i", fontName=font, fontSize=9.5, leading=12)
    st_info_r = ParagraphStyle("ir", parent=st_info, alignment=TA_RIGHT)
    st_note = ParagraphStyle("n", fontName=font, fontSize=9, leading=11.5, textColor=colors.HexColor("#333333"))

    def esc(s):
        return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))

    data = [[Paragraph(esc(h), st_head) for h in headers]]
    for row, rcur in zip(rows, curs):
        out = []
        cur = " " + sym(rcur)
        for key, v in zip(keys, row):
            if key in ("birim_fiyat", "tutar"):
                out.append(Paragraph(fmt_money(v, cur) if v is not None else "-", st_cell_r))
            elif key == "adet":
                out.append(Paragraph(fmt_qty(v), st_cell_c))
            elif key == "sira":
                out.append(Paragraph(str(v), st_cell_c))
            else:
                out.append(Paragraph(esc(v), st_cell))
        data.append(out)

    base_w = {"sira": 11 * mm, "kod": 24 * mm, "ubb": 34 * mm, "marka": 20 * mm, "adet": 17 * mm,
              "birim_fiyat": 26 * mm, "tutar": 28 * mm}
    widths = [base_w.get(k, 24 * mm) if k != "ad" else None for k in keys]
    fixed = sum(w for w in widths if w)
    if "ad" in keys:
        rest = max(avail - fixed, 45 * mm)
        widths = [w if w else rest for w in widths]
    total_w = sum(widths)
    if total_w > avail:
        widths = [w * avail / total_w for w in widths]

    table = Table(data, colWidths=widths, repeatRows=1)
    table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#8a8a8a")),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#DDE6F0")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7F9FB")]),
    ]))

    story = []
    if doc.firma:
        story.append(Paragraph(esc(doc.firma), st_firm))
        story.append(Spacer(1, 3 * mm))
    story.append(Paragraph(esc(doc.baslik), st_title))
    story.append(Spacer(1, 4 * mm))
    info = Table([[Paragraph(("Sayın: <b>%s</b>" % esc(doc.musteri)) if doc.musteri else "", st_info),
                   Paragraph("Tarih: " + esc(doc.date_str()), st_info_r)]],
                 colWidths=[avail * 0.65, avail * 0.35])
    info.setStyle(TableStyle([("LEFTPADDING", (0, 0), (-1, -1), 0),
                              ("RIGHTPADDING", (0, 0), (-1, -1), 0)]))
    story.append(info)
    story.append(Spacer(1, 4 * mm))
    story.append(table)

    if _wants_totals(doc, keys, lines):
        tot = totals(cat, lines, source, discount, doc.kdv_rate, doc.money)
        trows = [[Paragraph("<b>%s</b>" % esc(lbl), st_cell_r),
                  Paragraph("<b>%s</b>" % fmt_money(val, " " + sym(cur)), st_cell_r)]
                 for lbl, val, cur in _total_rows(doc, tot)]
        tt = Table(trows, colWidths=[45 * mm, 32 * mm], hAlign="RIGHT")
        tt.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#8a8a8a")),
            ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#F0F3F7")),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        story.append(Spacer(1, 3 * mm))
        story.append(tt)
    for n in doc.note_list():
        story.append(Spacer(1, 2 * mm))
        story.append(Paragraph("• " + esc(n), st_note))

    def on_page(canvas, d):
        canvas.saveState()
        canvas.setFont(font, 8)
        canvas.setFillColor(colors.HexColor("#666666"))
        canvas.drawRightString(pagesize[0] - margin, 7 * mm, "Sayfa %d" % d.page)
        canvas.restoreState()

    pdf = SimpleDocTemplate(path, pagesize=pagesize, leftMargin=margin, rightMargin=margin,
                            topMargin=margin, bottomMargin=14 * mm,
                            title=doc.baslik, author=doc.firma or "")
    pdf.build(story, onFirstPage=on_page, onLaterPages=on_page)


# ----------------------------------------------------------------------------
# Word şablonu (antetli kağıt) doldurma
# ----------------------------------------------------------------------------
_DATE_RE = re.compile(r"\b(\d{1,2})\s*([./-])\s*(\d{1,2})\s*\2\s*(\d{4})\b")


def _w(tag):
    from docx.oxml.ns import qn
    return qn(tag)


def _p_text(p):
    return "".join(t.text or "" for t in p.iter(_w("w:t")))


def _set_p_text(p, text):
    """Paragrafın ilk metin parçasının biçimini koruyarak metnini değiştirir."""
    from docx.oxml import OxmlElement
    runs = [r for r in p.findall(_w("w:r"))]
    text_runs = [r for r in runs if r.find(_w("w:t")) is not None and r.find(_w("w:drawing")) is None]
    if text_runs:
        base = text_runs[0]
        for r in text_runs[1:]:
            p.remove(r)
        for child in list(base):
            if child.tag != _w("w:rPr"):
                base.remove(child)
    else:
        base = OxmlElement("w:r")
        ppr = p.find(_w("w:pPr"))
        mark = ppr.find(_w("w:rPr")) if ppr is not None else None
        if mark is not None:
            base.append(copy.deepcopy(mark))
        p.append(base)
    for n, part in enumerate(str(text).split("\n")):
        if n:
            base.append(OxmlElement("w:br"))
        t = OxmlElement("w:t")
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = part
        base.append(t)


def _set_child(parent, tag, attrs, first=False):
    from docx.oxml import OxmlElement
    el = parent.find(_w(tag))
    if el is None:
        el = OxmlElement(tag)
        if first:
            parent.insert(0, el)
        else:
            parent.append(el)
    for k, v in attrs.items():
        el.set(_w(k), v)
    return el


def _make_cell(proto_tc, text, width, align=None, font_hp=None, span=1):
    from docx.oxml import OxmlElement
    tc = copy.deepcopy(proto_tc)
    tcpr = tc.find(_w("w:tcPr"))
    if tcpr is None:
        tcpr = OxmlElement("w:tcPr")
        tc.insert(0, tcpr)
    for tag in ("w:gridSpan", "w:vMerge", "w:hMerge", "w:noWrap"):
        for el in tcpr.findall(_w(tag)):
            tcpr.remove(el)
    _set_child(tcpr, "w:tcW", {"w:w": str(int(width)), "w:type": "dxa"}, first=True)
    if span > 1:
        _set_child(tcpr, "w:gridSpan", {"w:val": str(span)})
    _set_child(tcpr, "w:vAlign", {"w:val": "center"})
    pars = tc.findall(_w("w:p"))
    proto_p = next((p for p in reversed(pars) if _p_text(p).strip()), pars[0] if pars else None)
    for p in pars:
        tc.remove(p)
    if proto_p is None:
        proto_p = OxmlElement("w:p")
    tc.append(proto_p)
    if align:
        ppr = proto_p.find(_w("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr")
            proto_p.insert(0, ppr)
        _set_child(ppr, "w:jc", {"w:val": align})
    _set_p_text(proto_p, text)
    if font_hp:
        for rpr in tc.iter(_w("w:rPr")):
            _set_child(rpr, "w:sz", {"w:val": str(font_hp)})
            _set_child(rpr, "w:szCs", {"w:val": str(font_hp)})
    return tc


def _row_shell(tr):
    shell = copy.deepcopy(tr)
    for tc in shell.findall(_w("w:tc")):
        shell.remove(tc)
    return shell


def export_docx(path, template, cat, lines, source, discount, columns, doc):
    """Firma Word şablonunu (antetli) doldurur: tarih, kurum, başlık, tablo, notlar."""
    import docx
    from docx.oxml import OxmlElement

    d = docx.Document(template)
    body = d.element.body
    tbl = body.find(_w("w:tbl"))
    if tbl is None:
        raise ValueError("Şablonda tablo bulunamadı. Şablona örnek bir fiyat tablosu ekleyin.")

    headers, rows, curs = build_table(cat, lines, source, discount, columns, doc.money if doc else None)
    keys = [k for k, _ in columns]

    # --- tablodan önceki paragraflar: tarih, kurum, başlık
    before = []
    for el in body.iterchildren():
        if el is tbl:
            break
        if el.tag == _w("w:p"):
            before.append(el)
    date_p = None
    for p in before:
        m = _DATE_RE.search(_p_text(p))
        if m:
            date_p, sep = p, m.group(2)
            break
    if date_p is not None:
        dd, mm_, yy = doc.date_str().split(".")
        _set_p_text(date_p, sep.join([dd, mm_, yy]))
    texts = [p for p in before if p is not date_p and _p_text(p).strip()]
    if texts:
        _set_p_text(texts[-1], doc.baslik)
    if len(texts) >= 2:
        _set_p_text(texts[-2], tr_upper(doc.musteri) if doc.musteri else "")

    # --- tablo
    trs = tbl.findall(_w("w:tr"))
    H = trs[0]
    D = trs[1] if len(trs) > 1 else trs[0]
    S = trs[-1] if len(trs) > 2 else D
    hc, dc, sc = H.findall(_w("w:tc")), D.findall(_w("w:tc")), S.findall(_w("w:tc"))
    p_head = hc[1] if len(hc) > 1 else hc[0]
    p_no = dc[0]
    p_text = dc[1] if len(dc) > 1 else dc[0]
    p_num = dc[2] if len(dc) > 2 else dc[-1]
    p_empty = sc[0]
    p_lbl = sc[-2] if len(sc) > 1 else sc[-1]
    p_val = sc[-1]

    tblpr = tbl.find(_w("w:tblPr"))
    total_w = None
    if tblpr is not None and tblpr.find(_w("w:tblW")) is not None:
        try:
            tw = tblpr.find(_w("w:tblW"))
            if tw.get(_w("w:type")) in (None, "dxa"):
                total_w = int(tw.get(_w("w:w")))
        except (TypeError, ValueError):
            total_w = None
    if not total_w:
        sec = d.sections[-1]
        total_w = int((sec.page_width - sec.left_margin - sec.right_margin) / 635)  # EMU -> twip
    # sütun genişlikleri içeriğe göre; sığmazsa yazı küçültülür
    font_hp = None                       # None: şablondaki boyut (11 pt)
    widths = None
    for size_pt in (11, 10, 9, 8):
        cw = 0.62 * size_pt * 20         # bir karakterin yaklaşık genişliği (twip)
        pad = 240
        widths = []
        for j, key in enumerate(keys):
            if key == "ad":
                widths.append(None)
                continue
            head = DOCX_LABELS.get(key, tr_upper(columns[j][1]))
            hlen = max(len(w_) for w_ in head.split()) * 1.12
            if key in ("birim_fiyat", "tutar"):
                vals = [fmt_money(r[j], " " + sym(c_)) if r[j] is not None else "-" for r, c_ in zip(rows, curs)]
            elif key == "adet":
                vals = [fmt_qty(r[j]) for r in rows]
            else:
                vals = [str(r[j]) for r in rows]
            clen = max([len(v) for v in vals] or [0])
            if key not in ("kod", "ubb", "sira", "adet", "birim_fiyat", "tutar"):
                clen = min(clen, 18)     # metin sütunları kaydırılabilir
            widths.append(max(hlen, clen) * cw + pad)
        # "GENEL TOPLAM" yazısı sondan ikinci sütuna sığsın
        if _wants_totals(doc, keys, lines) and len(keys) >= 2 and keys[-2] != "ad":
            need = len("GENEL TOPLAM") * 0.7 * size_pt * 20 + 240
            widths[-2] = max(widths[-2], need)
        fixed = sum(w_ for w_ in widths if w_)
        min_ad = 2400 if "ad" in keys else 0
        if fixed + min_ad <= total_w:
            if size_pt != 11:
                font_hp = size_pt * 2
            break
    else:
        font_hp = 16
    fixed = sum(w_ for w_ in widths if w_)
    if "ad" in keys:
        rest = total_w - fixed
        if rest < 2000:
            scale = (total_w - 2000) / float(fixed)
            widths = [w_ * scale if w_ else None for w_ in widths]
            rest = 2000
        widths = [w_ if w_ else rest for w_ in widths]
    else:
        widths = [w_ * total_w / float(fixed) for w_ in widths]
    widths = [int(w_) for w_ in widths]

    grid = tbl.find(_w("w:tblGrid"))
    if grid is not None:
        for g in list(grid):
            grid.remove(g)
        for w in widths:
            gc = OxmlElement("w:gridCol")
            gc.set(_w("w:w"), str(w))
            grid.append(gc)
    for tr in trs:
        tbl.remove(tr)

    # başlık satırı (her sayfada tekrar etsin)
    hdr = _row_shell(H)
    trpr = hdr.find(_w("w:trPr"))
    if trpr is None:
        trpr = OxmlElement("w:trPr")
        hdr.insert(0, trpr)
    _set_child(trpr, "w:tblHeader", {})
    for (key, lbl), w in zip(columns, widths):
        hdr.append(_make_cell(p_head, DOCX_LABELS.get(key, tr_upper(lbl)), w, align="center", font_hp=font_hp))
    tbl.append(hdr)

    for row, rcur in zip(rows, curs):
        cur = " " + sym(rcur)
        tr = _row_shell(D)
        trpr = tr.find(_w("w:trPr"))
        if trpr is None:
            trpr = OxmlElement("w:trPr")
            tr.insert(0, trpr)
        _set_child(trpr, "w:cantSplit", {})
        for key, v, w in zip(keys, row, widths):
            if key in ("birim_fiyat", "tutar"):
                tr.append(_make_cell(p_num, fmt_money(v, cur) if v is not None else "-", w, font_hp=font_hp))
            elif key == "adet":
                tr.append(_make_cell(p_num, fmt_qty(v), w, align="center", font_hp=font_hp))
            elif key == "sira":
                tr.append(_make_cell(p_no, str(v), w, align="center", font_hp=font_hp))
            elif key == "ad" or key.startswith("col:"):
                tr.append(_make_cell(p_text, v, w, font_hp=font_hp))
            else:
                tr.append(_make_cell(p_text, v, w, align="center", font_hp=font_hp))
        tbl.append(tr)

    if _wants_totals(doc, keys, lines):
        tot = totals(cat, lines, source, discount, doc.kdv_rate, doc.money)
        n = len(keys)
        for lbl, val, tcur in _total_rows(doc, tot, upper=True):
            cur = " " + sym(tcur)
            tr = _row_shell(S)
            if n == 1:
                tr.append(_make_cell(p_val, "%s: %s" % (lbl, fmt_money(val, cur)), widths[0], font_hp=font_hp))
            else:
                # etiket sığmıyorsa soldaki sütunla birleştir
                size = (font_hp or 22) / 2.0
                need = len(lbl) * 0.7 * size * 20 + 240
                span = 2 if (n >= 3 and widths[n - 2] + 60 < need) else 1
                j = 0
                while j < n:
                    if j == n - 1:
                        tr.append(_make_cell(p_val, fmt_money(val, cur), widths[j], font_hp=font_hp))
                        j += 1
                    elif j == n - 1 - span:
                        tr.append(_make_cell(p_lbl, lbl, sum(widths[j:j + span]), align="center",
                                             font_hp=font_hp, span=span))
                        j += span
                    else:
                        tr.append(_make_cell(p_empty, "", widths[j], font_hp=font_hp))
                        j += 1
            tbl.append(tr)

    # --- notlar (tablodan sonraki madde işaretli paragraf)
    notes = doc.note_list()
    after = []
    el = tbl.getnext()
    while el is not None and len(after) < 6:
        if el.tag == _w("w:p"):
            after.append(el)
        el = el.getnext()
    note_p = None
    for p in after:
        ppr = p.find(_w("w:pPr"))
        if ppr is not None and ppr.find(_w("w:numPr")) is not None:
            note_p = p
            break
    if note_p is None:
        note_p = next((p for p in after if _p_text(p).strip() and p.find(".//" + _w("w:drawing")) is None), None)
    if note_p is not None:
        if notes:
            _set_p_text(note_p, notes[0])
            prev = note_p
            for txt in notes[1:]:
                np_ = copy.deepcopy(note_p)
                _set_p_text(np_, txt)
                prev.addnext(np_)
                prev = np_
        else:
            note_p.getparent().remove(note_p)
    elif notes:
        prev = tbl
        for txt in notes:
            np_ = OxmlElement("w:p")
            _set_p_text(np_, txt)
            prev.addnext(np_)
            prev = np_

    d.save(path)


def find_soffice():
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for base in (os.environ.get("ProgramFiles", r"C:\Program Files"),
                 os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")):
        p = os.path.join(base, "LibreOffice", "program", "soffice.exe")
        if os.path.exists(p):
            return p
    return None


_PS_SCRIPT = r'''param([string]$src, [string]$dst)
$ErrorActionPreference = "Stop"
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    $doc = $word.Documents.Open($src, $false, $true)
    $doc.ExportAsFixedFormat($dst, 17)
    $doc.Close(0)
} finally {
    $word.Quit()
}
'''


def docx_to_pdf(src, dst, timeout=240):
    """Word dosyasını PDF'e çevirir. Önce Microsoft Word, yoksa LibreOffice. (başarılı, mesaj)"""
    src, dst = os.path.abspath(src), os.path.abspath(dst)
    if os.path.exists(dst):
        os.remove(dst)
    msgs = []
    if sys.platform.startswith("win"):
        fd, ps1 = tempfile.mkstemp(suffix=".ps1")
        try:
            with os.fdopen(fd, "w", encoding="utf-8-sig") as f:
                f.write(_PS_SCRIPT)
            res = subprocess.run(
                ["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                 "-File", ps1, src, dst],
                capture_output=True, text=True, timeout=timeout,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            if os.path.exists(dst):
                return True, "Word"
            msgs.append("Word: " + (res.stderr or res.stdout or "bilinmeyen hata").strip()[:400])
        except Exception as e:
            msgs.append("Word: %s" % e)
        finally:
            try:
                os.remove(ps1)
            except OSError:
                pass
    so = find_soffice()
    if so:
        outdir = tempfile.mkdtemp()
        try:
            subprocess.run([so, "--headless", "--convert-to", "pdf", "--outdir", outdir, src],
                           capture_output=True, timeout=timeout,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            out = os.path.join(outdir, Path(src).stem + ".pdf")
            if os.path.exists(out):
                shutil.move(out, dst)
                return True, "LibreOffice"
            msgs.append("LibreOffice dönüştüremedi.")
        except Exception as e:
            msgs.append("LibreOffice: %s" % e)
        finally:
            shutil.rmtree(outdir, ignore_errors=True)
    if not msgs:
        msgs.append("Bu bilgisayarda Microsoft Word veya LibreOffice bulunamadı.")
    return False, "\n".join(msgs)


def export_docx_pdf(path, template, cat, lines, source, discount, columns, doc):
    """Şablonu doldurup PDF olarak kaydeder. (başarılı, mesaj, ara_docx_yolu)"""
    fd, tmp = tempfile.mkstemp(suffix=".docx")
    os.close(fd)
    export_docx(tmp, template, cat, lines, source, discount, columns, doc)
    ok, msg = docx_to_pdf(tmp, path)
    if ok:
        os.remove(tmp)
        return True, msg, None
    keep = os.path.splitext(path)[0] + ".docx"
    shutil.move(tmp, keep)
    return False, msg, keep


# ----------------------------------------------------------------------------
# Pano
# ----------------------------------------------------------------------------
def table_as_tsv(cat, lines, source, discount, columns, doc=None):
    """Panoya kopyalamak için sekmeyle ayrılmış metin (Excel/Word'e yapıştırılabilir)."""
    headers, rows, curs = build_table(cat, lines, source, discount, columns, doc.money if doc else None)
    keys = [k for k, _ in columns]
    out = ["\t".join(headers)]
    for row, cur in zip(rows, curs):
        cells = []
        for k, v in zip(keys, row):
            if k in ("birim_fiyat", "tutar"):
                cells.append((fmt_money(v) + ("" if cur == "TL" else " " + sym(cur))) if v is not None else "-")
            elif k == "adet":
                cells.append(fmt_qty(v))
            else:
                cells.append(str(v).replace("\t", " ").replace("\n", " "))
        out.append("\t".join(cells))
    if doc is not None and _wants_totals(doc, keys, lines):
        tot = totals(cat, lines, source, discount, doc.kdv_rate, doc.money)
        pad = [""] * max(0, len(headers) - 2)
        for lbl, val, cur in _total_rows(doc, tot):
            out.append("\t".join(pad + [lbl, fmt_money(val) + ("" if cur == "TL" else " " + sym(cur))]))
    return "\r\n".join(out)


# ----------------------------------------------------------------------------
# Ayarlar
# ----------------------------------------------------------------------------
def load_config():
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_config(cfg):
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
